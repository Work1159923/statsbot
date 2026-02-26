import asyncio
import logging
from pathlib import Path
from datetime import datetime

import aiosqlite
from openpyxl import Workbook
from openpyxl.utils import get_column_letter

from aiogram import Bot, Dispatcher, F
from aiogram.types import ReplyKeyboardMarkup, KeyboardButton, Message, FSInputFile
from aiogram.filters import Command
from aiogram.fsm.state import StatesGroup, State
from aiogram.fsm.context import FSMContext
from dateutil.relativedelta import relativedelta

TOKEN = ""

# 🔐 ВСТАВЬ СЮДА TELEGRAM ID(ы) СТАРТОВЫХ АДМИНОВ
ADMIN_IDS = []

logging.basicConfig(level=logging.WARNING)

BASE_DIR = Path(__file__).resolve().parent
DB_PATH = BASE_DIR / "data.db"
EXPORT_PATH = BASE_DIR / "export.xlsx"

bot = Bot(TOKEN)
dp = Dispatcher()

DEFAULT_CATEGORIES = ["Овощи", "Фрукты", "Молочка", "Мясо", "Напитки", "Бакалея", "Заморозка"]
DEFAULT_PLACES = ["Земля", "МК", "Магнит"]
WRITE_OFF_TYPES = ["Бонусы", "Потеря", "Проверки", "Пробы"]

SEP = "\n────────────────────────\n\n"

ADMIN_SET: set[int] = set()


# ================= ПРАВА / РОЛИ =================

def is_admin(user_id: int) -> bool:
    return user_id in ADMIN_SET


def norm_username(raw: str | None) -> str | None:
    if not raw:
        return None
    raw = raw.strip()
    if raw.startswith("@"):
        raw = raw[1:]
    raw = raw.strip().lower()
    return raw or None


async def reload_admins():
    global ADMIN_SET
    async with aiosqlite.connect(DB_PATH) as db:
        cur = await db.execute("SELECT user_id FROM admins")
        rows = await cur.fetchall()
    ADMIN_SET = {int(r[0]) for r in rows} | {int(x) for x in ADMIN_IDS}


async def get_operator_by_username(username: str) -> str | None:
    u = norm_username(username)
    if not u:
        return None
    async with aiosqlite.connect(DB_PATH) as db:
        cur = await db.execute("SELECT name FROM operators WHERE LOWER(tg_username)=?", (u,))
        row = await cur.fetchone()
        return row[0] if row else None


async def require_operator_or_admin(message: Message) -> tuple[bool, str | None]:
    """Возвращает (ok, operator_name). Для админа operator_name=None."""
    if is_admin(message.from_user.id):
        return True, None

    tg_u = message.from_user.username
    if not tg_u:
        await message.answer("⛔ У вас нет username в Telegram. Установите username и повторите.")
        return False, None

    op_name = await get_operator_by_username(tg_u)
    if not op_name:
        await message.answer("⛔ Ваш username не привязан к оператору. Напишите админу.")
        return False, None

    return True, op_name


async def admin_guard(message: Message) -> bool:
    if not is_admin(message.from_user.id):
        await message.answer("⛔ Доступ только для администратора.")
        return False
    return True


# ================= БАЗА =================

async def init_db():
    async with aiosqlite.connect(DB_PATH) as db:
        await db.execute("""
        CREATE TABLE IF NOT EXISTS admins (
            user_id INTEGER PRIMARY KEY
        )
        """)

        await db.execute("""
        CREATE TABLE IF NOT EXISTS operators (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT UNIQUE,
            tg_username TEXT
        )
        """)
        await db.execute("""
        CREATE TABLE IF NOT EXISTS categories (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT UNIQUE
        )
        """)
        await db.execute("""
        CREATE TABLE IF NOT EXISTS places (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT UNIQUE
        )
        """)
        await db.execute("""
        CREATE TABLE IF NOT EXISTS records (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            operator TEXT,
            category TEXT,
            place TEXT,
            amount REAL,
            created_at TEXT
        )
        """)
        await db.execute("""
        CREATE TABLE IF NOT EXISTS writeoffs (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            operator TEXT,
            wtype TEXT,
            category TEXT,
            place TEXT,
            amount REAL,
            created_at TEXT
        )
        """)

        await db.execute("""
        CREATE TABLE IF NOT EXISTS transfers (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            operator TEXT,
            category TEXT,
            from_place TEXT,
            to_place TEXT,
            amount REAL,
            created_at TEXT
        )
        """)
        await db.commit()

        # миграция operators.tg_username (на случай старых баз)
        cur = await db.execute("PRAGMA table_info(operators)")
        cols = [row[1] for row in await cur.fetchall()]
        if "tg_username" not in cols:
            await db.execute("ALTER TABLE operators ADD COLUMN tg_username TEXT")
            await db.commit()

        # засеиваем админов из конфига в БД
        for aid in ADMIN_IDS:
            await db.execute("INSERT OR IGNORE INTO admins(user_id) VALUES (?)", (int(aid),))
        await db.commit()

        # seed categories
        cur = await db.execute("SELECT COUNT(*) FROM categories")
        if ((await cur.fetchone())[0] or 0) == 0:
            for c in DEFAULT_CATEGORIES:
                await db.execute("INSERT OR IGNORE INTO categories (name) VALUES (?)", (c,))
            await db.commit()

        # seed places
        cur = await db.execute("SELECT COUNT(*) FROM places")
        if ((await cur.fetchone())[0] or 0) == 0:
            for p in DEFAULT_PLACES:
                await db.execute("INSERT OR IGNORE INTO places (name) VALUES (?)", (p,))
            await db.commit()

    await reload_admins()


# ================= СОСТОЯНИЯ =================

class AddOperator(StatesGroup):
    waiting_name = State()
    waiting_username = State()


class DeleteOperator(StatesGroup):
    waiting_operator = State()


class AddCategory(StatesGroup):
    waiting_name = State()


class DeleteCategory(StatesGroup):
    waiting_name = State()


class AddPlace(StatesGroup):
    waiting_name = State()


class DeletePlace(StatesGroup):
    waiting_name = State()


class AddFlow(StatesGroup):
    waiting_operator = State()
    waiting_category = State()
    waiting_place = State()
    waiting_action = State()
    waiting_amount = State()


class MoveFlow(StatesGroup):
    waiting_operator = State()
    waiting_category = State()
    waiting_from_place = State()
    waiting_to_place = State()
    waiting_amount = State()


class PeriodState(StatesGroup):
    waiting_start = State()
    waiting_end = State()


class OperatorStatsState(StatesGroup):
    waiting_operator = State()


class WriteOffFlow(StatesGroup):
    waiting_type = State()
    waiting_operator = State()
    waiting_category = State()
    waiting_place = State()
    waiting_amount = State()


class ResetState(StatesGroup):
    confirm = State()


# ================= КЛАВЫ =================

def menu_for(message: Message) -> ReplyKeyboardMarkup:
    if is_admin(message.from_user.id):
        return ReplyKeyboardMarkup(
            keyboard=[
                [KeyboardButton(text="➕ Добавить товар")],
                [KeyboardButton(text="🧾 Списание")],
                [KeyboardButton(text="🔄 Перемещение")],
                [KeyboardButton(text="📊 Статистика")],
                [KeyboardButton(text="👤 Добавить оператора")],
                [KeyboardButton(text="🗑 Удалить оператора")],
                [KeyboardButton(text="📦 Управление товарами/пунктами")],
                [KeyboardButton(text="📤 Выгрузить Excel")],
            ],
            resize_keyboard=True
        )
    return ReplyKeyboardMarkup(
        keyboard=[
            [KeyboardButton(text="➕ Добавить товар")],
            [KeyboardButton(text="🧾 Списание")],
            [KeyboardButton(text="🔄 Перемещение")],
            [KeyboardButton(text="📊 Статистика")],
        ],
        resize_keyboard=True
    )


def stats_menu_for(message: Message) -> ReplyKeyboardMarkup:
    if is_admin(message.from_user.id):
        return ReplyKeyboardMarkup(
            keyboard=[
                [KeyboardButton(text="📊 Общая")],
                [KeyboardButton(text="👤 По оператору")],
                [KeyboardButton(text="📅 За период")],
                [KeyboardButton(text="📈 Сравнение месяцев")],
                [KeyboardButton(text="📉 Списания (по типам)")],
                [KeyboardButton(text="⬅ Назад")],
            ],
            resize_keyboard=True
        )
    # оператору: без общей и без выбора оператора
    return ReplyKeyboardMarkup(
        keyboard=[
            [KeyboardButton(text="📅 За период")],
            [KeyboardButton(text="📈 Сравнение месяцев")],
            [KeyboardButton(text="📉 Списания (по типам)")],
            [KeyboardButton(text="⬅ Назад")],
        ],
        resize_keyboard=True
    )


def back_kb():
    return ReplyKeyboardMarkup(
        keyboard=[[KeyboardButton(text="⬅ Назад")], [KeyboardButton(text="🏠 Главное меню")]],
        resize_keyboard=True
    )


def back_to_stats_kb():
    return ReplyKeyboardMarkup(
        keyboard=[[KeyboardButton(text="⬅ Назад в статистику")], [KeyboardButton(text="🏠 Главное меню")]],
        resize_keyboard=True
    )


def list_kb(items: list[str], extra_back: str = "⬅ Назад"):
    keyboard = [[KeyboardButton(text=i)] for i in items]
    keyboard.append([KeyboardButton(text=extra_back)])
    return ReplyKeyboardMarkup(keyboard=keyboard, resize_keyboard=True)


# ================= УТИЛИТЫ (списки) =================

async def get_operators():
    async with aiosqlite.connect(DB_PATH) as db:
        cur = await db.execute("SELECT name FROM operators ORDER BY name")
        return [o[0] for o in await cur.fetchall()]


async def get_categories():
    async with aiosqlite.connect(DB_PATH) as db:
        cur = await db.execute("SELECT name FROM categories ORDER BY name")
        return [c[0] for c in await cur.fetchall()]


async def get_places():
    async with aiosqlite.connect(DB_PATH) as db:
        cur = await db.execute("SELECT name FROM places ORDER BY name")
        return [p[0] for p in await cur.fetchall()]


# ================= ФОРМАТИРОВАНИЕ (с ИТОГО) =================

def format_grouped_with_totals(rows: list[tuple[str, str, float]]) -> str:
    """
    rows: (category, place, sum_amount)
    Формат:
    Товар:
      • place: x
      • place: y
      ✅ Итого: z
    """
    if not rows:
        return "Нет данных.\n"

    by_cat: dict[str, list[tuple[str, float]]] = {}
    for cat, place, amount in rows:
        by_cat.setdefault(cat, []).append((place, float(amount or 0)))

    out = []
    for cat in sorted(by_cat.keys()):
        out.append(f"{cat}:")
        total = 0.0
        for place, amount in sorted(by_cat[cat], key=lambda x: x[0]):
            out.append(f"  • {place}: {amount}")
            total += amount
        out.append(f"  ✅ Итого: {total}")
        out.append("")
    return "\n".join(out).rstrip() + "\n"


# ================= НАВИГАЦИЯ =================

@dp.message(F.text == "🏠 Главное меню")
async def go_home(message: Message, state: FSMContext):
    await state.clear()
    await message.answer("Главное меню", reply_markup=menu_for(message))


@dp.message(F.text == "⬅ Назад")
async def back_main(message: Message, state: FSMContext):
    await state.clear()
    await message.answer("Главное меню", reply_markup=menu_for(message))


@dp.message(F.text == "⬅ Назад в статистику")
async def back_stats(message: Message, state: FSMContext):
    await state.clear()
    await message.answer("Статистика:", reply_markup=stats_menu_for(message))


# ================= START =================

@dp.message(Command("start"))
async def start(message: Message):
    await message.answer("Система учёта запущена ✅", reply_markup=menu_for(message))


# ================= АДМИНЫ: добавить админа =================

@dp.message(Command("add_admin"))
async def add_admin_cmd(message: Message):
    if not await admin_guard(message):
        return

    parts = message.text.strip().split()
    if len(parts) != 2:
        await message.answer("Использование: /add_admin 123456789")
        return

    try:
        new_id = int(parts[1])
    except:
        await message.answer("ID должен быть числом. Пример: /add_admin 123456789")
        return

    async with aiosqlite.connect(DB_PATH) as db:
        await db.execute("INSERT OR IGNORE INTO admins(user_id) VALUES (?)", (new_id,))
        await db.commit()

    await reload_admins()
    await message.answer(f"✅ Администратор добавлен: {new_id}")


# ================= ADMIN: ОПЕРАТОРЫ =================

@dp.message(F.text == "👤 Добавить оператора")
async def add_operator_start(message: Message, state: FSMContext):
    if not await admin_guard(message):
        return
    await message.answer("Введите ИМЯ оператора:", reply_markup=back_kb())
    await state.set_state(AddOperator.waiting_name)


@dp.message(AddOperator.waiting_name)
async def add_operator_name(message: Message, state: FSMContext):
    if not is_admin(message.from_user.id):
        await state.clear()
        return

    name = message.text.strip()
    if name in ["⬅ Назад", "🏠 Главное меню"]:
        await state.clear()
        await message.answer("Главное меню", reply_markup=menu_for(message))
        return
    if not name:
        await message.answer("Введите имя оператора.")
        return

    await state.update_data(name=name)
    await message.answer("Введите Telegram username оператора (например @ivan или ivan):", reply_markup=back_kb())
    await state.set_state(AddOperator.waiting_username)


@dp.message(AddOperator.waiting_username)
async def add_operator_username(message: Message, state: FSMContext):
    if not is_admin(message.from_user.id):
        await state.clear()
        return

    raw = message.text.strip()
    if raw in ["⬅ Назад", "🏠 Главное меню"]:
        await state.clear()
        await message.answer("Главное меню", reply_markup=menu_for(message))
        return

    u = norm_username(raw)
    if not u:
        await message.answer("Введите корректный username (например @ivan).")
        return

    data = await state.get_data()
    name = data["name"]

    async with aiosqlite.connect(DB_PATH) as db:
        cur = await db.execute("SELECT name FROM operators WHERE LOWER(tg_username)=?", (u,))
        exists = await cur.fetchone()
        if exists and exists[0] != name:
            await message.answer(f"⛔ Этот username уже привязан к оператору «{exists[0]}».")
            return

        await db.execute("INSERT OR IGNORE INTO operators (name, tg_username) VALUES (?, ?)", (name, u))
        await db.execute("UPDATE operators SET tg_username=? WHERE name=?", (u, name))
        await db.commit()

    await state.clear()
    await message.answer("Оператор добавлен и привязан ✅", reply_markup=menu_for(message))


@dp.message(F.text == "🗑 Удалить оператора")
async def delete_operator_start(message: Message, state: FSMContext):
    if not await admin_guard(message):
        return
    operators = await get_operators()
    if not operators:
        await message.answer("Операторов нет.", reply_markup=menu_for(message))
        return
    await message.answer("Выберите оператора для удаления:", reply_markup=list_kb(operators))
    await state.set_state(DeleteOperator.waiting_operator)


@dp.message(DeleteOperator.waiting_operator)
async def delete_operator_confirm(message: Message, state: FSMContext):
    if not is_admin(message.from_user.id):
        await state.clear()
        return

    operator = message.text.strip()
    if operator in ["⬅ Назад", "🏠 Главное меню"]:
        await state.clear()
        await message.answer("Главное меню", reply_markup=menu_for(message))
        return

    async with aiosqlite.connect(DB_PATH) as db:
        await db.execute("DELETE FROM operators WHERE name=?", (operator,))
        await db.execute("DELETE FROM records WHERE operator=?", (operator,))
        await db.execute("DELETE FROM writeoffs WHERE operator=?", (operator,))
        await db.execute("DELETE FROM transfers WHERE operator=?", (operator,))
        await db.commit()

    await state.clear()
    await message.answer(f"Оператор «{operator}» удалён ✅", reply_markup=menu_for(message))


# ================= ADMIN: УПРАВЛЕНИЕ ТОВАРАМИ/ПУНКТАМИ =================

@dp.message(F.text == "📦 Управление товарами/пунктами")
async def manage_all(message: Message):
    if not await admin_guard(message):
        return
    kb = ReplyKeyboardMarkup(
        keyboard=[
            [KeyboardButton(text="➕ Добавить категорию")],
            [KeyboardButton(text="➖ Удалить категорию")],
            [KeyboardButton(text="➕ Добавить пункт")],
            [KeyboardButton(text="➖ Удалить пункт")],
            [KeyboardButton(text="⬅ Назад")],
        ],
        resize_keyboard=True
    )
    await message.answer("Управление категориями и пунктами:", reply_markup=kb)


@dp.message(F.text == "➕ Добавить категорию")
async def add_category_start(message: Message, state: FSMContext):
    if not await admin_guard(message):
        return
    await message.answer("Введите название новой категории:", reply_markup=back_kb())
    await state.set_state(AddCategory.waiting_name)


@dp.message(AddCategory.waiting_name)
async def add_category_save(message: Message, state: FSMContext):
    if not is_admin(message.from_user.id):
        await state.clear()
        return
    name = message.text.strip()
    if name in ["⬅ Назад", "🏠 Главное меню"]:
        await state.clear()
        await message.answer("Главное меню", reply_markup=menu_for(message))
        return
    if not name:
        await message.answer("Введите название.")
        return
    async with aiosqlite.connect(DB_PATH) as db:
        await db.execute("INSERT OR IGNORE INTO categories (name) VALUES (?)", (name,))
        await db.commit()
    await state.clear()
    await message.answer("Категория добавлена ✅", reply_markup=menu_for(message))


@dp.message(F.text == "➖ Удалить категорию")
async def del_category_start(message: Message, state: FSMContext):
    if not await admin_guard(message):
        return
    cats = await get_categories()
    if not cats:
        await message.answer("Категорий нет.", reply_markup=menu_for(message))
        return
    await message.answer("Выберите категорию для удаления:", reply_markup=list_kb(cats))
    await state.set_state(DeleteCategory.waiting_name)


@dp.message(DeleteCategory.waiting_name)
async def del_category_confirm(message: Message, state: FSMContext):
    if not is_admin(message.from_user.id):
        await state.clear()
        return
    name = message.text.strip()
    if name in ["⬅ Назад", "🏠 Главное меню"]:
        await state.clear()
        await message.answer("Главное меню", reply_markup=menu_for(message))
        return
    async with aiosqlite.connect(DB_PATH) as db:
        await db.execute("DELETE FROM categories WHERE name=?", (name,))
        await db.commit()
    await state.clear()
    await message.answer("Категория удалена ✅", reply_markup=menu_for(message))


@dp.message(F.text == "➕ Добавить пункт")
async def add_place_start(message: Message, state: FSMContext):
    if not await admin_guard(message):
        return
    await message.answer("Введите название нового пункта:", reply_markup=back_kb())
    await state.set_state(AddPlace.waiting_name)


@dp.message(AddPlace.waiting_name)
async def add_place_save(message: Message, state: FSMContext):
    if not is_admin(message.from_user.id):
        await state.clear()
        return
    name = message.text.strip()
    if name in ["⬅ Назад", "🏠 Главное меню"]:
        await state.clear()
        await message.answer("Главное меню", reply_markup=menu_for(message))
        return
    if not name:
        await message.answer("Введите название.")
        return
    async with aiosqlite.connect(DB_PATH) as db:
        await db.execute("INSERT OR IGNORE INTO places (name) VALUES (?)", (name,))
        await db.commit()
    await state.clear()
    await message.answer("Пункт добавлен ✅", reply_markup=menu_for(message))


@dp.message(F.text == "➖ Удалить пункт")
async def del_place_start(message: Message, state: FSMContext):
    if not await admin_guard(message):
        return
    places = await get_places()
    if not places:
        await message.answer("Пунктов нет.", reply_markup=menu_for(message))
        return
    await message.answer("Выберите пункт для удаления:", reply_markup=list_kb(places))
    await state.set_state(DeletePlace.waiting_name)


@dp.message(DeletePlace.waiting_name)
async def del_place_confirm(message: Message, state: FSMContext):
    if not is_admin(message.from_user.id):
        await state.clear()
        return
    name = message.text.strip()
    if name in ["⬅ Назад", "🏠 Главное меню"]:
        await state.clear()
        await message.answer("Главное меню", reply_markup=menu_for(message))
        return
    async with aiosqlite.connect(DB_PATH) as db:
        await db.execute("DELETE FROM places WHERE name=?", (name,))
        await db.commit()
    await state.clear()
    await message.answer("Пункт удалён ✅", reply_markup=menu_for(message))


# ================= operator_or_admin: ДОБАВИТЬ ТОВАР =================

@dp.message(F.text == "➕ Добавить товар")
async def add_start(message: Message, state: FSMContext):
    ok, op_name = await require_operator_or_admin(message)
    if not ok:
        return

    if is_admin(message.from_user.id):
        operators = await get_operators()
        if not operators:
            await message.answer("Сначала добавьте оператора.", reply_markup=menu_for(message))
            return
        await message.answer("Выберите оператора:", reply_markup=list_kb(operators))
        await state.set_state(AddFlow.waiting_operator)
    else:
        await state.update_data(operator=op_name)
        cats = await get_categories()
        if not cats:
            await message.answer("Нет категорий. Обратитесь к админу.", reply_markup=menu_for(message))
            await state.clear()
            return
        await message.answer("Выберите товар (категорию):", reply_markup=list_kb(cats))
        await state.set_state(AddFlow.waiting_category)


@dp.message(AddFlow.waiting_operator)
async def add_choose_category_admin(message: Message, state: FSMContext):
    if not is_admin(message.from_user.id):
        await state.clear()
        return
    operator = message.text.strip()
    if operator in ["⬅ Назад", "🏠 Главное меню"]:
        await state.clear()
        await message.answer("Главное меню", reply_markup=menu_for(message))
        return

    ops = await get_operators()
    if operator not in ops:
        await message.answer("Выберите оператора кнопкой.", reply_markup=list_kb(ops))
        return

    await state.update_data(operator=operator)

    cats = await get_categories()
    if not cats:
        await message.answer("Нет категорий.", reply_markup=menu_for(message))
        await state.clear()
        return

    await message.answer("Выберите товар (категорию):", reply_markup=list_kb(cats))
    await state.set_state(AddFlow.waiting_category)


@dp.message(AddFlow.waiting_category)
async def add_choose_place(message: Message, state: FSMContext):
    cat = message.text.strip()
    if cat in ["⬅ Назад", "🏠 Главное меню"]:
        await state.clear()
        await message.answer("Главное меню", reply_markup=menu_for(message))
        return

    cats = await get_categories()
    if cat not in cats:
        await message.answer("Выберите товар кнопкой.", reply_markup=list_kb(cats))
        return

    places = await get_places()
    if not places:
        await message.answer("Нет пунктов. Обратитесь к админу.", reply_markup=menu_for(message))
        await state.clear()
        return

    await state.update_data(category=cat)
    await message.answer("Выберите пункт:", reply_markup=list_kb(places))
    await state.set_state(AddFlow.waiting_place)


@dp.message(AddFlow.waiting_place)
async def add_choose_action(message: Message, state: FSMContext):
    place = message.text.strip()
    if place in ["⬅ Назад", "🏠 Главное меню"]:
        await state.clear()
        await message.answer("Главное меню", reply_markup=menu_for(message))
        return

    places = await get_places()
    if place not in places:
        await message.answer("Выберите пункт кнопкой.", reply_markup=list_kb(places))
        return

    await state.update_data(place=place)

    kb = ReplyKeyboardMarkup(
        keyboard=[
            [KeyboardButton(text="Добавить")],
            [KeyboardButton(text="Удалить")],
            [KeyboardButton(text="⬅ Назад")],
        ],
        resize_keyboard=True
    )
    await message.answer("Выберите действие:", reply_markup=kb)
    await state.set_state(AddFlow.waiting_action)


@dp.message(AddFlow.waiting_action)
async def add_enter_amount(message: Message, state: FSMContext):
    action = message.text.strip()
    if action in ["⬅ Назад", "🏠 Главное меню"]:
        await state.clear()
        await message.answer("Главное меню", reply_markup=menu_for(message))
        return
    if action not in ["Добавить", "Удалить"]:
        await message.answer("Нажмите «Добавить» или «Удалить».")
        return
    await state.update_data(action=action)
    await message.answer("Введите количество числом:", reply_markup=back_kb())
    await state.set_state(AddFlow.waiting_amount)


@dp.message(AddFlow.waiting_amount)
async def add_save(message: Message, state: FSMContext):
    txt = message.text.strip()
    if txt in ["⬅ Назад", "🏠 Главное меню"]:
        await state.clear()
        await message.answer("Главное меню", reply_markup=menu_for(message))
        return

    try:
        amount = float(txt.replace(",", "."))
    except:
        await message.answer("Введите число (например 10 или 2.5).", reply_markup=back_kb())
        return

    data = await state.get_data()
    amount = abs(amount)
    if data.get("action") == "Удалить":
        amount = -amount

    async with aiosqlite.connect(DB_PATH) as db:
        await db.execute("""
            INSERT INTO records (operator, category, place, amount, created_at)
            VALUES (?, ?, ?, ?, ?)
        """, (data["operator"], data["category"], data["place"], amount, datetime.now().isoformat()))
        await db.commit()

    await state.clear()
    await message.answer("Сохранено ✅", reply_markup=menu_for(message))


# ================= operator_or_admin: СПИСАНИЕ =================

@dp.message(F.text == "🧾 Списание")
async def writeoff_start(message: Message, state: FSMContext):
    ok, op_name = await require_operator_or_admin(message)
    if not ok:
        return

    kb = ReplyKeyboardMarkup(
        keyboard=[[KeyboardButton(text=t)] for t in WRITE_OFF_TYPES] + [[KeyboardButton(text="⬅ Назад")]],
        resize_keyboard=True
    )
    await message.answer("Выберите тип списания:", reply_markup=kb)
    await state.set_state(WriteOffFlow.waiting_type)

    if not is_admin(message.from_user.id):
        await state.update_data(operator=op_name)


@dp.message(WriteOffFlow.waiting_type)
async def writeoff_after_type(message: Message, state: FSMContext):
    wtype = message.text.strip()
    if wtype in ["⬅ Назад", "🏠 Главное меню"]:
        await state.clear()
        await message.answer("Главное меню", reply_markup=menu_for(message))
        return

    if wtype not in WRITE_OFF_TYPES:
        kb = ReplyKeyboardMarkup(
            keyboard=[[KeyboardButton(text=t)] for t in WRITE_OFF_TYPES] + [[KeyboardButton(text="⬅ Назад")]],
            resize_keyboard=True
        )
        await message.answer("Выберите тип кнопкой.", reply_markup=kb)
        return

    await state.update_data(wtype=wtype)

    if is_admin(message.from_user.id):
        ops = await get_operators()
        if not ops:
            await state.clear()
            await message.answer("Нет операторов.", reply_markup=menu_for(message))
            return
        await message.answer("Выберите оператора:", reply_markup=list_kb(ops))
        await state.set_state(WriteOffFlow.waiting_operator)
    else:
        cats = await get_categories()
        if not cats:
            await state.clear()
            await message.answer("Нет категорий. Обратитесь к админу.", reply_markup=menu_for(message))
            return
        await message.answer("Выберите товар (категорию):", reply_markup=list_kb(cats))
        await state.set_state(WriteOffFlow.waiting_category)


@dp.message(WriteOffFlow.waiting_operator)
async def writeoff_choose_operator_admin(message: Message, state: FSMContext):
    if not is_admin(message.from_user.id):
        await state.clear()
        return

    operator = message.text.strip()
    if operator in ["⬅ Назад", "🏠 Главное меню"]:
        await state.clear()
        await message.answer("Главное меню", reply_markup=menu_for(message))
        return

    ops = await get_operators()
    if operator not in ops:
        await message.answer("Выберите оператора кнопкой.", reply_markup=list_kb(ops))
        return

    await state.update_data(operator=operator)

    cats = await get_categories()
    if not cats:
        await state.clear()
        await message.answer("Нет категорий.", reply_markup=menu_for(message))
        return

    await message.answer("Выберите товар (категорию):", reply_markup=list_kb(cats))
    await state.set_state(WriteOffFlow.waiting_category)


@dp.message(WriteOffFlow.waiting_category)
async def writeoff_choose_place(message: Message, state: FSMContext):
    cat = message.text.strip()
    if cat in ["⬅ Назад", "🏠 Главное меню"]:
        await state.clear()
        await message.answer("Главное меню", reply_markup=menu_for(message))
        return

    cats = await get_categories()
    if cat not in cats:
        await message.answer("Выберите товар кнопкой.", reply_markup=list_kb(cats))
        return

    places = await get_places()
    if not places:
        await state.clear()
        await message.answer("Нет пунктов. Обратитесь к админу.", reply_markup=menu_for(message))
        return

    await state.update_data(category=cat)
    await message.answer("Выберите пункт:", reply_markup=list_kb(places))
    await state.set_state(WriteOffFlow.waiting_place)


@dp.message(WriteOffFlow.waiting_place)
async def writeoff_enter_amount(message: Message, state: FSMContext):
    place = message.text.strip()
    if place in ["⬅ Назад", "🏠 Главное меню"]:
        await state.clear()
        await message.answer("Главное меню", reply_markup=menu_for(message))
        return

    places = await get_places()
    if place not in places:
        await message.answer("Выберите пункт кнопкой.", reply_markup=list_kb(places))
        return

    await state.update_data(place=place)
    await message.answer("Введите значение списания числом:", reply_markup=back_kb())
    await state.set_state(WriteOffFlow.waiting_amount)


@dp.message(WriteOffFlow.waiting_amount)
async def writeoff_save(message: Message, state: FSMContext):
    txt = message.text.strip()
    if txt in ["⬅ Назад", "🏠 Главное меню"]:
        await state.clear()
        await message.answer("Главное меню", reply_markup=menu_for(message))
        return

    try:
        amount = float(txt.replace(",", "."))
    except:
        await message.answer("Введите число (например 10 или 2.5).", reply_markup=back_kb())
        return

    data = await state.get_data()
    operator = data["operator"]
    wtype = data["wtype"]
    category = data["category"]
    place = data["place"]

    amount = abs(amount)
    now = datetime.now().isoformat()

    async with aiosqlite.connect(DB_PATH) as db:
        # лог списаний
        await db.execute("""
            INSERT INTO writeoffs (operator, wtype, category, place, amount, created_at)
            VALUES (?, ?, ?, ?, ?, ?)
        """, (operator, wtype, category, place, amount, now))

        # уменьшение остатка — кроме бонусов
        if wtype != "Бонусы":
            await db.execute("""
                INSERT INTO records (operator, category, place, amount, created_at)
                VALUES (?, ?, ?, ?, ?)
            """, (operator, category, place, -amount, now))

        await db.commit()

    await state.clear()
    await message.answer("Списание сохранено ✅", reply_markup=menu_for(message))


# ================= operator_or_admin: ПЕРЕМЕЩЕНИЕ =================

@dp.message(F.text == "🔄 Перемещение")
async def move_start(message: Message, state: FSMContext):
    ok, op_name = await require_operator_or_admin(message)
    if not ok:
        return

    if is_admin(message.from_user.id):
        operators = await get_operators()
        if not operators:
            await message.answer("Сначала добавьте оператора.", reply_markup=menu_for(message))
            return
        await message.answer("Выберите оператора:", reply_markup=list_kb(operators))
        await state.set_state(MoveFlow.waiting_operator)
    else:
        await state.update_data(operator=op_name)
        cats = await get_categories()
        if not cats:
            await message.answer("Нет категорий. Обратитесь к админу.", reply_markup=menu_for(message))
            await state.clear()
            return
        await message.answer("Выберите товар (категорию):", reply_markup=list_kb(cats))
        await state.set_state(MoveFlow.waiting_category)


@dp.message(MoveFlow.waiting_operator)
async def move_choose_category_admin(message: Message, state: FSMContext):
    if not is_admin(message.from_user.id):
        await state.clear()
        return

    operator = message.text.strip()
    if operator in ["⬅ Назад", "🏠 Главное меню"]:
        await state.clear()
        await message.answer("Главное меню", reply_markup=menu_for(message))
        return

    ops = await get_operators()
    if operator not in ops:
        await message.answer("Выберите оператора кнопкой.", reply_markup=list_kb(ops))
        return

    await state.update_data(operator=operator)

    cats = await get_categories()
    if not cats:
        await state.clear()
        await message.answer("Нет категорий.", reply_markup=menu_for(message))
        return

    await message.answer("Выберите товар (категорию):", reply_markup=list_kb(cats))
    await state.set_state(MoveFlow.waiting_category)


@dp.message(MoveFlow.waiting_category)
async def move_choose_from(message: Message, state: FSMContext):
    cat = message.text.strip()
    if cat in ["⬅ Назад", "🏠 Главное меню"]:
        await state.clear()
        await message.answer("Главное меню", reply_markup=menu_for(message))
        return

    cats = await get_categories()
    if cat not in cats:
        await message.answer("Выберите товар кнопкой.", reply_markup=list_kb(cats))
        return

    places = await get_places()
    if len(places) < 2:
        await state.clear()
        await message.answer("Нужно минимум 2 пункта для перемещения.", reply_markup=menu_for(message))
        return

    await state.update_data(category=cat)
    await message.answer("Откуда перемещаем? (выберите пункт):", reply_markup=list_kb(places))
    await state.set_state(MoveFlow.waiting_from_place)


@dp.message(MoveFlow.waiting_from_place)
async def move_choose_to(message: Message, state: FSMContext):
    from_place = message.text.strip()
    if from_place in ["⬅ Назад", "🏠 Главное меню"]:
        await state.clear()
        await message.answer("Главное меню", reply_markup=menu_for(message))
        return

    places = await get_places()
    if from_place not in places:
        await message.answer("Выберите пункт кнопкой.", reply_markup=list_kb(places))
        return

    await state.update_data(from_place=from_place)

    to_places = [p for p in places if p != from_place]
    await message.answer("Куда перемещаем? (выберите пункт):", reply_markup=list_kb(to_places))
    await state.set_state(MoveFlow.waiting_to_place)


@dp.message(MoveFlow.waiting_to_place)
async def move_enter_amount(message: Message, state: FSMContext):
    to_place = message.text.strip()
    if to_place in ["⬅ Назад", "🏠 Главное меню"]:
        await state.clear()
        await message.answer("Главное меню", reply_markup=menu_for(message))
        return

    places = await get_places()
    data = await state.get_data()
    from_place = data.get("from_place")

    if to_place not in places or to_place == from_place:
        to_places = [p for p in places if p != from_place]
        await message.answer("Выберите пункт кнопкой.", reply_markup=list_kb(to_places))
        return

    await state.update_data(to_place=to_place)
    await message.answer("Введите количество для перемещения:", reply_markup=back_kb())
    await state.set_state(MoveFlow.waiting_amount)


@dp.message(MoveFlow.waiting_amount)
async def move_save(message: Message, state: FSMContext):
    txt = message.text.strip()
    if txt in ["⬅ Назад", "🏠 Главное меню"]:
        await state.clear()
        await message.answer("Главное меню", reply_markup=menu_for(message))
        return

    try:
        amount = float(txt.replace(",", "."))
    except:
        await message.answer("Введите число (например 10 или 2.5).", reply_markup=back_kb())
        return

    amount = abs(amount)
    data = await state.get_data()
    operator = data["operator"]
    category = data["category"]
    from_place = data["from_place"]
    to_place = data["to_place"]
    now = datetime.now().isoformat()

    async with aiosqlite.connect(DB_PATH) as db:
        # лог перемещения
        await db.execute("""
            INSERT INTO transfers (operator, category, from_place, to_place, amount, created_at)
            VALUES (?, ?, ?, ?, ?, ?)
        """, (operator, category, from_place, to_place, amount, now))

        # уменьшаем там, откуда
        await db.execute("""
            INSERT INTO records (operator, category, place, amount, created_at)
            VALUES (?, ?, ?, ?, ?)
        """, (operator, category, from_place, -amount, now))

        # увеличиваем там, куда
        await db.execute("""
            INSERT INTO records (operator, category, place, amount, created_at)
            VALUES (?, ?, ?, ?, ?)
        """, (operator, category, to_place, amount, now))

        await db.commit()

    await state.clear()
    await message.answer("Перемещение сохранено ✅", reply_markup=menu_for(message))


# ================= СТАТИСТИКА =================

async def _writeoff_types_block_all() -> str:
    async with aiosqlite.connect(DB_PATH) as db:
        cur = await db.execute("""
        SELECT wtype, SUM(amount)
        FROM writeoffs
        GROUP BY wtype
        ORDER BY wtype
        """)
        rows = await cur.fetchall()

    text = "Списания по типам:\n\n"
    if not rows:
        text += "Нет списаний."
    else:
        for t, s in rows:
            text += f"• {t}: {float(s or 0)}\n"
    return text


async def _writeoff_types_block_operator(operator: str) -> str:
    async with aiosqlite.connect(DB_PATH) as db:
        cur = await db.execute("""
        SELECT wtype, SUM(amount)
        FROM writeoffs
        WHERE operator = ?
        GROUP BY wtype
        ORDER BY wtype
        """, (operator,))
        rows = await cur.fetchall()

    text = "Списания по типам:\n\n"
    if not rows:
        text += "Нет списаний."
    else:
        for t, s in rows:
            text += f"• {t}: {float(s or 0)}\n"
    return text


@dp.message(F.text == "📊 Статистика")
async def stats_open(message: Message, state: FSMContext):
    await state.clear()
    if is_admin(message.from_user.id):
        await message.answer("Статистика:", reply_markup=stats_menu_for(message))
        return

    ok, op_name = await require_operator_or_admin(message)
    if not ok:
        return

    # оператору сразу его статистика
    await show_operator_stats_text(message, op_name)
    await message.answer("Выберите отчёт:", reply_markup=stats_menu_for(message))


@dp.message(F.text == "📊 Общая")
async def total_stats(message: Message):
    if not await admin_guard(message):
        return

    async with aiosqlite.connect(DB_PATH) as db:
        cur = await db.execute("""
        SELECT category, COALESCE(place, '—') AS place, SUM(amount)
        FROM records
        GROUP BY category, COALESCE(place, '—')
        ORDER BY category, place
        """)
        presence = await cur.fetchall()

        cur = await db.execute("""
        SELECT category, COALESCE(place, '—') AS place, SUM(amount)
        FROM writeoffs
        GROUP BY category, COALESCE(place, '—')
        ORDER BY category, place
        """)
        writeoffs = await cur.fetchall()

    text = "📊 Общая статистика:\n\nНаличие:\n\n"
    text += format_grouped_with_totals(presence)

    text += SEP + "Списания:\n\n"
    text += format_grouped_with_totals(writeoffs)

    text += SEP + await _writeoff_types_block_all()

    await message.answer(text, reply_markup=stats_menu_for(message))


@dp.message(F.text == "👤 По оператору")
async def stats_by_operator(message: Message, state: FSMContext):
    if not await admin_guard(message):
        return
    ops = await get_operators()
    if not ops:
        await message.answer("Операторов нет.", reply_markup=stats_menu_for(message))
        return
    await message.answer("Выберите оператора:", reply_markup=list_kb(ops, extra_back="⬅ Назад в статистику"))
    await state.set_state(OperatorStatsState.waiting_operator)


async def show_operator_stats_text(message: Message, operator: str):
    async with aiosqlite.connect(DB_PATH) as db:
        cur = await db.execute("""
        SELECT category, COALESCE(place, '—') AS place, SUM(amount)
        FROM records
        WHERE operator = ?
        GROUP BY category, COALESCE(place, '—')
        ORDER BY category, place
        """, (operator,))
        presence = await cur.fetchall()

        cur = await db.execute("""
        SELECT category, COALESCE(place, '—') AS place, SUM(amount)
        FROM writeoffs
        WHERE operator = ?
        GROUP BY category, COALESCE(place, '—')
        ORDER BY category, place
        """, (operator,))
        writeoffs = await cur.fetchall()

    text = f"📊 Статистика оператора {operator}:\n\nНаличие:\n\n"
    text += format_grouped_with_totals(presence)

    text += SEP + "Списания:\n\n"
    text += format_grouped_with_totals(writeoffs)

    text += SEP + await _writeoff_types_block_operator(operator)

    await message.answer(text, reply_markup=stats_menu_for(message))


@dp.message(OperatorStatsState.waiting_operator)
async def stats_operator_choice_admin(message: Message, state: FSMContext):
    if not is_admin(message.from_user.id):
        await state.clear()
        return
    operator = message.text.strip()
    if operator in ["⬅ Назад в статистику", "🏠 Главное меню"]:
        await state.clear()
        if operator == "🏠 Главное меню":
            await message.answer("Главное меню", reply_markup=menu_for(message))
        else:
            await message.answer("Статистика:", reply_markup=stats_menu_for(message))
        return
    await state.clear()
    await show_operator_stats_text(message, operator)


@dp.message(F.text == "📅 За период")
async def ask_start(message: Message, state: FSMContext):
    await message.answer("Введите дату начала (ГГГГ-ММ-ДД):", reply_markup=back_to_stats_kb())
    await state.set_state(PeriodState.waiting_start)


@dp.message(PeriodState.waiting_start)
async def ask_end(message: Message, state: FSMContext):
    start = message.text.strip()
    if start in ["⬅ Назад в статистику", "🏠 Главное меню"]:
        await state.clear()
        await message.answer("Статистика:", reply_markup=stats_menu_for(message))
        return
    await state.update_data(start=start)
    await message.answer("Введите дату конца (ГГГГ-ММ-ДД):", reply_markup=back_to_stats_kb())
    await state.set_state(PeriodState.waiting_end)


@dp.message(PeriodState.waiting_end)
async def show_period(message: Message, state: FSMContext):
    end = message.text.strip()
    if end in ["⬅ Назад в статистику", "🏠 Главное меню"]:
        await state.clear()
        await message.answer("Статистика:", reply_markup=stats_menu_for(message))
        return

    data = await state.get_data()
    start = data.get("start")
    await state.clear()

    op_filter = None
    if not is_admin(message.from_user.id):
        ok, op_name = await require_operator_or_admin(message)
        if not ok:
            return
        op_filter = op_name

    async with aiosqlite.connect(DB_PATH) as db:
        if op_filter:
            cur = await db.execute("""
            SELECT category, COALESCE(place, '—') AS place, SUM(amount)
            FROM records
            WHERE operator = ? AND date(created_at) BETWEEN ? AND ?
            GROUP BY category, COALESCE(place, '—')
            ORDER BY category, place
            """, (op_filter, start, end))
        else:
            cur = await db.execute("""
            SELECT category, COALESCE(place, '—') AS place, SUM(amount)
            FROM records
            WHERE date(created_at) BETWEEN ? AND ?
            GROUP BY category, COALESCE(place, '—')
            ORDER BY category, place
            """, (start, end))
        rows = await cur.fetchall()

    title = f"📅 За период {start} — {end}"
    if op_filter:
        title += f" (оператор: {op_filter})"

    text = title + ":\n\n"
    text += format_grouped_with_totals(rows)

    await message.answer(text, reply_markup=stats_menu_for(message))


@dp.message(F.text == "📈 Сравнение месяцев")
async def compare_months(message: Message):
    op_filter = None
    if not is_admin(message.from_user.id):
        ok, op_name = await require_operator_or_admin(message)
        if not ok:
            return
        op_filter = op_name

    now = datetime.now()
    current = now.strftime("%Y-%m")
    previous = (now - relativedelta(months=1)).strftime("%Y-%m")

    async with aiosqlite.connect(DB_PATH) as db:
        if op_filter:
            cur = await db.execute(
                "SELECT SUM(amount) FROM records WHERE operator=? AND strftime('%Y-%m', created_at)=?",
                (op_filter, current)
            )
            current_sum = float((await cur.fetchone())[0] or 0)

            cur = await db.execute(
                "SELECT SUM(amount) FROM records WHERE operator=? AND strftime('%Y-%m', created_at)=?",
                (op_filter, previous)
            )
            previous_sum = float((await cur.fetchone())[0] or 0)
        else:
            cur = await db.execute("SELECT SUM(amount) FROM records WHERE strftime('%Y-%m', created_at)=?", (current,))
            current_sum = float((await cur.fetchone())[0] or 0)
            cur = await db.execute("SELECT SUM(amount) FROM records WHERE strftime('%Y-%m', created_at)=?", (previous,))
            previous_sum = float((await cur.fetchone())[0] or 0)

    diff = current_sum - previous_sum
    percent = (diff / previous_sum * 100) if previous_sum != 0 else 0.0

    header = "📈 Сравнение месяцев (остаток, бонусы не вычитаются)"
    if op_filter:
        header += f" — {op_filter}"

    text = (
        f"{header}:\n\n"
        f"Текущий месяц ({current}): {current_sum}\n"
        f"Прошлый месяц ({previous}): {previous_sum}\n"
        f"Разница: {diff}\n"
        f"Изменение: {round(percent, 2)}%"
    )
    await message.answer(text, reply_markup=stats_menu_for(message))


@dp.message(F.text == "📉 Списания (по типам)")
async def writeoff_stats(message: Message):
    op_filter = None
    if not is_admin(message.from_user.id):
        ok, op_name = await require_operator_or_admin(message)
        if not ok:
            return
        op_filter = op_name

    async with aiosqlite.connect(DB_PATH) as db:
        if op_filter:
            cur = await db.execute("""
            SELECT wtype, SUM(amount)
            FROM writeoffs
            WHERE operator = ?
            GROUP BY wtype
            ORDER BY wtype
            """, (op_filter,))
        else:
            cur = await db.execute("""
            SELECT wtype, SUM(amount)
            FROM writeoffs
            GROUP BY wtype
            ORDER BY wtype
            """)
        by_type = await cur.fetchall()

    text = "📉 Списания (по типам):\n\n"
    if not by_type:
        text += "Пока нет списаний."
    else:
        for t, s in by_type:
            text += f"• {t}: {float(s or 0)}\n"

    await message.answer(text, reply_markup=stats_menu_for(message))


# ================= ЭКСПОРТ EXCEL: СВОДКА ТЕКУЩЕЙ СТАТИСТИКИ =================

def autosize(ws):
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            try:
                max_len = max(max_len, len(str(cell.value)) if cell.value is not None else 0)
            except:
                pass
        ws.column_dimensions[col_letter].width = min(max(12, max_len + 2), 40)


async def fetch_summary(db: aiosqlite.Connection):
    # Общая наличие (остаток)
    cur = await db.execute("""
        SELECT category, COALESCE(place, '—') as place, SUM(amount) as qty
        FROM records
        GROUP BY category, COALESCE(place, '—')
        ORDER BY category, place
    """)
    total_presence = await cur.fetchall()

    # Общая списания
    cur = await db.execute("""
        SELECT category, COALESCE(place, '—') as place, SUM(amount) as qty
        FROM writeoffs
        GROUP BY category, COALESCE(place, '—')
        ORDER BY category, place
    """)
    total_writeoffs = await cur.fetchall()

    # Списания по типам (общие)
    cur = await db.execute("""
        SELECT wtype, SUM(amount) as qty
        FROM writeoffs
        GROUP BY wtype
        ORDER BY wtype
    """)
    writeoff_types = await cur.fetchall()

    # Списания по типам детально: type -> category -> place
    cur = await db.execute("""
        SELECT wtype, category, COALESCE(place, '—') as place, SUM(amount) as qty
        FROM writeoffs
        GROUP BY wtype, category, COALESCE(place, '—')
        ORDER BY wtype, category, place
    """)
    writeoff_types_detail = await cur.fetchall()

    # Операторы
    cur = await db.execute("SELECT name FROM operators ORDER BY name")
    ops = [r[0] for r in await cur.fetchall()]

    # Наличие и списания по операторам
    operators_presence = []
    operators_writeoffs = []
    for op in ops:
        cur = await db.execute("""
            SELECT operator, category, COALESCE(place, '—') as place, SUM(amount) as qty
            FROM records
            WHERE operator=?
            GROUP BY operator, category, COALESCE(place, '—')
            ORDER BY category, place
        """, (op,))
        operators_presence.extend(await cur.fetchall())

        cur = await db.execute("""
            SELECT operator, category, COALESCE(place, '—') as place, SUM(amount) as qty
            FROM writeoffs
            WHERE operator=?
            GROUP BY operator, category, COALESCE(place, '—')
            ORDER BY category, place
        """, (op,))
        operators_writeoffs.extend(await cur.fetchall())

    return {
        "total_presence": total_presence,
        "total_writeoffs": total_writeoffs,
        "writeoff_types": writeoff_types,
        "writeoff_types_detail": writeoff_types_detail,
        "operators_presence": operators_presence,
        "operators_writeoffs": operators_writeoffs,
        "operators": ops
    }


def add_table_with_totals(ws, title, headers, rows, group_idx_cat, group_idx_place, value_idx):
    ws.append([title])
    ws.append(headers)

    by_cat = {}
    for r in rows:
        cat = r[group_idx_cat]
        place = r[group_idx_place]
        val = float(r[value_idx] or 0)
        by_cat.setdefault(cat, []).append((place, val))

    if not by_cat:
        ws.append(["Нет данных"])
        ws.append([])
        return

    for cat in sorted(by_cat.keys()):
        total = 0.0
        for place, val in sorted(by_cat[cat], key=lambda x: x[0]):
            ws.append([cat, place, val])
            total += val
        ws.append([cat, "Итого", total])
        ws.append([])


@dp.message(F.text == "📤 Выгрузить Excel")
async def export_excel(message: Message):
    if not await admin_guard(message):
        return

    async with aiosqlite.connect(DB_PATH) as db:
        data = await fetch_summary(db)

    wb = Workbook()

    # ---- Общая_Наличие ----
    ws = wb.active
    ws.title = "Общая_Наличие"
    add_table_with_totals(
        ws,
        "ОБЩЕЕ НАЛИЧИЕ (остаток на текущий момент)",
        ["Товар", "Пункт", "Количество"],
        data["total_presence"],
        group_idx_cat=0, group_idx_place=1, value_idx=2
    )
    autosize(ws)

    # ---- Общая_Списания ----
    ws2 = wb.create_sheet("Общая_Списания")
    add_table_with_totals(
        ws2,
        "ОБЩИЕ СПИСАНИЯ (сумма за всё время)",
        ["Товар", "Пункт", "Количество"],
        data["total_writeoffs"],
        group_idx_cat=0, group_idx_place=1, value_idx=2
    )
    autosize(ws2)

    # ---- Операторы_Наличие ----
    ws3 = wb.create_sheet("Операторы_Наличие")
    ws3.append(["НАЛИЧИЕ ПО ОПЕРАТОРАМ"])
    ws3.append(["Оператор", "Товар", "Пункт", "Количество"])

    by_op_cat = {}
    for op, cat, place, qty in data["operators_presence"]:
        by_op_cat.setdefault(op, {}).setdefault(cat, []).append((place, float(qty or 0)))

    if not by_op_cat:
        ws3.append(["Нет данных"])
    else:
        for op in sorted(by_op_cat.keys()):
            ws3.append([op, "", "", ""])
            for cat in sorted(by_op_cat[op].keys()):
                total = 0.0
                for place, val in sorted(by_op_cat[op][cat], key=lambda x: x[0]):
                    ws3.append([op, cat, place, val])
                    total += val
                ws3.append([op, cat, "Итого", total])
                ws3.append([])
            ws3.append([])
    autosize(ws3)

    # ---- Операторы_Списания ----
    ws4 = wb.create_sheet("Операторы_Списания")
    ws4.append(["СПИСАНИЯ ПО ОПЕРАТОРАМ"])
    ws4.append(["Оператор", "Товар", "Пункт", "Количество"])

    by_op_cat = {}
    for op, cat, place, qty in data["operators_writeoffs"]:
        by_op_cat.setdefault(op, {}).setdefault(cat, []).append((place, float(qty or 0)))

    if not by_op_cat:
        ws4.append(["Нет данных"])
    else:
        for op in sorted(by_op_cat.keys()):
            ws4.append([op, "", "", ""])
            for cat in sorted(by_op_cat[op].keys()):
                total = 0.0
                for place, val in sorted(by_op_cat[op][cat], key=lambda x: x[0]):
                    ws4.append([op, cat, place, val])
                    total += val
                ws4.append([op, cat, "Итого", total])
                ws4.append([])
            ws4.append([])
    autosize(ws4)

    # ---- Списания_по_типам ----
    ws5 = wb.create_sheet("Списания_по_типам")
    ws5.append(["СПИСАНИЯ ПО ТИПАМ (общие)"])
    ws5.append(["Тип", "Сумма"])
    if not data["writeoff_types"]:
        ws5.append(["Нет данных", 0])
    else:
        for t, s in data["writeoff_types"]:
            ws5.append([t, float(s or 0)])
    autosize(ws5)

    # ---- Списания_по_типам_детально ----
    ws6 = wb.create_sheet("Списания_по_типам_детально")
    ws6.append(["СПИСАНИЯ ПО ТИПАМ (детально)"])
    ws6.append(["Тип", "Товар", "Пункт", "Количество"])
    if not data["writeoff_types_detail"]:
        ws6.append(["Нет данных", "", "", 0])
    else:
        for wtype, cat, place, qty in data["writeoff_types_detail"]:
            ws6.append([wtype, cat, place, float(qty or 0)])
    autosize(ws6)

    wb.save(EXPORT_PATH)
    await message.answer_document(FSInputFile(EXPORT_PATH))


# ================= ADMIN: RESET (команда) =================

@dp.message(Command("reset_all"))
async def reset_all(message: Message, state: FSMContext):
    if not await admin_guard(message):
        return
    await message.answer("⚠ Введите ПОДТВЕРЖДАЮ для полного удаления всей статистики и базы.")
    await state.set_state(ResetState.confirm)


@dp.message(ResetState.confirm)
async def confirm_reset(message: Message, state: FSMContext):
    if not is_admin(message.from_user.id):
        await state.clear()
        return

    if message.text.strip() != "ПОДТВЕРЖДАЮ":
        await message.answer("❌ Отменено.")
        await state.clear()
        return

    async with aiosqlite.connect(DB_PATH) as db:
        await db.execute("DELETE FROM records")
        await db.execute("DELETE FROM writeoffs")
        await db.execute("DELETE FROM transfers")
        await db.execute("DELETE FROM operators")
        await db.execute("DELETE FROM categories")
        await db.execute("DELETE FROM places")
        # admins не трогаем
        await db.commit()

    await state.clear()
    await message.answer("🔥 Статистика очищена. Админы сохранены.", reply_markup=menu_for(message))


# ================= ЗАПУСК =================

async def main():
    await init_db()
    await dp.start_polling(bot)

if __name__ == "__main__":
    asyncio.run(main())