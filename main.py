import asyncio
import base64
import io
import json
import logging
import os
import random
import re
import sqlite3
from datetime import datetime
from urllib.parse import quote

import aiohttp
from aiogram import Bot, Dispatcher, F, types
from aiogram.filters import Command
from aiogram.types import (
    BotCommand,
    BufferedInputFile,
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    LabeledPrice,
    PreCheckoutQuery,
)
from docx import Document
from openai import AsyncOpenAI
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

# --- НАСТРОЙКИ И ПЕРЕМЕННЫЕ ОКРУЖЕНИЯ ---
logging.basicConfig(level=logging.INFO)

BOT_TOKEN = (os.getenv("BOT_TOKEN") or "").strip()
AI_API_KEY = (os.getenv("AI_API_KEY") or "").strip()
AI_BASE_URL = (os.getenv("AI_BASE_URL") or "https://openrouter.ai/api/v1").strip()
AI_MODEL = (os.getenv("AI_MODEL") or "openrouter/free").strip()
AI_VISION_MODEL = (os.getenv("AI_VISION_MODEL") or "openrouter/free").strip()
DATA_DIR = (os.getenv("DATA_DIR") or ".").strip()

if DATA_DIR and DATA_DIR != ".":
    os.makedirs(DATA_DIR, exist_ok=True)
DB_PATH = os.path.join(DATA_DIR, "bot.db")

bot = Bot(token=BOT_TOKEN)
dp = Dispatcher()
ai_client = AsyncOpenAI(api_key=AI_API_KEY, base_url=AI_BASE_URL) if AI_API_KEY else None

# Состояния пользователей в памяти
ai_mode_users = set()
img_mode_users = set()
user_bets = {}        # user_id: текущая ставка (по умолчанию 10)
chat_histories = {}   # user_id: история последних сообщений с ИИ

START_BONUS = 25
FREE_IMG_PER_DAY = 2
IMG_PRICE_STARS = 10
BET_OPTIONS = [10, 15, 20, 25, 36, 50, 100, 200]
TOPUP_OPTIONS = [15, 25, 36, 50, 100, 150, 200]

AI_SYSTEM_PROMPT = """Ты — полезный ИИ-ассистент «НейроКент». Отвечай на бытовые, рабочие и учебные вопросы чётко, грамотно и по делу.

Если пользователь просит создать файл Word (.docx, доклад, реферат, заявление, конспект, документ), верни ТОЛЬКО валидный JSON внутри блока ```json ... ``` без лишнего текста до или после:
{
  "type": "docx",
  "filename": "document.docx",
  "title": "Главный заголовок документа",
  "subtitle": "Краткий подзаголовок или дата (необязательно)",
  "sections": [
    {
      "heading": "Название раздела",
      "text": "Подробный связный текст раздела...",
      "bullets": ["Пункт списка 1", "Пункт списка 2"]
    }
  ]
}

Если пользователь просит создать файл Excel (.xlsx, таблицу, смету, расписание, расчёт, график), верни ТОЛЬКО валидный JSON внутри блока ```json ... ``` без лишнего текста до или после:
{
  "type": "xlsx",
  "filename": "table.xlsx",
  "sheet": "Данные",
  "headers": ["Колонка 1", "Колонка 2", "Колонка 3"],
  "rows": [
    ["Значение 1", "Значение 2", "Значение 3"]
  ]
}

Во всех остальных случаях отвечай обычным понятным текстом без JSON."""


# --- БАЗА ДАННЫХ SQLITE (С АВТООБНОВЛЕНИЕМ СТАРОЙ БД) ---
conn = sqlite3.connect(DB_PATH)
cur = conn.cursor()
cur.execute("""
CREATE TABLE IF NOT EXISTS users (
    user_id INTEGER PRIMARY KEY,
    username TEXT DEFAULT '',
    first_name TEXT DEFAULT '',
    stars INTEGER DEFAULT 25,
    games_played INTEGER DEFAULT 0,
    total_won INTEGER DEFAULT 0,
    created_at TEXT DEFAULT '',
    img_date TEXT DEFAULT '',
    img_count INTEGER DEFAULT 0
)
""")
conn.commit()

# Автоматически добавляем новые колонки, если осталась старая база bot.db
cur.execute("PRAGMA table_info(users)")
existing_cols = {row[1] for row in cur.fetchall()}
migrations = {
    "username": "TEXT DEFAULT ''",
    "first_name": "TEXT DEFAULT ''",
    "games_played": "INTEGER DEFAULT 0",
    "total_won": "INTEGER DEFAULT 0",
    "created_at": "TEXT DEFAULT ''",
    "img_date": "TEXT DEFAULT ''",
    "img_count": "INTEGER DEFAULT 0",
}
for col_name, col_def in migrations.items():
    if col_name not in existing_cols:
        cur.execute(f"ALTER TABLE users ADD COLUMN {col_name} {col_def}")
conn.commit()


def ensure_user(user: types.User) -> None:
    cur.execute("SELECT user_id FROM users WHERE user_id = ?", (user.id,))
    if cur.fetchone() is None:
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        cur.execute(
            """
            INSERT INTO users (user_id, username, first_name, stars, games_played, total_won, created_at, img_date, img_count)
            VALUES (?, ?, ?, ?, 0, 0, ?, '', 0)
            """,
            (user.id, user.username or "", user.first_name or "", START_BONUS, now_str),
        )
        conn.commit()


def get_stars(user_id: int) -> int:
    cur.execute("SELECT stars FROM users WHERE user_id = ?", (user_id,))
    row = cur.fetchone()
    if row is None:
        cur.execute(
            "INSERT INTO users (user_id, stars) VALUES (?, ?)",
            (user_id, START_BONUS),
        )
        conn.commit()
        return START_BONUS
    return row[0]


def update_stars(user_id: int, delta: int) -> int:
    current = get_stars(user_id)
    new_balance = max(0, current + delta)
    cur.execute("UPDATE users SET stars = ? WHERE user_id = ?", (new_balance, user_id))
    conn.commit()
    return new_balance


def record_game_stats(user_id: int, won_amount: int) -> None:
    cur.execute(
        """
        UPDATE users
        SET games_played = COALESCE(games_played, 0) + 1,
            total_won = COALESCE(total_won, 0) + ?
        WHERE user_id = ?
        """,
        (max(0, won_amount), user_id),
    )
    conn.commit()


def get_user_stats(user_id: int) -> tuple:
    stars = get_stars(user_id)
    cur.execute(
        "SELECT COALESCE(games_played, 0), COALESCE(total_won, 0) FROM users WHERE user_id = ?",
        (user_id,),
    )
    row = cur.fetchone()
    if row is None:
        return stars, 0, 0
    return stars, row[0], row[1]


def get_img_quota(user_id: int) -> tuple:
    today = datetime.now().strftime("%Y-%m-%d")
    cur.execute(
        "SELECT COALESCE(img_date, ''), COALESCE(img_count, 0) FROM users WHERE user_id = ?",
        (user_id,),
    )
    row = cur.fetchone()
    if row is None or row[0] != today:
        return 0, FREE_IMG_PER_DAY
    used = row[1]
    free_left = max(0, FREE_IMG_PER_DAY - used)
    return used, free_left


def increment_img_usage(user_id: int) -> int:
    today = datetime.now().strftime("%Y-%m-%d")
    used, _ = get_img_quota(user_id)
    new_count = used + 1
    cur.execute(
        "UPDATE users SET img_date = ?, img_count = ? WHERE user_id = ?",
        (today, new_count, user_id),
    )
    conn.commit()
    return new_count


# --- ГЕНЕРАЦИЯ WORD (.DOCX) И EXCEL (.XLSX) ---
def build_docx(data: dict) -> io.BytesIO:
    doc = Document()

    title = str(data.get("title") or "").strip()
    if title:
        doc.add_heading(title, level=0)

    subtitle = str(data.get("subtitle") or "").strip()
    if subtitle:
        sub_p = doc.add_paragraph(subtitle)
        sub_p.italic = True

    sections = data.get("sections") or []
    for sec in sections:
        if not isinstance(sec, dict):
            continue
        heading = str(sec.get("heading") or "").strip()
        if heading:
            doc.add_heading(heading, level=1)

        text = str(sec.get("text") or "").strip()
        if text:
            for paragraph in text.split("\n"):
                if paragraph.strip():
                    doc.add_paragraph(paragraph.strip())

        bullets = sec.get("bullets") or []
        for item in bullets:
            if str(item).strip():
                doc.add_paragraph(str(item).strip(), style="List Bullet")

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf


def build_xlsx(data: dict) -> io.BytesIO:
    wb = Workbook()
    ws = wb.active
    sheet_name = str(data.get("sheet") or "Лист 1").strip()[:31]
    ws.title = sheet_name or "Лист 1"

    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="2B547E", end_color="2B547E", fill_type="solid")

    headers = data.get("headers") or []
    if headers:
        clean_headers = [str(h) for h in headers]
        ws.append(clean_headers)
        for col_idx in range(1, len(clean_headers) + 1):
            cell = ws.cell(row=1, column=col_idx)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")

    rows = data.get("rows") or []
    for row in rows:
        if isinstance(row, list):
            ws.append([val if isinstance(val, (int, float)) else str(val) for val in row])

    for column_cells in ws.columns:
        max_len = 0
        col_letter = column_cells[0].column_letter
        for cell in column_cells:
            val_len = len(str(cell.value or ""))
            if val_len > max_len:
                max_len = val_len
        ws.column_dimensions[col_letter].width = min(max_len + 4, 45)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


# --- ГЕНЕРАЦИЯ ИЗОБРАЖЕНИЙ ---
async def translate_to_image_prompt(user_text: str) -> str:
    if not ai_client:
        return user_text
    try:
        resp = await ai_client.chat.completions.create(
            model=AI_MODEL,
            messages=[
                {
                    "role": "system",
                    "content": (
                        "Translate the user's image description into a concise, vivid English prompt "
                        "for an AI image generator. Return ONLY the English prompt without quotes or explanations."
                    ),
                },
                {"role": "user", "content": user_text},
            ],
        )
        translated = (resp.choices[0].message.content or "").strip()
        return translated if translated else user_text
    except Exception:
        return user_text


async def fetch_generated_image(prompt: str) -> bytes:
    seed = random.randint(1, 9999999)
    url = f"https://image.pollinations.ai/prompt/{quote(prompt)}?width=1024&height=1024&nologo=true&seed={seed}"
    timeout = aiohttp.ClientTimeout(total=90)
    async with aiohttp.ClientSession(timeout=timeout) as session:
        async with session.get(url) as resp:
            if resp.status != 200:
                raise RuntimeError(f"Сервис генерации вернул код {resp.status}")
            data = await resp.read()
            if len(data) < 1000:
                raise RuntimeError("Получен пустой ответ от сервиса генерации")
            return data


# --- КЛАВИАТУРЫ И ИНТЕРФЕЙС ---
def main_menu(user_id: int) -> InlineKeyboardMarkup:
    stars = get_stars(user_id)
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(text="🤖 Нейросеть", callback_data="ai_start"),
                InlineKeyboardButton(text="🎨 Создать фото", callback_data="img_start"),
            ],
            [
                InlineKeyboardButton(text="🎮 Мини-игры", callback_data="games_menu"),
                InlineKeyboardButton(text=f"👤 Профиль ({stars} ⭐)", callback_data="profile"),
            ],
            [
                InlineKeyboardButton(text="⭐ Пополнить", callback_data="buy_stars"),
                InlineKeyboardButton(text="ℹ️ Как это работает", callback_data="help_menu"),
            ],
        ]
    )


def games_menu(user_id: int) -> InlineKeyboardMarkup:
    bet = user_bets.get(user_id, 10)
    row1 = BET_OPTIONS[:4]  # 10, 15, 20, 25
    row2 = BET_OPTIONS[4:]  # 36, 50, 100, 200
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(
                    text=f"{'✅' if bet == b else ''}{b}⭐",
                    callback_data=f"bet_{b}",
                )
                for b in row1
            ],
            [
                InlineKeyboardButton(
                    text=f"{'✅' if bet == b else ''}{b}⭐",
                    callback_data=f"bet_{b}",
                )
                for b in row2
            ],
            [
                InlineKeyboardButton(text="🪙 Монетка (x1.85)", callback_data="play_coin"),
                InlineKeyboardButton(text="🎲 Кубик 4-6 (x1.85)", callback_data="play_dice"),
            ],
            [
                InlineKeyboardButton(text="💣 Мины 3/5 (x1.50)", callback_data="play_mines"),
                InlineKeyboardButton(text="🎰 Слоты (до x5)", callback_data="play_slots"),
            ],
            [
                InlineKeyboardButton(text="⭐ Пополнить звёзды", callback_data="buy_stars"),
                InlineKeyboardButton(text="⬅️ В меню", callback_data="back_main"),
            ],
        ]
    )


def ai_menu_kb() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(text="🧹 Очистить диалог", callback_data="ai_clear"),
                InlineKeyboardButton(text="⬅️ В главное меню", callback_data="back_main"),
            ]
        ]
    )


def img_menu_kb() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(text="⭐ Пополнить звёзды", callback_data="buy_stars"),
                InlineKeyboardButton(text="⬅️ В главное меню", callback_data="back_main"),
            ]
        ]
    )


def back_to_main_kb() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="⬅️ В главное меню", callback_data="back_main")]
        ]
    )


# --- КОМАНДЫ НИЖНЕГО МЕНЮ ---
@dp.message(Command("start"))
async def cmd_start(message: types.Message):
    ensure_user(message.from_user)
    ai_mode_users.discard(message.from_user.id)
    img_mode_users.discard(message.from_user.id)
    stars = get_stars(message.from_user.id)
    await message.answer(
        f"👋 Привет, {message.from_user.first_name}!\n\n"
        f"Добро пожаловать в **НейроКент** — здесь можно общаться с нейросетью, решать задания по фото, создавать картинки, файлы Word/Excel и играть на звёзды.\n\n"
        f"💰 Твой баланс: **{stars} ⭐**\n"
        f"Выбирай нужный раздел ниже:",
        reply_markup=main_menu(message.from_user.id),
        parse_mode="Markdown",
    )


@dp.message(Command("ai"))
async def cmd_ai(message: types.Message):
    ensure_user(message.from_user)
    img_mode_users.discard(message.from_user.id)
    ai_mode_users.add(message.from_user.id)
    await message.answer(
        "🤖 **Режим нейросети включён.**\n\n"
        "• Задай любой вопрос текстом\n"
        "• **Скинь фото задания** — я разберу и решу его\n"
        "• Попроси сделать файл: *«Сделай доклад про историю права в Ворде»* или *«Сделай таблицу расходов в Экселе»*",
        reply_markup=ai_menu_kb(),
        parse_mode="Markdown",
    )


@dp.message(Command("img"))
async def cmd_img(message: types.Message):
    ensure_user(message.from_user)
    ai_mode_users.discard(message.from_user.id)
    img_mode_users.add(message.from_user.id)
    _, free_left = get_img_quota(message.from_user.id)
    stars = get_stars(message.from_user.id)
    await message.answer(
        f"🎨 **Генерация фотографий**\n\n"
        f"Напиши, что нужно нарисовать (на русском или английском).\n"
        f"• Бесплатно сегодня осталось: **{free_left} из {FREE_IMG_PER_DAY}**\n"
        f"• Сверх лимита: **{IMG_PRICE_STARS} ⭐** за 1 фото\n"
        f"• Твой баланс: **{stars} ⭐**",
        reply_markup=img_menu_kb(),
        parse_mode="Markdown",
    )


@dp.message(Command("games"))
async def cmd_games(message: types.Message):
    ensure_user(message.from_user)
    ai_mode_users.discard(message.from_user.id)
    img_mode_users.discard(message.from_user.id)
    stars = get_stars(message.from_user.id)
    bet = user_bets.get(message.from_user.id, 10)
    await message.answer(
        f"🎮 **Мини-игры на звёзды**\n"
        f"Баланс: **{stars} ⭐** | Текущая ставка: **{bet} ⭐**\n\n"
        f"Выбери размер ставки и запускай игру:",
        reply_markup=games_menu(message.from_user.id),
        parse_mode="Markdown",
    )


@dp.message(Command("balance"))
async def cmd_balance(message: types.Message):
    ensure_user(message.from_user)
    ai_mode_users.discard(message.from_user.id)
    img_mode_users.discard(message.from_user.id)
    stars, played, total_won = get_user_stats(message.from_user.id)
    _, free_left = get_img_quota(message.from_user.id)
    kb = InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="⭐ Пополнить баланс", callback_data="buy_stars")],
            [InlineKeyboardButton(text="🎮 Перейти к играм", callback_data="games_menu")],
            [InlineKeyboardButton(text="⬅️ В главное меню", callback_data="back_main")],
        ]
    )
    await message.answer(
        f"👤 **Твой профиль**\n\n"
        f"🆔 ID: `{message.from_user.id}`\n"
        f"💰 Баланс: **{stars} ⭐**\n"
        f"🎨 Бесплатных фото сегодня: **{free_left}/{FREE_IMG_PER_DAY}**\n"
        f"🎲 Сыграно игр: **{played}**\n"
        f"🏆 Всего выиграно: **{total_won} ⭐**",
        reply_markup=kb,
        parse_mode="Markdown",
    )


@dp.message(Command("help"))
async def cmd_help(message: types.Message):
    ensure_user(message.from_user)
    ai_mode_users.discard(message.from_user.id)
    img_mode_users.discard(message.from_user.id)
    await message.answer(
        "ℹ️ **Как пользоваться ботом НейроКент:**\n\n"
        "• **🤖 Нейросеть (`/ai`)** — отвечает на вопросы, решает задания по фото и собирает файлы Word (`.docx`) и Excel (`.xlsx`).\n"
        f"• **🎨 Создать фото (`/img`)** — {FREE_IMG_PER_DAY} бесплатные генерации в день, далее `{IMG_PRICE_STARS} ⭐` за фото.\n"
        "• **🎮 Мини-игры (`/games`)** — 4 игры со ставками от `10` до `200 ⭐`. Каждому новому игроку дарим `25 ⭐` на старт.\n"
        "• **⭐ Пополнение (`/balance`)** — мгновенная покупка звёзд от `15` до `200 ⭐` через Telegram Stars.",
        reply_markup=back_to_main_kb(),
        parse_mode="Markdown",
    )


# --- НАВИГАЦИЯ ПО ИНЛАЙН-КНОПКАМ ---
@dp.callback_query(F.data == "back_main")
async def cb_back(call: types.CallbackQuery):
    ai_mode_users.discard(call.from_user.id)
    img_mode_users.discard(call.from_user.id)
    stars = get_stars(call.from_user.id)
    await call.message.edit_text(
        f"🏠 **Главное меню**\n💰 Баланс: **{stars} ⭐**\n\nВыбирай раздел:",
        reply_markup=main_menu(call.from_user.id),
        parse_mode="Markdown",
    )


@dp.callback_query(F.data == "profile")
async def cb_profile(call: types.CallbackQuery):
    stars, played, total_won = get_user_stats(call.from_user.id)
    _, free_left = get_img_quota(call.from_user.id)
    kb = InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="⭐ Пополнить баланс", callback_data="buy_stars")],
            [InlineKeyboardButton(text="🎮 Перейти к играм", callback_data="games_menu")],
            [InlineKeyboardButton(text="⬅️ В главное меню", callback_data="back_main")],
        ]
    )
    await call.message.edit_text(
        f"👤 **Твой профиль**\n\n"
        f"🆔 ID: `{call.from_user.id}`\n"
        f"💰 Баланс: **{stars} ⭐**\n"
        f"🎨 Бесплатных фото сегодня: **{free_left}/{FREE_IMG_PER_DAY}**\n"
        f"🎲 Сыграно игр: **{played}**\n"
        f"🏆 Всего выиграно: **{total_won} ⭐**",
        reply_markup=kb,
        parse_mode="Markdown",
    )


@dp.callback_query(F.data == "help_menu")
async def cb_help(call: types.CallbackQuery):
    await call.message.edit_text(
        "ℹ️ **Как пользоваться ботом НейроКент:**\n\n"
        "• **🤖 Нейросеть** — отвечает на вопросы, решает задания по фото и создаёт файлы Word/Excel.\n"
        f"• **🎨 Создать фото** — {FREE_IMG_PER_DAY} бесплатные генерации в день, далее `{IMG_PRICE_STARS} ⭐`.\n"
        "• **🎮 Мини-игры** — Монетка (`x1.85`), Кубик (`x1.85`), Мины (`x1.50`), Слоты (до `x5`). Ставки от `10` до `200 ⭐`.\n"
        "• **🎁 Бонус** — каждый новый игрок получает `25 ⭐` на старт.",
        reply_markup=back_to_main_kb(),
        parse_mode="Markdown",
    )


# --- МЕНЮ ИГР И ВЫБОР СТАВКИ ---
@dp.callback_query(F.data == "games_menu")
async def cb_games(call: types.CallbackQuery):
    ai_mode_users.discard(call.from_user.id)
    img_mode_users.discard(call.from_user.id)
    stars = get_stars(call.from_user.id)
    bet = user_bets.get(call.from_user.id, 10)
    await call.message.edit_text(
        f"🎮 **Мини-игры на звёзды**\n"
        f"Баланс: **{stars} ⭐** | Ставка: **{bet} ⭐**\n\n"
        f"Выбери ставку и игру:",
        reply_markup=games_menu(call.from_user.id),
        parse_mode="Markdown",
    )


@dp.callback_query(F.data.startswith("bet_"))
async def cb_set_bet(call: types.CallbackQuery):
    bet = int(call.data.split("_")[1])
    if user_bets.get(call.from_user.id, 10) == bet:
        return await call.answer()
    if bet in BET_OPTIONS:
        user_bets[call.from_user.id] = bet
    await cb_games(call)


def check_balance(user_id: int) -> tuple:
    bet = user_bets.get(user_id, 10)
    stars = get_stars(user_id)
    return (stars >= bet), bet, stars


# --- 4 МИНИ-ИГРЫ ---
@dp.callback_query(F.data == "play_coin")
async def play_coin(call: types.CallbackQuery):
    ok, bet, _ = check_balance(call.from_user.id)
    if not ok:
        return await call.answer("Недостаточно звёзд для этой ставки!", show_alert=True)

    update_stars(call.from_user.id, -bet)
    if random.random() < 0.5:
        win = int(bet * 1.85)
        bal = update_stars(call.from_user.id, win)
        record_game_stats(call.from_user.id, win)
        text = f"🪙 Выпал **Орёл**! Выигрыш **+{win} ⭐**\nБаланс: **{bal} ⭐**"
    else:
        bal = get_stars(call.from_user.id)
        record_game_stats(call.from_user.id, 0)
        text = f"🪙 Выпала **Решка**. Проигрыш **-{bet} ⭐**\nБаланс: **{bal} ⭐**"

    await call.message.edit_text(
        text,
        reply_markup=games_menu(call.from_user.id),
        parse_mode="Markdown",
    )


@dp.callback_query(F.data == "play_dice")
async def play_dice(call: types.CallbackQuery):
    ok, bet, _ = check_balance(call.from_user.id)
    if not ok:
        return await call.answer("Недостаточно звёзд для этой ставки!", show_alert=True)

    update_stars(call.from_user.id, -bet)
    dice_msg = await call.message.answer_dice(emoji="🎲")
    await asyncio.sleep(3)
    val = dice_msg.dice.value

    if val >= 4:
        win = int(bet * 1.85)
        bal = update_stars(call.from_user.id, win)
        record_game_stats(call.from_user.id, win)
        text = f"🎲 Выпало **{val}**! Победа **+{win} ⭐**\nБаланс: **{bal} ⭐**"
    else:
        bal = get_stars(call.from_user.id)
        record_game_stats(call.from_user.id, 0)
        text = f"🎲 Выпало **{val}** (нужно 4–6). Проигрыш **-{bet} ⭐**\nБаланс: **{bal} ⭐**"

    await call.message.answer(
        text,
        reply_markup=games_menu(call.from_user.id),
        parse_mode="Markdown",
    )


@dp.callback_query(F.data == "play_mines")
async def play_mines(call: types.CallbackQuery):
    ok, bet, _ = check_balance(call.from_user.id)
    if not ok:
        return await call.answer("Недостаточно звёзд для этой ставки!", show_alert=True)

    update_stars(call.from_user.id, -bet)
    if random.randint(1, 5) <= 3:
        win = int(bet * 1.5)
        bal = update_stars(call.from_user.id, win)
        record_game_stats(call.from_user.id, win)
        text = f"💎 Чистая клетка! Забрал **+{win} ⭐**\nБаланс: **{bal} ⭐**"
    else:
        bal = get_stars(call.from_user.id)
        record_game_stats(call.from_user.id, 0)
        text = f"💣 Бум! Попал на мину. Проигрыш **-{bet} ⭐**\nБаланс: **{bal} ⭐**"

    await call.message.edit_text(
        text,
        reply_markup=games_menu(call.from_user.id),
        parse_mode="Markdown",
    )


@dp.callback_query(F.data == "play_slots")
async def play_slots(call: types.CallbackQuery):
    ok, bet, _ = check_balance(call.from_user.id)
    if not ok:
        return await call.answer("Недостаточно звёзд для этой ставки!", show_alert=True)

    update_stars(call.from_user.id, -bet)
    roll = random.random()

    if roll < 0.088:
        win = bet * 5
        bal = update_stars(call.from_user.id, win)
        record_game_stats(call.from_user.id, win)
        text = f"🎰 **7️⃣ 7️⃣ 7️⃣ ДЖЕКПОТ!** Выигрыш **+{win} ⭐**\nБаланс: **{bal} ⭐**"
    elif roll < 0.388:
        win = int(bet * 1.5)
        bal = update_stars(call.from_user.id, win)
        record_game_stats(call.from_user.id, win)
        text = f"🎰 **🍒 🍒 🍋** Два совпадения! Выигрыш **+{win} ⭐**\nБаланс: **{bal} ⭐**"
    else:
        bal = get_stars(call.from_user.id)
        record_game_stats(call.from_user.id, 0)
        text = f"🎰 **🍋 🍇 🔔** Мимо. Проигрыш **-{bet} ⭐**\nБаланс: **{bal} ⭐**"

    await call.message.edit_text(
        text,
        reply_markup=games_menu(call.from_user.id),
        parse_mode="Markdown",
    )


# --- ПОПОЛНЕНИЕ ЧЕРЕЗ TELEGRAM STARS ---
@dp.callback_query(F.data == "buy_stars")
async def cb_buy_stars(call: types.CallbackQuery):
    row1 = TOPUP_OPTIONS[:4]  # 15, 25, 36, 50
    row2 = TOPUP_OPTIONS[4:]  # 100, 150, 200
    kb = InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(text=f"{amt} ⭐", callback_data=f"direct_{amt}")
                for amt in row1
            ],
            [
                InlineKeyboardButton(text=f"{amt} ⭐", callback_data=f"direct_{amt}")
                for amt in row2
            ],
            [InlineKeyboardButton(text="⬅️ В главное меню", callback_data="back_main")],
        ]
    )
    await call.message.edit_text(
        "⭐ Выбери пакет звёзд для мгновенного пополнения:",
        reply_markup=kb,
    )


@dp.callback_query(F.data.startswith("direct_"))
async def cb_send_invoice(call: types.CallbackQuery):
    amount = int(call.data.split("_")[1])
    await call.message.answer_invoice(
        title=f"Пополнение на {amount} ⭐",
        description=f"Покупка {amount} звёзд в боте НейроКент",
        payload=f"topup_{amount}",
        currency="XTR",
        prices=[LabeledPrice(label=f"{amount} звёзд", amount=amount)],
    )
    await call.answer()


@dp.pre_checkout_query()
async def pre_checkout(query: PreCheckoutQuery):
    await query.answer(ok=True)


@dp.message(F.successful_payment)
async def on_payment(message: types.Message):
    amount = message.successful_payment.total_amount
    bal = update_stars(message.from_user.id, amount)
    await message.answer(
        f"✅ Оплата прошла успешно! Начислено **+{amount} ⭐**.\n"
        f"Твой текущий баланс: **{bal} ⭐**",
        reply_markup=main_menu(message.from_user.id),
        parse_mode="Markdown",
    )


# --- РЕЖИМ НЕЙРОСЕТИ, ФОТО-ЗАДАНИЯ И ГЕНЕРАЦИЯ КАРТИНОК ---
@dp.callback_query(F.data == "ai_start")
async def cb_ai_start(call: types.CallbackQuery):
    img_mode_users.discard(call.from_user.id)
    ai_mode_users.add(call.from_user.id)
    await call.message.edit_text(
        "🤖 **Режим нейросети включён.**\n\n"
        "• Напиши любой вопрос текстом\n"
        "• **Скинь фото задания** — я решу его по шагам\n"
        "• Попроси сделать файл: *«Сделай доклад про Пушкина в Ворде»* или *«Сделай таблицу расходов в Экселе»*",
        reply_markup=ai_menu_kb(),
        parse_mode="Markdown",
    )


@dp.callback_query(F.data == "img_start")
async def cb_img_start(call: types.CallbackQuery):
    ai_mode_users.discard(call.from_user.id)
    img_mode_users.add(call.from_user.id)
    _, free_left = get_img_quota(call.from_user.id)
    stars = get_stars(call.from_user.id)
    await call.message.edit_text(
        f"🎨 **Генерация фотографий**\n\n"
        f"Напиши, что нужно нарисовать (на русском или английском).\n"
        f"• Бесплатно сегодня осталось: **{free_left} из {FREE_IMG_PER_DAY}**\n"
        f"• Сверх лимита: **{IMG_PRICE_STARS} ⭐** за 1 фото\n"
        f"• Твой баланс: **{stars} ⭐**",
        reply_markup=img_menu_kb(),
        parse_mode="Markdown",
    )


@dp.callback_query(F.data == "ai_clear")
async def cb_ai_clear(call: types.CallbackQuery):
    chat_histories.pop(call.from_user.id, None)
    await call.answer("История диалога очищена!", show_alert=False)


def extract_json_payload(text: str):
    match = re.search(r"```json\s*(\{.*?\})\s*```", text, re.S)
    raw = match.group(1) if match else text.strip()
    if raw.startswith("{") and raw.endswith("}"):
        try:
            return json.loads(raw)
        except json.JSONDecodeError:
            return None
    return None


@dp.message(F.photo)
async def handle_photo_task(message: types.Message):
    ensure_user(message.from_user)
    user_id = message.from_user.id
    img_mode_users.discard(user_id)
    ai_mode_users.add(user_id)

    if not ai_client:
        return await message.answer(
            "⚠️ ИИ пока не подключён (добавь переменную `AI_API_KEY` в настройках Bothost).",
            parse_mode="Markdown",
        )

    wait_msg = await message.answer("🔍 Изучаю фото и решаю...")

    try:
        photo = message.photo[-1]
        buf = io.BytesIO()
        await bot.download(photo, destination=buf)
        b64_img = base64.b64encode(buf.getvalue()).decode("utf-8")

        user_prompt = (message.caption or "").strip()
        if not user_prompt:
            user_prompt = (
                "Внимательно изучи изображение. Если на нём учебное задание, задача, тест или вопрос — "
                "подробно реши его по шагам и дай чёткий финальный ответ на русском языке. "
                "Если это просто фото — кратко опиши, что на нём, и спроси, чем помочь."
            )

        resp = await ai_client.chat.completions.create(
            model=AI_VISION_MODEL,
            messages=[
                {
                    "role": "user",
                    "content": [
                        {"type": "text", "text": user_prompt},
                        {
                            "type": "image_url",
                            "image_url": {"url": f"data:image/jpeg;base64,{b64_img}"},
                        },
                    ],
                }
            ],
        )
        reply = (resp.choices[0].message.content or "").strip() or "Не удалось распознать текст на фото."

        history = chat_histories.setdefault(user_id, [])
        history.append({"role": "user", "content": f"[Отправлено фото] {user_prompt}"})
        history.append({"role": "assistant", "content": reply})
        if len(history) > 8:
            chat_histories[user_id] = history[-8:]

        if len(reply) <= 4000:
            await wait_msg.edit_text(reply, reply_markup=ai_menu_kb())
        else:
            await wait_msg.edit_text(reply[:4000])
            await message.answer(reply[4000:8000], reply_markup=ai_menu_kb())

    except Exception as e:
        await wait_msg.edit_text(f"Ошибка при разборе фото: {e}", reply_markup=ai_menu_kb())


@dp.message(F.text)
async def handle_text_modes(message: types.Message):
    ensure_user(message.from_user)
    user_id = message.from_user.id

    if message.text.startswith("/"):
        return

    # --- РЕЖИМ ГЕНЕРАЦИИ ФОТОГРАФИЙ ---
    if user_id in img_mode_users:
        _, free_left = get_img_quota(user_id)
        is_paid = free_left == 0

        if is_paid and get_stars(user_id) < IMG_PRICE_STARS:
            bal = get_stars(user_id)
            return await message.answer(
                f"⛔ Бесплатные генерации на сегодня ({FREE_IMG_PER_DAY}/{FREE_IMG_PER_DAY}) закончились.\n"
                f"Следующая генерация стоит **{IMG_PRICE_STARS} ⭐**, а у тебя сейчас **{bal} ⭐**.\n\n"
                f"Пополни баланс или приходи завтра!",
                reply_markup=img_menu_kb(),
                parse_mode="Markdown",
            )

        wait_msg = await message.answer("🎨 Рисую картинку, подожди 5–15 секунд...")
        try:
            en_prompt = await translate_to_image_prompt(message.text)
            img_bytes = await fetch_generated_image(en_prompt)

            increment_img_usage(user_id)
            if is_paid:
                bal = update_stars(user_id, -IMG_PRICE_STARS)
                status_line = f"Списано: **{IMG_PRICE_STARS} ⭐** | Баланс: **{bal} ⭐**"
            else:
                _, new_free_left = get_img_quota(user_id)
                status_line = f"Бесплатно! Осталось на сегодня: **{new_free_left}/{FREE_IMG_PER_DAY}**"

            await wait_msg.delete()
            return await message.answer_photo(
                BufferedInputFile(img_bytes, filename="neurokent_image.jpg"),
                caption=f"✨ Готово!\n{status_line}\n\nНапиши новый запрос, чтобы создать ещё фото.",
                reply_markup=img_menu_kb(),
                parse_mode="Markdown",
            )
        except Exception as e:
            return await wait_msg.edit_text(
                f"Не удалось создать картинку (звёзды не списаны): {e}",
                reply_markup=img_menu_kb(),
            )

    # --- РЕЖИМ НЕЙРОСЕТИ (ЧАТ + WORD / EXCEL) ---
    if user_id not in ai_mode_users:
        return

    if not ai_client:
        return await message.answer(
            "⚠️ ИИ пока не подключён (добавь переменную `AI_API_KEY` в настройках Bothost).",
            parse_mode="Markdown",
        )

    wait_msg = await message.answer("💭 Думаю...")
    history = chat_histories.setdefault(user_id, [])
    history.append({"role": "user", "content": message.text})
    if len(history) > 8:
        history = history[-8:]
        chat_histories[user_id] = history

    try:
        resp = await ai_client.chat.completions.create(
            model=AI_MODEL,
            messages=[{"role": "system", "content": AI_SYSTEM_PROMPT}] + history,
        )
        reply = resp.choices[0].message.content or ""
        data = extract_json_payload(reply)

        if isinstance(data, dict):
            file_type = data.get("type")

            if file_type == "docx":
                buf = build_docx(data)
                fname = str(data.get("filename") or "document.docx").strip()
                if not fname.endswith(".docx"):
                    fname += ".docx"
                await wait_msg.delete()
                history.append({"role": "assistant", "content": f"Создан файл {fname}"})
                return await message.answer_document(
                    BufferedInputFile(buf.getvalue(), filename=fname),
                    caption=f"📄 Готово! Твой Word-файл: `{fname}`",
                    reply_markup=ai_menu_kb(),
                    parse_mode="Markdown",
                )

            if file_type == "xlsx":
                buf = build_xlsx(data)
                fname = str(data.get("filename") or "table.xlsx").strip()
                if not fname.endswith(".xlsx"):
                    fname += ".xlsx"
                await wait_msg.delete()
                history.append({"role": "assistant", "content": f"Создан файл {fname}"})
                return await message.answer_document(
                    BufferedInputFile(buf.getvalue(), filename=fname),
                    caption=f"📊 Готово! Твой Excel-файл: `{fname}`",
                    reply_markup=ai_menu_kb(),
                    parse_mode="Markdown",
                )

        history.append({"role": "assistant", "content": reply})
        if len(reply) <= 4000:
            await wait_msg.edit_text(reply, reply_markup=ai_menu_kb())
        else:
            await wait_msg.edit_text(reply[:4000])
            await message.answer(reply[4000:8000], reply_markup=ai_menu_kb())

    except Exception as e:
        await wait_msg.edit_text(f"Ошибка ИИ: {e}", reply_markup=ai_menu_kb())


# --- ТОЧКА ВХОДА ---
async def main():
    await bot.set_my_commands(
        [
            BotCommand(command="start", description="🏠 Главное меню"),
            BotCommand(command="ai", description="🤖 Нейросеть, фото-задания и Word/Excel"),
            BotCommand(command="img", description="🎨 Создать фото (2 бесплатно в день)"),
            BotCommand(command="games", description="🎮 Мини-игры на звёзды"),
            BotCommand(command="balance", description="👤 Профиль и пополнение"),
            BotCommand(command="help", description="ℹ️ Как пользоваться ботом"),
        ]
    )
    await dp.start_polling(bot)


if __name__ == "__main__":
    asyncio.run(main())
