import asyncio
import base64
import io
import json
import logging
import os
import random
import re
import sqlite3
import tempfile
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
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

# --- НАСТРОЙКИ И ПЕРЕМЕННЫЕ ОКРУЖЕНИЯ ---
logging.basicConfig(level=logging.INFO)

BOT_TOKEN = (os.getenv("BOT_TOKEN") or "").strip()
AI_API_KEY = (os.getenv("AI_API_KEY") or "").strip()
AI_BASE_URL = (os.getenv("AI_BASE_URL") or "https://openrouter.ai/api/v1").strip()
AI_MODEL = (os.getenv("AI_MODEL") or "openrouter/free").strip()
AI_VISION_MODEL = (os.getenv("AI_VISION_MODEL") or "openrouter/free").strip()
ADMIN_USERNAME = "Paul_Russia07"
ADMIN_ID_ENV = (os.getenv("ADMIN_ID") or "").strip()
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
voice_mode_users = set()
wallet_input_users = set()
withdraw_input_users = set()
pending_voice_files = {}   # user_id: file_id последнего голосового/аудио
user_bets = {}             # user_id: текущая ставка
chat_histories = {}        # user_id: история диалога с ИИ

START_BONUS = 25
FREE_IMG_PER_DAY = 2
IMG_PRICE_STARS = 10
FREE_VOICE_PER_DAY = 2
VOICE_PRICE_STARS = 5
MIN_WITHDRAW_STARS = 200
BET_OPTIONS = [10, 15, 20, 25, 36, 50, 100, 200]
TOPUP_OPTIONS = [15, 25, 36, 50, 100, 150, 200]

LANG_NAMES = {
    "ru": "🇷🇺 Русский",
    "en_us": "🇺🇸 English (US)",
    "en_uk": "🇬🇧 English (UK)",
    "zh": "🇨🇳 中文",
}

LANG_AI_INSTRUCTIONS = {
    "ru": "Всегда отвечай на русском языке.",
    "en_us": "Always respond in natural American English (US spelling and phrasing).",
    "en_uk": "Always respond in natural British English (UK spelling and phrasing).",
    "zh": "请始终使用自然流畅的简体中文回答。",
}

TEXTS = {
    "ru": {
        "welcome": "👋 Привет, {name}!\n\nДобро пожаловать в **НейроКент** — нейросеть, решение задач по фото, работа с файлами, генерация фото, смена голоса, мини-игры и кошелёк.\n\n💰 Баланс: **{stars} ⭐**\nВыбирай раздел:",
        "main_menu": "🏠 **Главное меню**\n💰 Баланс: **{stars} ⭐**\n\nВыбирай раздел:",
        "btn_ai": "🤖 Нейросеть",
        "btn_img": "🎨 Создать фото",
        "btn_voice": "🎙 Смена голоса",
        "btn_games": "🎮 Мини-игры",
        "btn_wallet": "💳 Кошелёк / Вывод",
        "btn_profile": "👤 Профиль ({stars} ⭐)",
        "btn_topup": "⭐ Пополнить",
        "btn_settings": "⚙️ Настройки",
        "btn_help": "ℹ️ Помощь",
        "btn_back": "⬅️ В главное меню",
        "ai_prompt": "🤖 **Режим нейросети включён.**\n\n• Пиши любой вопрос текстом\n• **Скидывай фото задания** с подписью (например: *«кратко и со смыслом»* или *«развёрнуто»*)\n• **Отправляй файлы** (`.docx`, `.xlsx`, `.txt`) с подписью, что с ними сделать\n• Проси создать Word или Excel",
        "img_prompt": "🎨 **Генерация фотографий**\n\nНапиши, что нужно нарисовать.\n• Бесплатно сегодня: **{free}/{total}**\n• Сверх лимита: **{price} ⭐**\n• Баланс: **{stars} ⭐**",
        "voice_prompt": "🎙 **Изменение голоса**\n\nОтправь голосовое сообщение или аудиофайл, а затем выбери один из 4 голосов.\n• Бесплатно сегодня: **{free}/{total}**\n• Сверх лимита: **{price} ⭐**\n• Баланс: **{stars} ⭐**",
        "settings_title": "⚙️ **Настройки**\n\nТекущий язык: **{lang}**\nВыбери новый язык интерфейса и нейросети:",
        "lang_saved": "✅ Язык сохранён: **{lang}**",
    },
    "en_us": {
        "welcome": "👋 Hey, {name}!\n\nWelcome to **NeuroKent** — AI chat, photo problem solver, file assistant, image generator, voice changer, mini-games & wallet.\n\n💰 Balance: **{stars} ⭐**\nChoose a section:",
        "main_menu": "🏠 **Main Menu**\n💰 Balance: **{stars} ⭐**\n\nChoose a section:",
        "btn_ai": "🤖 AI Chat",
        "btn_img": "🎨 Create Image",
        "btn_voice": "🎙 Voice Changer",
        "btn_games": "🎮 Mini-Games",
        "btn_wallet": "💳 Wallet / Withdraw",
        "btn_profile": "👤 Profile ({stars} ⭐)",
        "btn_topup": "⭐ Top Up",
        "btn_settings": "⚙️ Settings",
        "btn_help": "ℹ️ Help",
        "btn_back": "⬅️ Main Menu",
        "ai_prompt": "🤖 **AI Mode is ON.**\n\n• Ask any question\n• **Send a photo of a task** with a caption (e.g., *\"briefly\"* or *\"step-by-step\"*)\n• **Send files** (`.docx`, `.xlsx`, `.txt`) with instructions\n• Ask to generate Word or Excel files",
        "img_prompt": "🎨 **AI Image Generator**\n\nDescribe what you want to generate.\n• Free left today: **{free}/{total}**\n• After limit: **{price} ⭐**\n• Balance: **{stars} ⭐**",
        "voice_prompt": "🎙 **Voice Changer**\n\nSend a voice message or audio file, then pick one of 4 voices.\n• Free left today: **{free}/{total}**\n• After limit: **{price} ⭐**\n• Balance: **{stars} ⭐**",
        "settings_title": "⚙️ **Settings**\n\nCurrent language: **{lang}**\nSelect your preferred language:",
        "lang_saved": "✅ Language updated: **{lang}**",
    },
    "en_uk": {
        "welcome": "👋 Hello, {name}!\n\nWelcome to **NeuroKent** — AI assistant, photo task solver, document helper, image generator, voice changer, mini-games & wallet.\n\n💰 Balance: **{stars} ⭐**\nChoose a section:",
        "main_menu": "🏠 **Main Menu**\n💰 Balance: **{stars} ⭐**\n\nChoose a section:",
        "btn_ai": "🤖 AI Chat",
        "btn_img": "🎨 Create Image",
        "btn_voice": "🎙 Voice Changer",
        "btn_games": "🎮 Mini-Games",
        "btn_wallet": "💳 Wallet / Withdraw",
        "btn_profile": "👤 Profile ({stars} ⭐)",
        "btn_topup": "⭐ Top Up",
        "btn_settings": "⚙️ Settings",
        "btn_help": "ℹ️ Help",
        "btn_back": "⬅️ Main Menu",
        "ai_prompt": "🤖 **AI Mode is active.**\n\n• Ask any question\n• **Send a photo of a task** with a caption (e.g., *\"concisely\"* or *\"in detail\"*)\n• **Send files** (`.docx`, `.xlsx`, `.txt`) with instructions\n• Request Word or Excel documents",
        "img_prompt": "🎨 **AI Image Generator**\n\nDescribe what you would like to create.\n• Free left today: **{free}/{total}**\n• Beyond limit: **{price} ⭐**\n• Balance: **{stars} ⭐**",
        "voice_prompt": "🎙 **Voice Changer**\n\nSend a voice note or audio file, then choose one of 4 voices.\n• Free left today: **{free}/{total}**\n• Beyond limit: **{price} ⭐**\n• Balance: **{stars} ⭐**",
        "settings_title": "⚙️ **Settings**\n\nCurrent language: **{lang}**\nSelect your preferred language:",
        "lang_saved": "✅ Language updated: **{lang}**",
    },
    "zh": {
        "welcome": "👋 你好，{name}！\n\n欢迎使用 **NeuroKent** — AI 聊天、拍照解题、文件处理、AI 生图、变声器、小游戏和钱包。\n\n💰 余额：**{stars} ⭐**\n请选择功能：",
        "main_menu": "🏠 **主菜单**\n💰 余额：**{stars} ⭐**\n\n请选择功能：",
        "btn_ai": "🤖 AI 助手",
        "btn_img": "🎨 生成图片",
        "btn_voice": "🎙 声音变换",
        "btn_games": "🎮 小游戏",
        "btn_wallet": "💳 钱包 / 提现",
        "btn_profile": "👤 个人资料 ({stars} ⭐)",
        "btn_topup": "⭐ 充值",
        "btn_settings": "⚙️ 设置",
        "btn_help": "ℹ️ 帮助",
        "btn_back": "⬅️ 返回主菜单",
        "ai_prompt": "🤖 **AI 模式已开启**\n\n• 发送任何文字问题\n• **发送题目照片**并附说明（如“简短解答”或“详细步骤”）\n• **发送文件**（`.docx`、`.xlsx`、`.txt`）并说明要求\n• 支持生成 Word 或 Excel 文件",
        "img_prompt": "🎨 **AI 图片生成**\n\n请输入你想画的内容。\n• 今日免费剩余：**{free}/{total}**\n• 超出后：**{price} ⭐** / 张\n• 当前余额：**{stars} ⭐**",
        "voice_prompt": "🎙 **声音变换**\n\n发送语音消息或音频文件，然后选择 4 种声音之一。\n• 今日免费剩余：**{free}/{total}**\n• 超出后：**{price} ⭐** / 次\n• 当前余额：**{stars} ⭐**",
        "settings_title": "⚙️ **设置**\n\n当前语言：**{lang}**\n请选择语言：",
        "lang_saved": "✅ 语言已切换为：**{lang}**",
    },
}


def t(user_id: int, key: str, **kwargs) -> str:
    lang = get_user_lang(user_id) or "ru"
    pack = TEXTS.get(lang, TEXTS["ru"])
    template = pack.get(key, TEXTS["ru"].get(key, ""))
    return template.format(**kwargs)


def build_ai_system_prompt(user_id: int) -> str:
    lang = get_user_lang(user_id) or "ru"
    lang_rule = LANG_AI_INSTRUCTIONS.get(lang, LANG_AI_INSTRUCTIONS["ru"])
    return f"""Ты — полезный ИИ-ассистент «НейроКент». {lang_rule}
Отвечай чётко, грамотно и по делу.

Если пользователь просит создать файл Word (.docx, доклад, реферат, заявление, конспект, документ), верни ТОЛЬКО валидный JSON внутри блока ```json ... ``` без лишнего текста до или после:
{{
  "type": "docx",
  "filename": "document.docx",
  "title": "Главный заголовок документа",
  "subtitle": "Краткий подзаголовок (необязательно)",
  "sections": [
    {{
      "heading": "Название раздела",
      "text": "Подробный текст раздела...",
      "bullets": ["Пункт 1", "Пункт 2"]
    }}
  ]
}}

Если пользователь просит создать файл Excel (.xlsx, таблицу, смету, расписание, расчёт), верни ТОЛЬКО валидный JSON внутри блока ```json ... ``` без лишнего текста до или после:
{{
  "type": "xlsx",
  "filename": "table.xlsx",
  "sheet": "Данные",
  "headers": ["Колонка 1", "Колонка 2"],
  "rows": [
    ["Значение 1", "Значение 2"]
  ]
}}

Во всех остальных случаях отвечай обычным понятным текстом без JSON."""


# --- БАЗА ДАННЫХ SQLITE ---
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
    img_count INTEGER DEFAULT 0,
    voice_date TEXT DEFAULT '',
    voice_count INTEGER DEFAULT 0,
    lang TEXT DEFAULT '',
    wallet TEXT DEFAULT ''
)
""")
cur.execute("""
CREATE TABLE IF NOT EXISTS withdrawals (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    user_id INTEGER,
    username TEXT,
    amount INTEGER,
    wallet TEXT,
    status TEXT DEFAULT 'pending',
    created_at TEXT
)
""")
conn.commit()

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
    "voice_date": "TEXT DEFAULT ''",
    "voice_count": "INTEGER DEFAULT 0",
    "lang": "TEXT DEFAULT ''",
    "wallet": "TEXT DEFAULT ''",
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
            INSERT INTO users (user_id, username, first_name, stars, games_played, total_won, created_at)
            VALUES (?, ?, ?, ?, 0, 0, ?)
            """,
            (user.id, user.username or "", user.first_name or "", START_BONUS, now_str),
        )
    else:
        cur.execute(
            "UPDATE users SET username = ?, first_name = ? WHERE user_id = ?",
            (user.username or "", user.first_name or "", user.id),
        )
    conn.commit()


def get_user_lang(user_id: int) -> str:
    cur.execute("SELECT COALESCE(lang, '') FROM users WHERE user_id = ?", (user_id,))
    row = cur.fetchone()
    return row[0] if row else ""


def set_user_lang(user_id: int, lang: str) -> None:
    cur.execute("UPDATE users SET lang = ? WHERE user_id = ?", (lang, user_id))
    conn.commit()


def get_user_wallet(user_id: int) -> str:
    cur.execute("SELECT COALESCE(wallet, '') FROM users WHERE user_id = ?", (user_id,))
    row = cur.fetchone()
    return row[0] if row else ""


def set_user_wallet(user_id: int, wallet: str) -> None:
    cur.execute("UPDATE users SET wallet = ? WHERE user_id = ?", (wallet, user_id))
    conn.commit()


def get_admin_chat_id():
    if ADMIN_ID_ENV.isdigit():
        return int(ADMIN_ID_ENV)
    cur.execute(
        "SELECT user_id FROM users WHERE LOWER(username) = LOWER(?) LIMIT 1",
        (ADMIN_USERNAME,),
    )
    row = cur.fetchone()
    return row[0] if row else None


def get_stars(user_id: int) -> int:
    cur.execute("SELECT stars FROM users WHERE user_id = ?", (user_id,))
    row = cur.fetchone()
    if row is None:
        cur.execute("INSERT INTO users (user_id, stars) VALUES (?, ?)", (user_id, START_BONUS))
        conn.commit()
        return START_BONUS
    return row[0]


def update_stars(user_id: int, delta: int) -> int:
    new_balance = max(0, get_stars(user_id) + delta)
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
    return (stars, row[0], row[1]) if row else (stars, 0, 0)


def get_daily_quota(user_id: int, date_col: str, count_col: str, limit: int) -> tuple:
    today = datetime.now().strftime("%Y-%m-%d")
    cur.execute(
        f"SELECT COALESCE({date_col}, ''), COALESCE({count_col}, 0) FROM users WHERE user_id = ?",
        (user_id,),
    )
    row = cur.fetchone()
    if row is None or row[0] != today:
        return 0, limit
    used = row[1]
    return used, max(0, limit - used)


def increment_daily_usage(user_id: int, date_col: str, count_col: str, limit: int) -> int:
    today = datetime.now().strftime("%Y-%m-%d")
    used, _ = get_daily_quota(user_id, date_col, count_col, limit)
    new_count = used + 1
    cur.execute(
        f"UPDATE users SET {date_col} = ?, {count_col} = ? WHERE user_id = ?",
        (today, new_count, user_id),
    )
    conn.commit()
    return new_count


def clear_user_modes(user_id: int) -> None:
    ai_mode_users.discard(user_id)
    img_mode_users.discard(user_id)
    voice_mode_users.discard(user_id)
    wallet_input_users.discard(user_id)
    withdraw_input_users.discard(user_id)


# --- ГЕНЕРАЦИЯ WORD (.DOCX) И EXCEL (.XLSX) ---
def build_docx(data: dict) -> io.BytesIO:
    doc = Document()
    title = str(data.get("title") or "").strip()
    if title:
        doc.add_heading(title, level=0)
    subtitle = str(data.get("subtitle") or "").strip()
    if subtitle:
        p = doc.add_paragraph(subtitle)
        p.italic = True
    for sec in data.get("sections") or []:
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
        for item in sec.get("bullets") or []:
            if str(item).strip():
                doc.add_paragraph(str(item).strip(), style="List Bullet")
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf


def build_xlsx(data: dict) -> io.BytesIO:
    wb = Workbook()
    ws = wb.active
    ws.title = (str(data.get("sheet") or "Лист 1").strip()[:31]) or "Лист 1"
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

    for row in data.get("rows") or []:
        if isinstance(row, list):
            ws.append([val if isinstance(val, (int, float)) else str(val) for val in row])

    for column_cells in ws.columns:
        max_len = max((len(str(c.value or "")) for c in column_cells), default=0)
        ws.column_dimensions[column_cells[0].column_letter].width = min(max_len + 4, 45)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


def extract_text_from_file(filename: str, raw_bytes: bytes) -> str:
    lower = filename.lower()
    if lower.endswith(".txt") or lower.endswith(".csv") or lower.endswith(".py") or lower.endswith(".md"):
        return raw_bytes.decode("utf-8", errors="ignore")[:12000]
    if lower.endswith(".docx"):
        doc = Document(io.BytesIO(raw_bytes))
        parts = [p.text for p in doc.paragraphs if p.text.strip()]
        for table in doc.tables:
            for row in table.rows:
                parts.append(" | ".join(cell.text.strip() for cell in row.cells))
        return "\n".join(parts)[:12000]
    if lower.endswith(".xlsx"):
        wb = load_workbook(io.BytesIO(raw_bytes), data_only=True)
        lines = []
        for sheet in wb.sheetnames[:3]:
            ws = wb[sheet]
            lines.append(f"=== {sheet} ===")
            for row in ws.iter_rows(values_only=True):
                if any(v is not None for v in row):
                    lines.append(" | ".join("" if v is None else str(v) for v in row))
        return "\n".join(lines)[:12000]
    return ""


# --- ГЕНЕРАЦИЯ КАРТИНОК И СМЕНА ГОЛОСА ---
async def translate_to_image_prompt(user_text: str) -> str:
    if not ai_client:
        return user_text
    try:
        resp = await ai_client.chat.completions.create(
            model=AI_MODEL,
            messages=[
                {
                    "role": "system",
                    "content": "Translate the user's image description into a concise, vivid English prompt for an AI image generator. Return ONLY the English prompt.",
                },
                {"role": "user", "content": user_text},
            ],
        )
        translated = (resp.choices[0].message.content or "").strip()
        return translated or user_text
    except Exception:
        return user_text


async def fetch_generated_image(prompt: str) -> bytes:
    seed = random.randint(1, 9999999)
    url = f"https://image.pollinations.ai/prompt/{quote(prompt)}?width=1024&height=1024&nologo=true&seed={seed}"
    timeout = aiohttp.ClientTimeout(total=90)
    async with aiohttp.ClientSession(timeout=timeout) as session:
        async with session.get(url) as resp:
            if resp.status != 200:
                raise RuntimeError(f"HTTP {resp.status}")
            data = await resp.read()
            if len(data) < 1000:
                raise RuntimeError("Empty image response")
            return data


VOICE_EFFECTS = {
    "bass": ("🐻 Глубокий бас", "asetrate=48000*0.75,aresample=48000,atempo=1.25"),
    "chipmunk": ("🐿 Бурундук", "asetrate=48000*1.45,aresample=48000,atempo=0.75"),
    "robot": ("🤖 Робот", "afftfilt=real='hypot(re,im)*sin(0)':imag='hypot(re,im)*cos(0)':win_size=512:overlap=0.75"),
    "radio": ("📻 Рация", "highpass=f=300,lowpass=f=2800,acrusher=.1:1:64:0:log"),
}


async def process_voice_effect(input_bytes: bytes, effect_key: str) -> bytes:
    _, af_filter = VOICE_EFFECTS[effect_key]
    with tempfile.NamedTemporaryFile(suffix=".ogg", delete=False) as fin, tempfile.NamedTemporaryFile(suffix=".ogg", delete=False) as fout:
        in_path = fin.name
        out_path = fout.name
        fin.write(input_bytes)

    try:
        proc = await asyncio.create_subprocess_exec(
            "ffmpeg", "-y", "-i", in_path, "-af", af_filter, "-c:a", "libopus", out_path,
            stdout=asyncio.subprocess.PIPE,
            stderr=asyncio.subprocess.PIPE,
        )
        _, stderr = await proc.communicate()
        if proc.returncode != 0:
            raise RuntimeError(stderr.decode("utf-8", errors="ignore")[-200:])
        with open(out_path, "rb") as f:
            return f.read()
    finally:
        for p in (in_path, out_path):
            if os.path.exists(p):
                os.remove(p)


# --- КЛАВИАТУРЫ ---
def lang_select_kb(first_time: bool = False) -> InlineKeyboardMarkup:
    prefix = "setlang_init_" if first_time else "setlang_"
    rows = [
        [
            InlineKeyboardButton(text="🇷🇺 Русский", callback_data=f"{prefix}ru"),
            InlineKeyboardButton(text="🇺🇸 English (US)", callback_data=f"{prefix}en_us"),
        ],
        [
            InlineKeyboardButton(text="🇬🇧 English (UK)", callback_data=f"{prefix}en_uk"),
            InlineKeyboardButton(text="🇨🇳 中文", callback_data=f"{prefix}zh"),
        ],
    ]
    if not first_time:
        rows.append([InlineKeyboardButton(text="⬅️ Назад / Back", callback_data="back_main")])
    return InlineKeyboardMarkup(inline_keyboard=rows)


def main_menu(user_id: int) -> InlineKeyboardMarkup:
    stars = get_stars(user_id)
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(text=t(user_id, "btn_ai"), callback_data="ai_start"),
                InlineKeyboardButton(text=t(user_id, "btn_img"), callback_data="img_start"),
            ],
            [
                InlineKeyboardButton(text=t(user_id, "btn_voice"), callback_data="voice_start"),
                InlineKeyboardButton(text=t(user_id, "btn_games"), callback_data="games_menu"),
            ],
            [
                InlineKeyboardButton(text=t(user_id, "btn_wallet"), callback_data="wallet_menu"),
                InlineKeyboardButton(text=t(user_id, "btn_profile", stars=stars), callback_data="profile"),
            ],
            [
                InlineKeyboardButton(text=t(user_id, "btn_topup"), callback_data="buy_stars"),
                InlineKeyboardButton(text=t(user_id, "btn_settings"), callback_data="settings_menu"),
            ],
            [
                InlineKeyboardButton(text=t(user_id, "btn_help"), callback_data="help_menu"),
            ],
        ]
    )


def games_menu(user_id: int) -> InlineKeyboardMarkup:
    bet = user_bets.get(user_id, 10)
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text=f"{'✅' if bet == b else ''}{b}⭐", callback_data=f"bet_{b}") for b in BET_OPTIONS[:4]],
            [InlineKeyboardButton(text=f"{'✅' if bet == b else ''}{b}⭐", callback_data=f"bet_{b}") for b in BET_OPTIONS[4:]],
            [
                InlineKeyboardButton(text="🪙 Монетка (x1.85)", callback_data="play_coin"),
                InlineKeyboardButton(text="🎲 Кубик 4-6 (x1.85)", callback_data="play_dice"),
            ],
            [
                InlineKeyboardButton(text="💣 Мины 3/5 (x1.50)", callback_data="play_mines"),
                InlineKeyboardButton(text="🎰 Слоты (до x5)", callback_data="play_slots"),
            ],
            [
                InlineKeyboardButton(text=t(user_id, "btn_topup"), callback_data="buy_stars"),
                InlineKeyboardButton(text=t(user_id, "btn_back"), callback_data="back_main"),
            ],
        ]
    )


def ai_menu_kb(user_id: int) -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(text="🧹 Очистить / Clear", callback_data="ai_clear"),
                InlineKeyboardButton(text=t(user_id, "btn_back"), callback_data="back_main"),
            ]
        ]
    )


def img_menu_kb(user_id: int) -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(text=t(user_id, "btn_topup"), callback_data="buy_stars"),
                InlineKeyboardButton(text=t(user_id, "btn_back"), callback_data="back_main"),
            ]
        ]
    )


def voice_choice_kb(user_id: int) -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(text=VOICE_EFFECTS["bass"][0], callback_data="vfx_bass"),
                InlineKeyboardButton(text=VOICE_EFFECTS["chipmunk"][0], callback_data="vfx_chipmunk"),
            ],
            [
                InlineKeyboardButton(text=VOICE_EFFECTS["robot"][0], callback_data="vfx_robot"),
                InlineKeyboardButton(text=VOICE_EFFECTS["radio"][0], callback_data="vfx_radio"),
            ],
            [InlineKeyboardButton(text=t(user_id, "btn_back"), callback_data="back_main")],
        ]
    )


def wallet_menu_kb(user_id: int) -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="✏️ Привязать / изменить кошелёк", callback_data="wallet_set")],
            [InlineKeyboardButton(text=f"💸 Вывести звёзды (от {MIN_WITHDRAW_STARS} ⭐)", callback_data="wallet_withdraw")],
            [InlineKeyboardButton(text=t(user_id, "btn_back"), callback_data="back_main")],
        ]
    )


def back_to_main_kb(user_id: int) -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        inline_keyboard=[[InlineKeyboardButton(text=t(user_id, "btn_back"), callback_data="back_main")]]
    )


# --- КОМАНДЫ ---
@dp.message(Command("start"))
async def cmd_start(message: types.Message):
    ensure_user(message.from_user)
    clear_user_modes(message.from_user.id)

    if not get_user_lang(message.from_user.id):
        return await message.answer(
            "🌍 Выбери язык / Choose your language / 请选择语言:",
            reply_markup=lang_select_kb(first_time=True),
        )

    stars = get_stars(message.from_user.id)
    await message.answer(
        t(message.from_user.id, "welcome", name=message.from_user.first_name, stars=stars),
        reply_markup=main_menu(message.from_user.id),
        parse_mode="Markdown",
    )


@dp.callback_query(F.data.startswith("setlang_"))
async def cb_set_lang(call: types.CallbackQuery):
    ensure_user(call.from_user)
    is_init = call.data.startswith("setlang_init_")
    lang_code = call.data.replace("setlang_init_", "").replace("setlang_", "")
    if lang_code not in LANG_NAMES:
        lang_code = "ru"
    set_user_lang(call.from_user.id, lang_code)
    stars = get_stars(call.from_user.id)

    if is_init:
        await call.message.edit_text(
            t(call.from_user.id, "welcome", name=call.from_user.first_name, stars=stars),
            reply_markup=main_menu(call.from_user.id),
            parse_mode="Markdown",
        )
    else:
        await call.message.edit_text(
            t(call.from_user.id, "lang_saved", lang=LANG_NAMES[lang_code]),
            reply_markup=main_menu(call.from_user.id),
            parse_mode="Markdown",
        )


@dp.callback_query(F.data == "settings_menu")
async def cb_settings(call: types.CallbackQuery):
    clear_user_modes(call.from_user.id)
    lang = get_user_lang(call.from_user.id) or "ru"
    await call.message.edit_text(
        t(call.from_user.id, "settings_title", lang=LANG_NAMES.get(lang, "🇷🇺 Русский")),
        reply_markup=lang_select_kb(first_time=False),
        parse_mode="Markdown",
    )


@dp.message(Command("ai"))
async def cmd_ai(message: types.Message):
    ensure_user(message.from_user)
    clear_user_modes(message.from_user.id)
    ai_mode_users.add(message.from_user.id)
    await message.answer(
        t(message.from_user.id, "ai_prompt"),
        reply_markup=ai_menu_kb(message.from_user.id),
        parse_mode="Markdown",
    )


@dp.message(Command("img"))
async def cmd_img(message: types.Message):
    ensure_user(message.from_user)
    clear_user_modes(message.from_user.id)
    img_mode_users.add(message.from_user.id)
    _, free_left = get_daily_quota(message.from_user.id, "img_date", "img_count", FREE_IMG_PER_DAY)
    stars = get_stars(message.from_user.id)
    await message.answer(
        t(message.from_user.id, "img_prompt", free=free_left, total=FREE_IMG_PER_DAY, price=IMG_PRICE_STARS, stars=stars),
        reply_markup=img_menu_kb(message.from_user.id),
        parse_mode="Markdown",
    )


@dp.message(Command("voice"))
async def cmd_voice(message: types.Message):
    ensure_user(message.from_user)
    clear_user_modes(message.from_user.id)
    voice_mode_users.add(message.from_user.id)
    _, free_left = get_daily_quota(message.from_user.id, "voice_date", "voice_count", FREE_VOICE_PER_DAY)
    stars = get_stars(message.from_user.id)
    await message.answer(
        t(message.from_user.id, "voice_prompt", free=free_left, total=FREE_VOICE_PER_DAY, price=VOICE_PRICE_STARS, stars=stars),
        reply_markup=back_to_main_kb(message.from_user.id),
        parse_mode="Markdown",
    )


@dp.message(Command("wallet"))
async def cmd_wallet(message: types.Message):
    ensure_user(message.from_user)
    clear_user_modes(message.from_user.id)
    stars = get_stars(message.from_user.id)
    wallet = get_user_wallet(message.from_user.id) or "не указан"
    await message.answer(
        f"💳 **Твой кошелёк**\n\n"
        f"💰 Баланс: **{stars} ⭐**\n"
        f"🏦 Реквизиты: `{wallet}`\n"
        f"📤 Минимум на вывод: **{MIN_WITHDRAW_STARS} ⭐**",
        reply_markup=wallet_menu_kb(message.from_user.id),
        parse_mode="Markdown",
    )


@dp.message(Command("games"))
async def cmd_games(message: types.Message):
    ensure_user(message.from_user)
    clear_user_modes(message.from_user.id)
    stars = get_stars(message.from_user.id)
    bet = user_bets.get(message.from_user.id, 10)
    await message.answer(
        f"🎮 **Мини-игры на звёзды**\nБаланс: **{stars} ⭐** | Ставка: **{bet} ⭐**",
        reply_markup=games_menu(message.from_user.id),
        parse_mode="Markdown",
    )


@dp.message(Command("balance"))
async def cmd_balance(message: types.Message):
    ensure_user(message.from_user)
    clear_user_modes(message.from_user.id)
    stars, played, total_won = get_user_stats(message.from_user.id)
    _, img_free = get_daily_quota(message.from_user.id, "img_date", "img_count", FREE_IMG_PER_DAY)
    _, voice_free = get_daily_quota(message.from_user.id, "voice_date", "voice_count", FREE_VOICE_PER_DAY)
    wallet = get_user_wallet(message.from_user.id) or "не указан"
    kb = InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="💳 Кошелёк и вывод", callback_data="wallet_menu")],
            [InlineKeyboardButton(text=t(message.from_user.id, "btn_topup"), callback_data="buy_stars")],
            [InlineKeyboardButton(text=t(message.from_user.id, "btn_back"), callback_data="back_main")],
        ]
    )
    await message.answer(
        f"👤 **Профиль**\n\n"
        f"🆔 ID: `{message.from_user.id}`\n"
        f"💰 Баланс: **{stars} ⭐**\n"
        f"💳 Кошелёк: `{wallet}`\n"
        f"🎨 Бесплатных фото сегодня: **{img_free}/{FREE_IMG_PER_DAY}**\n"
        f"🎙 Бесплатных смен голоса: **{voice_free}/{FREE_VOICE_PER_DAY}**\n"
        f"🎲 Сыграно игр: **{played}** | Выиграно: **{total_won} ⭐**",
        reply_markup=kb,
        parse_mode="Markdown",
    )


@dp.message(Command("help"))
async def cmd_help(message: types.Message):
    ensure_user(message.from_user)
    clear_user_modes(message.from_user.id)
    await message.answer(
        "ℹ️ **Возможности НейроКента:**\n\n"
        "• **🤖 Нейросеть** — чат, решение заданий по фото (по твоей подписи), работа с файлами `.docx`/`.xlsx`/`.txt` и создание Word/Excel.\n"
        f"• **🎨 Создать фото** — {FREE_IMG_PER_DAY} бесплатно в день, далее `{IMG_PRICE_STARS} ⭐`.\n"
        f"• **🎙 Смена голоса** — 4 эффекта, {FREE_VOICE_PER_DAY} бесплатно в день, далее `{VOICE_PRICE_STARS} ⭐`.\n"
        f"• **💳 Кошелёк и вывод** — привязка реквизитов и вывод от `{MIN_WITHDRAW_STARS} ⭐`.\n"
        "• **🎮 Мини-игры** — 4 игры со ставками `10–200 ⭐`.",
        reply_markup=back_to_main_kb(message.from_user.id),
        parse_mode="Markdown",
    )


# --- НАВИГАЦИЯ ---
@dp.callback_query(F.data == "back_main")
async def cb_back(call: types.CallbackQuery):
    clear_user_modes(call.from_user.id)
    stars = get_stars(call.from_user.id)
    await call.message.edit_text(
        t(call.from_user.id, "main_menu", stars=stars),
        reply_markup=main_menu(call.from_user.id),
        parse_mode="Markdown",
    )


@dp.callback_query(F.data == "profile")
async def cb_profile(call: types.CallbackQuery):
    stars, played, total_won = get_user_stats(call.from_user.id)
    _, img_free = get_daily_quota(call.from_user.id, "img_date", "img_count", FREE_IMG_PER_DAY)
    _, voice_free = get_daily_quota(call.from_user.id, "voice_date", "voice_count", FREE_VOICE_PER_DAY)
    wallet = get_user_wallet(call.from_user.id) or "не указан"
    kb = InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="💳 Кошелёк и вывод", callback_data="wallet_menu")],
            [InlineKeyboardButton(text=t(call.from_user.id, "btn_topup"), callback_data="buy_stars")],
            [InlineKeyboardButton(text=t(call.from_user.id, "btn_back"), callback_data="back_main")],
        ]
    )
    await call.message.edit_text(
        f"👤 **Профиль**\n\n"
        f"🆔 ID: `{call.from_user.id}`\n"
        f"💰 Баланс: **{stars} ⭐**\n"
        f"💳 Кошелёк: `{wallet}`\n"
        f"🎨 Бесплатных фото сегодня: **{img_free}/{FREE_IMG_PER_DAY}**\n"
        f"🎙 Бесплатных смен голоса: **{voice_free}/{FREE_VOICE_PER_DAY}**\n"
        f"🎲 Сыграно игр: **{played}** | Выиграно: **{total_won} ⭐**",
        reply_markup=kb,
        parse_mode="Markdown",
    )


@dp.callback_query(F.data == "help_menu")
async def cb_help(call: types.CallbackQuery):
    await call.message.edit_text(
        "ℹ️ **Возможности НейроКента:**\n\n"
        "• **🤖 Нейросеть** — чат, решение заданий по фото, работа с файлами и создание Word/Excel.\n"
        f"• **🎨 Создать фото** — {FREE_IMG_PER_DAY} бесплатно/день, далее `{IMG_PRICE_STARS} ⭐`.\n"
        f"• **🎙 Смена голоса** — 4 эффекта, {FREE_VOICE_PER_DAY} бесплатно/день, далее `{VOICE_PRICE_STARS} ⭐`.\n"
        f"• **💳 Кошелёк** — вывод от `{MIN_WITHDRAW_STARS} ⭐`.\n"
        "• **🎮 Мини-игры** — ставки `10–200 ⭐`.",
        reply_markup=back_to_main_kb(call.from_user.id),
        parse_mode="Markdown",
    )


# --- КОШЕЛЁК И ВЫВОД ОТ 200 ЗВЁЗД ---
@dp.callback_query(F.data == "wallet_menu")
async def cb_wallet_menu(call: types.CallbackQuery):
    clear_user_modes(call.from_user.id)
    stars = get_stars(call.from_user.id)
    wallet = get_user_wallet(call.from_user.id) or "не указан"
    await call.message.edit_text(
        f"💳 **Твой кошелёк**\n\n"
        f"💰 Баланс: **{stars} ⭐**\n"
        f"🏦 Реквизиты: `{wallet}`\n"
        f"📤 Минимум на вывод: **{MIN_WITHDRAW_STARS} ⭐**",
        reply_markup=wallet_menu_kb(call.from_user.id),
        parse_mode="Markdown",
    )


@dp.callback_query(F.data == "wallet_set")
async def cb_wallet_set(call: types.CallbackQuery):
    clear_user_modes(call.from_user.id)
    wallet_input_users.add(call.from_user.id)
    await call.message.edit_text(
        "✏️ Отправь в чат свои реквизиты для вывода (например, TON-кошелёк, номер карты или СБП + банк):",
        reply_markup=back_to_main_kb(call.from_user.id),
    )


@dp.callback_query(F.data == "wallet_withdraw")
async def cb_wallet_withdraw(call: types.CallbackQuery):
    clear_user_modes(call.from_user.id)
    stars = get_stars(call.from_user.id)
    wallet = get_user_wallet(call.from_user.id)
    if not wallet:
        return await call.answer("Сначала привяжи реквизиты кошелька!", show_alert=True)
    if stars < MIN_WITHDRAW_STARS:
        return await call.answer(
            f"Минимум для вывода — {MIN_WITHDRAW_STARS} ⭐ (у тебя {stars} ⭐).",
            show_alert=True,
        )
    withdraw_input_users.add(call.from_user.id)
    await call.message.edit_text(
        f"💸 **Заявка на вывод**\n\n"
        f"Доступно: **{stars} ⭐**\n"
        f"Кошелёк: `{wallet}`\n\n"
        f"Введи сумму звёзд для вывода (целое число от **{MIN_WITHDRAW_STARS}** до **{stars}**):",
        reply_markup=back_to_main_kb(call.from_user.id),
        parse_mode="Markdown",
    )


@dp.callback_query(F.data.startswith("wd_approve_") | F.data.startswith("wd_reject_"))
async def cb_admin_withdraw_action(call: types.CallbackQuery):
    parts = call.data.split("_")
    action = parts[1]
    wd_id = int(parts[2])

    cur.execute("SELECT user_id, amount, wallet, status FROM withdrawals WHERE id = ?", (wd_id,))
    row = cur.fetchone()
    if not row:
        return await call.answer("Заявка не найдена.", show_alert=True)
    target_user_id, amount, wallet, status = row
    if status != "pending":
        return await call.answer(f"Заявка #{wd_id} уже обработана ({status}).", show_alert=True)

    if action == "approve":
        cur.execute("UPDATE withdrawals SET status = 'approved' WHERE id = ?", (wd_id,))
        conn.commit()
        await call.message.edit_text(call.message.text + "\n\n✅ **Статус: ВЫПЛАЧЕНО**", parse_mode="Markdown")
        try:
            await bot.send_message(
                target_user_id,
                f"✅ Твоя заявка на вывод **#{wd_id}** (**{amount} ⭐** на `{wallet}`) выполнена!",
                parse_mode="Markdown",
            )
        except Exception:
            pass
    else:
        cur.execute("UPDATE withdrawals SET status = 'rejected' WHERE id = ?", (wd_id,))
        conn.commit()
        update_stars(target_user_id, amount)
        await call.message.edit_text(call.message.text + "\n\n❌ **Статус: ОТКЛОНЕНО (звёзды возвращены)**", parse_mode="Markdown")
        try:
            await bot.send_message(
                target_user_id,
                f"❌ Заявка на вывод **#{wd_id}** (**{amount} ⭐**) отклонена. Звёзды возвращены на твой баланс.",
                parse_mode="Markdown",
            )
        except Exception:
            pass


# --- ИГРЫ ---
@dp.callback_query(F.data == "games_menu")
async def cb_games(call: types.CallbackQuery):
    clear_user_modes(call.from_user.id)
    stars = get_stars(call.from_user.id)
    bet = user_bets.get(call.from_user.id, 10)
    await call.message.edit_text(
        f"🎮 **Мини-игры на звёзды**\nБаланс: **{stars} ⭐** | Ставка: **{bet} ⭐**",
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


@dp.callback_query(F.data == "play_coin")
async def play_coin(call: types.CallbackQuery):
    ok, bet, _ = check_balance(call.from_user.id)
    if not ok:
        return await call.answer("Недостаточно звёзд!", show_alert=True)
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
    await call.message.edit_text(text, reply_markup=games_menu(call.from_user.id), parse_mode="Markdown")


@dp.callback_query(F.data == "play_dice")
async def play_dice(call: types.CallbackQuery):
    ok, bet, _ = check_balance(call.from_user.id)
    if not ok:
        return await call.answer("Недостаточно звёзд!", show_alert=True)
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
    await call.message.answer(text, reply_markup=games_menu(call.from_user.id), parse_mode="Markdown")


@dp.callback_query(F.data == "play_mines")
async def play_mines(call: types.CallbackQuery):
    ok, bet, _ = check_balance(call.from_user.id)
    if not ok:
        return await call.answer("Недостаточно звёзд!", show_alert=True)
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
    await call.message.edit_text(text, reply_markup=games_menu(call.from_user.id), parse_mode="Markdown")


@dp.callback_query(F.data == "play_slots")
async def play_slots(call: types.CallbackQuery):
    ok, bet, _ = check_balance(call.from_user.id)
    if not ok:
        return await call.answer("Недостаточно звёзд!", show_alert=True)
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
    await call.message.edit_text(text, reply_markup=games_menu(call.from_user.id), parse_mode="Markdown")


# --- ПОПОЛНЕНИЕ TELEGRAM STARS ---
@dp.callback_query(F.data == "buy_stars")
async def cb_buy_stars(call: types.CallbackQuery):
    kb = InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text=f"{amt} ⭐", callback_data=f"direct_{amt}") for amt in TOPUP_OPTIONS[:4]],
            [InlineKeyboardButton(text=f"{amt} ⭐", callback_data=f"direct_{amt}") for amt in TOPUP_OPTIONS[4:]],
            [InlineKeyboardButton(text=t(call.from_user.id, "btn_back"), callback_data="back_main")],
        ]
    )
    await call.message.edit_text("⭐ Выбери пакет звёзд для пополнения:", reply_markup=kb)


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
        f"✅ Оплата прошла успешно! Начислено **+{amount} ⭐**.\nБаланс: **{bal} ⭐**",
        reply_markup=main_menu(message.from_user.id),
        parse_mode="Markdown",
    )


# --- РЕЖИМЫ ИИ, КАРТИНОК И ГОЛОСА ---
@dp.callback_query(F.data == "ai_start")
async def cb_ai_start(call: types.CallbackQuery):
    clear_user_modes(call.from_user.id)
    ai_mode_users.add(call.from_user.id)
    await call.message.edit_text(
        t(call.from_user.id, "ai_prompt"),
        reply_markup=ai_menu_kb(call.from_user.id),
        parse_mode="Markdown",
    )


@dp.callback_query(F.data == "img_start")
async def cb_img_start(call: types.CallbackQuery):
    clear_user_modes(call.from_user.id)
    img_mode_users.add(call.from_user.id)
    _, free_left = get_daily_quota(call.from_user.id, "img_date", "img_count", FREE_IMG_PER_DAY)
    stars = get_stars(call.from_user.id)
    await call.message.edit_text(
        t(call.from_user.id, "img_prompt", free=free_left, total=FREE_IMG_PER_DAY, price=IMG_PRICE_STARS, stars=stars),
        reply_markup=img_menu_kb(call.from_user.id),
        parse_mode="Markdown",
    )


@dp.callback_query(F.data == "voice_start")
async def cb_voice_start(call: types.CallbackQuery):
    clear_user_modes(call.from_user.id)
    voice_mode_users.add(call.from_user.id)
    _, free_left = get_daily_quota(call.from_user.id, "voice_date", "voice_count", FREE_VOICE_PER_DAY)
    stars = get_stars(call.from_user.id)
    await call.message.edit_text(
        t(call.from_user.id, "voice_prompt", free=free_left, total=FREE_VOICE_PER_DAY, price=VOICE_PRICE_STARS, stars=stars),
        reply_markup=back_to_main_kb(call.from_user.id),
        parse_mode="Markdown",
    )


@dp.callback_query(F.data == "ai_clear")
async def cb_ai_clear(call: types.CallbackQuery):
    chat_histories.pop(call.from_user.id, None)
    await call.answer("История диалога очищена!", show_alert=False)


# --- ОБРАБОТКА ГОЛОСОВЫХ И АУДИО (СМЕНА ГОЛОСА) ---
@dp.message(F.voice | F.audio)
async def handle_voice_upload(message: types.Message):
    ensure_user(message.from_user)
    file_obj = message.voice or message.audio
    pending_voice_files[message.from_user.id] = file_obj.file_id
    _, free_left = get_daily_quota(message.from_user.id, "voice_date", "voice_count", FREE_VOICE_PER_DAY)
    price_info = f"бесплатно (осталось {free_left}/{FREE_VOICE_PER_DAY})" if free_left > 0 else f"{VOICE_PRICE_STARS} ⭐"
    await message.answer(
        f"🎙 Аудио получено! Выбери голос, на который поменять ({price_info}):",
        reply_markup=voice_choice_kb(message.from_user.id),
    )


@dp.callback_query(F.data.startswith("vfx_"))
async def cb_apply_voice_effect(call: types.CallbackQuery):
    user_id = call.from_user.id
    effect_key = call.data.replace("vfx_", "")
    file_id = pending_voice_files.get(user_id)
    if not file_id:
        return await call.answer("Сначала отправь голосовое сообщение или аудио!", show_alert=True)

    _, free_left = get_daily_quota(user_id, "voice_date", "voice_count", FREE_VOICE_PER_DAY)
    is_paid = free_left == 0
    if is_paid and get_stars(user_id) < VOICE_PRICE_STARS:
        return await call.answer(f"Нужно {VOICE_PRICE_STARS} ⭐ для смены голоса!", show_alert=True)

    await call.answer("Обрабатываю голос...")
    wait_msg = await call.message.answer("🎙 Меняю голос, подожди пару секунд...")

    try:
        buf = io.BytesIO()
        await bot.download(file_id, destination=buf)
        result_bytes = await process_voice_effect(buf.getvalue(), effect_key)

        increment_daily_usage(user_id, "voice_date", "voice_count", FREE_VOICE_PER_DAY)
        if is_paid:
            bal = update_stars(user_id, -VOICE_PRICE_STARS)
            status_line = f"Списано: **{VOICE_PRICE_STARS} ⭐** | Баланс: **{bal} ⭐**"
        else:
            _, left_now = get_daily_quota(user_id, "voice_date", "voice_count", FREE_VOICE_PER_DAY)
            status_line = f"Бесплатно! Осталось сегодня: **{left_now}/{FREE_VOICE_PER_DAY}**"

        effect_name = VOICE_EFFECTS[effect_key][0]
        await wait_msg.delete()
        await call.message.answer_voice(
            BufferedInputFile(result_bytes, filename="changed_voice.ogg"),
            caption=f"✨ Готово! Эффект: **{effect_name}**\n{status_line}",
            reply_markup=voice_choice_kb(user_id),
            parse_mode="Markdown",
        )
    except FileNotFoundError:
        await wait_msg.edit_text("⚠️ На сервере не установлен `ffmpeg`, смена голоса временно недоступна.")
    except Exception as e:
        await wait_msg.edit_text(f"Ошибка при смене голоса (звёзды не списаны): {e}")


# --- УМНОЕ РЕШЕНИЕ ПО ФОТО ---
@dp.message(F.photo)
async def handle_photo_task(message: types.Message):
    ensure_user(message.from_user)
    user_id = message.from_user.id
    clear_user_modes(user_id)
    ai_mode_users.add(user_id)

    if not ai_client:
        return await message.answer("⚠️ ИИ не подключён (добавь `AI_API_KEY`).", parse_mode="Markdown")

    wait_msg = await message.answer("🔍 Решаю задание с фото...")
    try:
        photo = message.photo[-1]
        buf = io.BytesIO()
        await bot.download(photo, destination=buf)
        b64_img = base64.b64encode(buf.getvalue()).decode("utf-8")

        lang = get_user_lang(user_id) or "ru"
        lang_rule = LANG_AI_INSTRUCTIONS.get(lang, LANG_AI_INSTRUCTIONS["ru"])
        caption = (message.caption or "").strip()

        if caption:
            prompt = (
                f"{lang_rule}\n"
                f"НЕ описывай саму картинку и не пересказывай, что на ней изображено. "
                f"Сразу реши задание с фото, строго выполняя требование пользователя: «{caption}»."
            )
        else:
            prompt = (
                f"{lang_rule}\n"
                "НЕ описывай саму картинку. Сразу реши задание/задачу/тест с этого фото "
                "чётко, понятно и дай готовый финальный ответ."
            )

        resp = await ai_client.chat.completions.create(
            model=AI_VISION_MODEL,
            messages=[
                {
                    "role": "user",
                    "content": [
                        {"type": "text", "text": prompt},
                        {"type": "image_url", "image_url": {"url": f"data:image/jpeg;base64,{b64_img}"}},
                    ],
                }
            ],
        )
        reply = (resp.choices[0].message.content or "").strip() or "Не удалось прочитать задание на фото."

        history = chat_histories.setdefault(user_id, [])
        history.append({"role": "user", "content": f"[Фото задания] {caption}"})
        history.append({"role": "assistant", "content": reply})
        if len(history) > 8:
            chat_histories[user_id] = history[-8:]

        if len(reply) <= 4000:
            await wait_msg.edit_text(reply, reply_markup=ai_menu_kb(user_id))
        else:
            await wait_msg.edit_text(reply[:4000])
            await message.answer(reply[4000:8000], reply_markup=ai_menu_kb(user_id))
    except Exception as e:
        await wait_msg.edit_text(f"Ошибка при решении по фото: {e}", reply_markup=ai_menu_kb(user_id))


# --- РАБОТА С ФАЙЛАМИ В РЕЖИМЕ ИИ ---
@dp.message(F.document)
async def handle_document_task(message: types.Message):
    ensure_user(message.from_user)
    user_id = message.from_user.id
    clear_user_modes(user_id)
    ai_mode_users.add(user_id)

    if not ai_client:
        return await message.answer("⚠️ ИИ не подключён (добавь `AI_API_KEY`).", parse_mode="Markdown")

    doc = message.document
    fname = doc.file_name or "file.txt"
    wait_msg = await message.answer(f"📂 Читаю файл `{fname}`...", parse_mode="Markdown")

    try:
        buf = io.BytesIO()
        await bot.download(doc, destination=buf)
        content = extract_text_from_file(fname, buf.getvalue())
        if not content.strip():
            return await wait_msg.edit_text(
                "⚠️ Поддерживаются файлы `.docx`, `.xlsx`, `.txt`, `.csv`, `.md` (файл оказался пустым или неподдерживаемого формата).",
                reply_markup=ai_menu_kb(user_id),
                parse_mode="Markdown",
            )

        task_text = (message.caption or "Проанализируй этот файл, выдели главное и помоги с ним.").strip()
        resp = await ai_client.chat.completions.create(
            model=AI_MODEL,
            messages=[
                {"role": "system", "content": build_ai_system_prompt(user_id)},
                {"role": "user", "content": f"Задача пользователя: {task_text}\n\nСодержимое файла ({fname}):\n{content}"},
            ],
        )
        reply = (resp.choices[0].message.content or "").strip()
        if len(reply) <= 4000:
            await wait_msg.edit_text(reply, reply_markup=ai_menu_kb(user_id))
        else:
            await wait_msg.edit_text(reply[:4000])
            await message.answer(reply[4000:8000], reply_markup=ai_menu_kb(user_id))
    except Exception as e:
        await wait_msg.edit_text(f"Ошибка при обработке файла: {e}", reply_markup=ai_menu_kb(user_id))


def extract_json_payload(text: str):
    match = re.search(r"```json\s*(\{.*?\})\s*```", text, re.S)
    raw = match.group(1) if match else text.strip()
    if raw.startswith("{") and raw.endswith("}"):
        try:
            return json.loads(raw)
        except json.JSONDecodeError:
            return None
    return None


# --- ТЕКСТОВЫЕ СООБЩЕНИЯ (КОШЕЛЁК, ВЫВОД, КАРТИНКИ, ИИ) ---
@dp.message(F.text)
async def handle_text_modes(message: types.Message):
    ensure_user(message.from_user)
    user_id = message.from_user.id
    if message.text.startswith("/"):
        return

    # 1. Сохранение реквизитов кошелька
    if user_id in wallet_input_users:
        wallet_str = message.text.strip()[:120]
        set_user_wallet(user_id, wallet_str)
        wallet_input_users.discard(user_id)
        return await message.answer(
            f"✅ Кошелёк сохранён: `{wallet_str}`",
            reply_markup=wallet_menu_kb(user_id),
            parse_mode="Markdown",
        )

    # 2. Создание заявки на вывод от 200 звёзд
    if user_id in withdraw_input_users:
        raw_amt = message.text.strip()
        if not raw_amt.isdigit():
            return await message.answer("Введи сумму целым числом, например: `200`", parse_mode="Markdown")
        amount = int(raw_amt)
        stars = get_stars(user_id)
        if amount < MIN_WITHDRAW_STARS:
            return await message.answer(f"Минимальная сумма вывода — **{MIN_WITHDRAW_STARS} ⭐**.", parse_mode="Markdown")
        if amount > stars:
            return await message.answer(f"Недостаточно звёзд. Твой баланс: **{stars} ⭐**.", parse_mode="Markdown")

        wallet = get_user_wallet(user_id)
        update_stars(user_id, -amount)
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        uname = f"@{message.from_user.username}" if message.from_user.username else f"id:{user_id}"
        cur.execute(
            "INSERT INTO withdrawals (user_id, username, amount, wallet, status, created_at) VALUES (?, ?, ?, ?, 'pending', ?)",
            (user_id, uname, amount, wallet, now_str),
        )
        wd_id = cur.lastrowid
        conn.commit()
        withdraw_input_users.discard(user_id)

        admin_id = get_admin_chat_id()
        if admin_id:
            admin_kb = InlineKeyboardMarkup(
                inline_keyboard=[
                    [
                        InlineKeyboardButton(text="✅ Выплачено", callback_data=f"wd_approve_{wd_id}"),
                        InlineKeyboardButton(text="❌ Отклонить (вернуть ⭐)", callback_data=f"wd_reject_{wd_id}"),
                    ]
                ]
            )
            try:
                await bot.send_message(
                    admin_id,
                    f"🔔 **Новая заявка на вывод #{wd_id}**\n\n"
                    f"👤 Пользователь: {uname} (`{user_id}`)\n"
                    f"💰 Сумма: **{amount} ⭐**\n"
                    f"💳 Кошелёк: `{wallet}`\n"
                    f"🕒 Время: {now_str}",
                    reply_markup=admin_kb,
                    parse_mode="Markdown",
                )
            except Exception as e:
                logging.error(f"Не удалось отправить уведомление админу: {e}")

        return await message.answer(
            f"✅ Заявка на вывод **#{wd_id}** создана!\n"
            f"Сумма: **{amount} ⭐** | Кошелёк: `{wallet}`\n"
            f"Ожидай подтверждения администратора.",
            reply_markup=main_menu(user_id),
            parse_mode="Markdown",
        )

    # 3. Генерация фотографий
    if user_id in img_mode_users:
        _, free_left = get_daily_quota(user_id, "img_date", "img_count", FREE_IMG_PER_DAY)
        is_paid = free_left == 0
        if is_paid and get_stars(user_id) < IMG_PRICE_STARS:
            bal = get_stars(user_id)
            return await message.answer(
                f"⛔ Бесплатные генерации ({FREE_IMG_PER_DAY}/{FREE_IMG_PER_DAY}) закончились.\n"
                f"Цена: **{IMG_PRICE_STARS} ⭐**, баланс: **{bal} ⭐**.",
                reply_markup=img_menu_kb(user_id),
                parse_mode="Markdown",
            )

        wait_msg = await message.answer("🎨 Рисую картинку, подожди 5–15 секунд...")
        try:
            en_prompt = await translate_to_image_prompt(message.text)
            img_bytes = await fetch_generated_image(en_prompt)
            increment_daily_usage(user_id, "img_date", "img_count", FREE_IMG_PER_DAY)
            if is_paid:
                bal = update_stars(user_id, -IMG_PRICE_STARS)
                status_line = f"Списано: **{IMG_PRICE_STARS} ⭐** | Баланс: **{bal} ⭐**"
            else:
                _, new_free = get_daily_quota(user_id, "img_date", "img_count", FREE_IMG_PER_DAY)
                status_line = f"Бесплатно! Осталось сегодня: **{new_free}/{FREE_IMG_PER_DAY}**"
            await wait_msg.delete()
            return await message.answer_photo(
                BufferedInputFile(img_bytes, filename="neurokent_image.jpg"),
                caption=f"✨ Готово!\n{status_line}",
                reply_markup=img_menu_kb(user_id),
                parse_mode="Markdown",
            )
        except Exception as e:
            return await wait_msg.edit_text(f"Ошибка генерации (звёзды не списаны): {e}", reply_markup=img_menu_kb(user_id))

    # 4. Чат с ИИ + Word / Excel
    if user_id not in ai_mode_users:
        return
    if not ai_client:
        return await message.answer("⚠️ ИИ не подключён (добавь `AI_API_KEY`).", parse_mode="Markdown")

    wait_msg = await message.answer("💭 Думаю...")
    history = chat_histories.setdefault(user_id, [])
    history.append({"role": "user", "content": message.text})
    if len(history) > 8:
        history = history[-8:]
        chat_histories[user_id] = history

    try:
        resp = await ai_client.chat.completions.create(
            model=AI_MODEL,
            messages=[{"role": "system", "content": build_ai_system_prompt(user_id)}] + history,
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
                    caption=f"📄 Готово: `{fname}`",
                    reply_markup=ai_menu_kb(user_id),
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
                    caption=f"📊 Готово: `{fname}`",
                    reply_markup=ai_menu_kb(user_id),
                    parse_mode="Markdown",
                )

        history.append({"role": "assistant", "content": reply})
        if len(reply) <= 4000:
            await wait_msg.edit_text(reply, reply_markup=ai_menu_kb(user_id))
        else:
            await wait_msg.edit_text(reply[:4000])
            await message.answer(reply[4000:8000], reply_markup=ai_menu_kb(user_id))
    except Exception as e:
        await wait_msg.edit_text(f"Ошибка ИИ: {e}", reply_markup=ai_menu_kb(user_id))


# --- ТОЧКА ВХОДА ---
async def main():
    await bot.set_my_commands(
        [
            BotCommand(command="start", description="🏠 Главное меню"),
            BotCommand(command="ai", description="🤖 ИИ, фото-задания и файлы"),
            BotCommand(command="img", description="🎨 Создать фото (2 бесплатно/день)"),
            BotCommand(command="voice", description="🎙 Смена голоса (2 бесплатно/день)"),
            BotCommand(command="wallet", description="💳 Кошелёк и вывод от 200 ⭐"),
            BotCommand(command="games", description="🎮 Мини-игры на звёзды"),
            BotCommand(command="balance", description="👤 Профиль и пополнение"),
            BotCommand(command="help", description="ℹ️ Помощь"),
        ]
    )
    await dp.start_polling(bot)


if __name__ == "__main__":
    asyncio.run(main())
