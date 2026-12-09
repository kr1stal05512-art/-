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
    FSInputFile,
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    LabeledPrice,
    PreCheckoutQuery,
)
from docx import Document
from openai import AsyncOpenAI
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

# --- НАСТРОЙКИ ---
logging.basicConfig(level=logging.INFO)

BOT_TOKEN = (os.getenv("BOT_TOKEN") or "").strip()
AI_API_KEY = (os.getenv("AI_API_KEY") or "").strip()
AI_BASE_URL = (os.getenv("AI_BASE_URL") or "https://openrouter.ai/api/v1").strip()
AI_MODEL = (os.getenv("AI_MODEL") or "openrouter/free").strip()
AI_VISION_MODEL = (os.getenv("AI_VISION_MODEL") or "openrouter/free").strip()
DATA_DIR = (os.getenv("DATA_DIR") or ".").strip()
ADMIN_USERNAME = (os.getenv("ADMIN_USERNAME") or "Paul_Russia07").strip().lstrip("@").lower()
ADMIN_CHAT_ID_ENV = (os.getenv("ADMIN_CHAT_ID") or "").strip()

if DATA_DIR and DATA_DIR != ".":
    os.makedirs(DATA_DIR, exist_ok=True)
DB_PATH = os.path.join(DATA_DIR, "bot.db")

bot = Bot(token=BOT_TOKEN)
dp = Dispatcher()
ai_client = AsyncOpenAI(api_key=AI_API_KEY, base_url=AI_BASE_URL) if AI_API_KEY else None

# Состояния пользователей
ai_mode_users = set()
img_mode_users = set()
voice_mode_users = set()
withdraw_state = {}      # user_id: {"wallet": "game"|"ai"}
pending_voices = {}      # user_id: path to temp audio file
user_bets = {}           # user_id: текущая ставка
chat_histories = {}      # user_id: история диалога с ИИ
BOT_USERNAME = ""

START_BONUS = 25
REF_BONUS = 5
MIN_WITHDRAW = 15
FREE_IMG_PER_DAY = 2
IMG_PRICE_STARS = 10
FREE_VOICE_PER_DAY = 2
VOICE_PRICE_STARS = 5
BET_OPTIONS = [10, 15, 20, 25, 36, 50, 100, 200]
TOPUP_OPTIONS = [15, 25, 36, 50, 100, 150, 200]

LANG_NAMES = {
    "ru": "Russian",
    "en_us": "American English",
    "en_uk": "British English",
    "zh": "Simplified Chinese",
}

TEXTS = {
    "ru": {
        "welcome": "👋 Привет, {name}!\n\nДобро пожаловать в **НейроКент**.\n🎮 Игровой кошелёк: **{game} ⭐**\n🤖 Кошелёк ИИ: **{ai} ⭐**\n\nВыбирай раздел ниже:",
        "main_menu": "🏠 **Главное меню**\n🎮 Игровой: **{game} ⭐** | 🤖 ИИ: **{ai} ⭐**\n\nВыбирай раздел:",
        "btn_ai": "🤖 Нейросеть",
        "btn_img": "🎨 Создать фото",
        "btn_voice": "🎙 Изменить голос",
        "btn_games": "🎮 Мини-игры",
        "btn_profile": "👤 Профиль",
        "btn_topup": "⭐ Пополнить",
        "btn_settings": "⚙️ Настройки",
        "btn_back": "⬅️ В меню",
        "ai_intro": "🤖 **Режим нейросети включён.**\n\n• Пиши любые вопросы текстом\n• **Скинь фото задания** (в подписи укажи формат, например: *«кратко и со смыслом»* или *«развёрнуто»*)\n• **Скинь файл** (`.docx`, `.xlsx`, `.txt`) с подписью, что с ним сделать\n• Проси создать Word или Excel",
        "img_intro": "🎨 **Генерация фотографий**\n\nНапиши, что нарисовать.\n• Бесплатно сегодня: **{free}/{total}**\n• Сверх лимита: **{price} ⭐** (с Кошелька ИИ)\n• Кошелёк ИИ: **{ai} ⭐**",
        "voice_intro": "🎙 **Изменение голоса**\n\nОтправь голосовое сообщение или аудиофайл, и я предложу 4 голоса на выбор.\n• Бесплатно сегодня: **{free}/{total}**\n• Сверх лимита: **{price} ⭐** (с Кошелька ИИ)\n• Кошелёк ИИ: **{ai} ⭐**",
        "games_intro": "🎮 **Мини-игры (Игровой кошелёк)**\nБаланс: **{game} ⭐** | Ставка: **{bet} ⭐**\n\nВыбери ставку и игру:",
        "choose_wallet": "⭐ **Какой кошелёк пополнить?**\n\n• **🎮 Игровой** — только для мини-игр\n• **🤖 Кошелёк ИИ** — для генерации фото, смены голоса и других функций",
        "settings": "⚙️ **Настройки**\nВыбери язык интерфейса и ответов ИИ:",
        "lang_saved": "✅ Язык сохранён!",
    },
    "en_us": {
        "welcome": "👋 Hey, {name}!\n\nWelcome to **NeuroKent**.\n🎮 Game Wallet: **{game} ⭐**\n🤖 AI Wallet: **{ai} ⭐**\n\nPick a section below:",
        "main_menu": "🏠 **Main Menu**\n🎮 Game: **{game} ⭐** | 🤖 AI: **{ai} ⭐**\n\nChoose an option:",
        "btn_ai": "🤖 AI Chat",
        "btn_img": "🎨 Generate Image",
        "btn_voice": "🎙 Voice Changer",
        "btn_games": "🎮 Mini-Games",
        "btn_profile": "👤 Profile",
        "btn_topup": "⭐ Top Up",
        "btn_settings": "⚙️ Settings",
        "btn_back": "⬅️ Main Menu",
        "ai_intro": "🤖 **AI Mode is ON.**\n\n• Ask any question\n• **Send a photo of a task** (add a caption like *\"briefly\"* or *\"step by step\"*)\n• **Send a file** (`.docx`, `.xlsx`, `.txt`) with instructions\n• Ask to generate Word or Excel files",
        "img_intro": "🎨 **Image Generation**\n\nDescribe what to draw.\n• Free today: **{free}/{total}**\n• Extra: **{price} ⭐** (AI Wallet)\n• AI Wallet: **{ai} ⭐**",
        "voice_intro": "🎙 **Voice Changer**\n\nSend a voice note or audio file, then pick 1 of 4 voices.\n• Free today: **{free}/{total}**\n• Extra: **{price} ⭐** (AI Wallet)\n• AI Wallet: **{ai} ⭐**",
        "games_intro": "🎮 **Mini-Games (Game Wallet)**\nBalance: **{game} ⭐** | Bet: **{bet} ⭐**\n\nPick a bet and play:",
        "choose_wallet": "⭐ **Which wallet do you want to top up?**\n\n• **🎮 Game Wallet** — for mini-games only\n• **🤖 AI Wallet** — for image generation, voice changer & more",
        "settings": "⚙️ **Settings**\nChoose your language:",
        "lang_saved": "✅ Language updated!",
    },
    "en_uk": {
        "welcome": "👋 Hello, {name}!\n\nWelcome to **NeuroKent**.\n🎮 Game Wallet: **{game} ⭐**\n🤖 AI Wallet: **{ai} ⭐**\n\nPlease choose a section below:",
        "main_menu": "🏠 **Main Menu**\n🎮 Game: **{game} ⭐** | 🤖 AI: **{ai} ⭐**\n\nChoose an option:",
        "btn_ai": "🤖 AI Assistant",
        "btn_img": "🎨 Create Image",
        "btn_voice": "🎙 Voice Changer",
        "btn_games": "🎮 Mini-Games",
        "btn_profile": "👤 Profile",
        "btn_topup": "⭐ Top Up",
        "btn_settings": "⚙️ Settings",
        "btn_back": "⬅️ Main Menu",
        "ai_intro": "🤖 **AI Mode enabled.**\n\n• Ask any question\n• **Send a photo of a task** (include instructions like *\"concisely\"* or *\"in detail\"*)\n• **Send a file** (`.docx`, `.xlsx`, `.txt`) with instructions\n• Request Word or Excel documents",
        "img_intro": "🎨 **Image Generation**\n\nDescribe what you'd like to generate.\n• Free today: **{free}/{total}**\n• Extra: **{price} ⭐** (AI Wallet)\n• AI Wallet: **{ai} ⭐**",
        "voice_intro": "🎙 **Voice Changer**\n\nSend a voice message or audio file, then choose 1 of 4 voices.\n• Free today: **{free}/{total}**\n• Extra: **{price} ⭐** (AI Wallet)\n• AI Wallet: **{ai} ⭐**",
        "games_intro": "🎮 **Mini-Games (Game Wallet)**\nBalance: **{game} ⭐** | Stake: **{bet} ⭐**\n\nSelect your stake and play:",
        "choose_wallet": "⭐ **Which wallet would you like to top up?**\n\n• **🎮 Game Wallet** — strictly for mini-games\n• **🤖 AI Wallet** — for images, voice effects and AI tools",
        "settings": "⚙️ **Settings**\nSelect your preferred language:",
        "lang_saved": "✅ Language saved!",
    },
    "zh": {
        "welcome": "👋 你好，{name}！\n\n欢迎使用 **NeuroKent**。\n🎮 游戏钱包：**{game} ⭐**\n🤖 AI 钱包：**{ai} ⭐**\n\n请选择下方功能：",
        "main_menu": "🏠 **主菜单**\n🎮 游戏：**{game} ⭐** | 🤖 AI：**{ai} ⭐**\n\n请选择功能：",
        "btn_ai": "🤖 AI 助手",
        "btn_img": "🎨 生成图片",
        "btn_voice": "🎙 变声器",
        "btn_games": "🎮 小游戏",
        "btn_profile": "👤 个人中心",
        "btn_topup": "⭐ 充值",
        "btn_settings": "⚙️ 设置",
        "btn_back": "⬅️ 返回主菜单",
        "ai_intro": "🤖 **AI 模式已开启。**\n\n• 发送任何文字问题\n• **发送题目照片**（可在说明中指定：*简短回答* 或 *详细步骤*）\n• **发送文件**（`.docx`、`.xlsx`、`.txt`）并说明要求\n• 请求生成 Word 或 Excel 文件",
        "img_intro": "🎨 **AI 生成图片**\n\n请输入画面描述。\n• 今日免费剩余：**{free}/{total}**\n• 超出后：**{price} ⭐**（从 AI 钱包扣除）\n• AI 钱包余额：**{ai} ⭐**",
        "voice_intro": "🎙 **变声器**\n\n发送语音或音频文件，然后选择 4 种声音效果之一。\n• 今日免费剩余：**{free}/{total}**\n• 超出后：**{price} ⭐**（从 AI 钱包扣除）\n• AI 钱包余额：**{ai} ⭐**",
        "games_intro": "🎮 **小游戏（游戏钱包）**\n余额：**{game} ⭐** | 下注：**{bet} ⭐**\n\n选择下注金额并开始：",
        "choose_wallet": "⭐ **请选择要充值的钱包：**\n\n• **🎮 游戏钱包** — 仅用于小游戏\n• **🤖 AI 钱包** — 用于生图、变声等功能",
        "settings": "⚙️ **设置**\n选择界面和 AI 回复语言：",
        "lang_saved": "✅ 语言已保存！",
    },
}

AI_SYSTEM_PROMPT = """Ты — полезный ИИ-ассистент «НейроКент». Отвечай чётко, грамотно и по делу.

Если пользователь просит создать файл Word (.docx, доклад, реферат, заявление, конспект, документ), верни ТОЛЬКО валидный JSON внутри блока ```json ... ``` без лишнего текста:
{
  "type": "docx",
  "filename": "document.docx",
  "title": "Главный заголовок",
  "subtitle": "Подзаголовок (необязательно)",
  "sections": [{"heading": "Раздел", "text": "Текст...", "bullets": ["Пункт 1"]}]
}

Если пользователь просит создать файл Excel (.xlsx, таблицу, смету, расписание), верни ТОЛЬКО валидный JSON внутри блока ```json ... ``` без лишнего текста:
{
  "type": "xlsx",
  "filename": "table.xlsx",
  "sheet": "Данные",
  "headers": ["Колонка 1", "Колонка 2"],
  "rows": [["Значение 1", "Значение 2"]]
}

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
    game_stars INTEGER DEFAULT 25,
    ai_stars INTEGER DEFAULT 0,
    lang TEXT DEFAULT '',
    referred_by INTEGER DEFAULT 0,
    referrals_count INTEGER DEFAULT 0,
    games_played INTEGER DEFAULT 0,
    total_won INTEGER DEFAULT 0,
    created_at TEXT DEFAULT '',
    img_date TEXT DEFAULT '',
    img_count INTEGER DEFAULT 0,
    voice_date TEXT DEFAULT '',
    voice_count INTEGER DEFAULT 0
)
""")
cur.execute("""
CREATE TABLE IF NOT EXISTS bot_meta (
    key TEXT PRIMARY KEY,
    value TEXT DEFAULT ''
)
""")
cur.execute("""
CREATE TABLE IF NOT EXISTS withdrawals (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    user_id INTEGER,
    username TEXT,
    wallet TEXT,
    amount INTEGER,
    status TEXT DEFAULT 'pending',
    created_at TEXT
)
""")
conn.commit()

# Автомиграция старой базы
cur.execute("PRAGMA table_info(users)")
existing_cols = {row[1] for row in cur.fetchall()}
migrations = {
    "username": "TEXT DEFAULT ''",
    "first_name": "TEXT DEFAULT ''",
    "game_stars": "INTEGER DEFAULT 25",
    "ai_stars": "INTEGER DEFAULT 0",
    "lang": "TEXT DEFAULT ''",
    "referred_by": "INTEGER DEFAULT 0",
    "referrals_count": "INTEGER DEFAULT 0",
    "games_played": "INTEGER DEFAULT 0",
    "total_won": "INTEGER DEFAULT 0",
    "created_at": "TEXT DEFAULT ''",
    "img_date": "TEXT DEFAULT ''",
    "img_count": "INTEGER DEFAULT 0",
    "voice_date": "TEXT DEFAULT ''",
    "voice_count": "INTEGER DEFAULT 0",
}
added_game_stars = "game_stars" not in existing_cols
for col_name, col_def in migrations.items():
    if col_name not in existing_cols:
        cur.execute(f"ALTER TABLE users ADD COLUMN {col_name} {col_def}")
if added_game_stars and "stars" in existing_cols:
    cur.execute("UPDATE users SET game_stars = stars")
conn.commit()


def set_meta(key: str, value: str) -> None:
    cur.execute("INSERT OR REPLACE INTO bot_meta (key, value) VALUES (?, ?)", (key, value))
    conn.commit()


def get_meta(key: str) -> str:
    cur.execute("SELECT value FROM bot_meta WHERE key = ?", (key,))
    row = cur.fetchone()
    return row[0] if row else ""


def track_admin(user: types.User) -> None:
    if user and user.username and user.username.lower() == ADMIN_USERNAME:
        set_meta("admin_chat_id", str(user.id))


def get_admin_chat_id() -> int | None:
    val = ADMIN_CHAT_ID_ENV or get_meta("admin_chat_id")
    return int(val) if val and val.isdigit() else None


def ensure_user(user: types.User, referred_by: int = 0) -> bool:
    track_admin(user)
    cur.execute("SELECT user_id FROM users WHERE user_id = ?", (user.id,))
    if cur.fetchone() is None:
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        cur.execute(
            """
            INSERT INTO users (
                user_id, username, first_name, stars, game_stars, ai_stars,
                lang, referred_by, referrals_count, games_played, total_won, created_at
            ) VALUES (?, ?, ?, ?, ?, 0, '', ?, 0, 0, 0, ?)
            """,
            (
                user.id,
                user.username or "",
                user.first_name or "",
                START_BONUS,
                START_BONUS,
                referred_by,
                now_str,
            ),
        )
        conn.commit()
        return True
    cur.execute(
        "UPDATE users SET username = ?, first_name = ? WHERE user_id = ?",
        (user.username or "", user.first_name or "", user.id),
    )
    conn.commit()
    return False


def get_lang(user_id: int) -> str:
    cur.execute("SELECT COALESCE(lang, '') FROM users WHERE user_id = ?", (user_id,))
    row = cur.fetchone()
    return row[0] if row and row[0] in TEXTS else ""


def set_lang(user_id: int, lang: str) -> None:
    cur.execute("UPDATE users SET lang = ? WHERE user_id = ?", (lang, user_id))
    conn.commit()


def tr(user_id: int, key: str, **kwargs) -> str:
    lang = get_lang(user_id) or "ru"
    template = TEXTS.get(lang, TEXTS["ru"]).get(key, TEXTS["ru"].get(key, key))
    return template.format(**kwargs) if kwargs else template


def get_wallets(user_id: int) -> tuple[int, int]:
    cur.execute(
        "SELECT COALESCE(game_stars, 0), COALESCE(ai_stars, 0) FROM users WHERE user_id = ?",
        (user_id,),
    )
    row = cur.fetchone()
    return (row[0], row[1]) if row else (START_BONUS, 0)


def update_wallet(user_id: int, wallet: str, delta: int) -> int:
    col = "game_stars" if wallet == "game" else "ai_stars"
    game_s, ai_s = get_wallets(user_id)
    current = game_s if wallet == "game" else ai_s
    new_val = max(0, current + delta)
    cur.execute(f"UPDATE users SET {col} = ? WHERE user_id = ?", (new_val, user_id))
    conn.commit()
    return new_val


def add_referral_reward(referrer_id: int) -> int:
    cur.execute(
        "UPDATE users SET referrals_count = COALESCE(referrals_count, 0) + 1 WHERE user_id = ?",
        (referrer_id,),
    )
    conn.commit()
    return update_wallet(referrer_id, "game", REF_BONUS)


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
    cur.execute(
        """
        SELECT COALESCE(game_stars, 0), COALESCE(ai_stars, 0),
               COALESCE(games_played, 0), COALESCE(total_won, 0),
               COALESCE(referrals_count, 0)
        FROM users WHERE user_id = ?
        """,
        (user_id,),
    )
    row = cur.fetchone()
    return row if row else (START_BONUS, 0, 0, 0, 0)


def get_daily_quota(user_id: int, kind: str) -> tuple[int, int]:
    today = datetime.now().strftime("%Y-%m-%d")
    date_col = "img_date" if kind == "img" else "voice_date"
    cnt_col = "img_count" if kind == "img" else "voice_count"
    limit = FREE_IMG_PER_DAY if kind == "img" else FREE_VOICE_PER_DAY
    cur.execute(
        f"SELECT COALESCE({date_col}, ''), COALESCE({cnt_col}, 0) FROM users WHERE user_id = ?",
        (user_id,),
    )
    row = cur.fetchone()
    if row is None or row[0] != today:
        return 0, limit
    return row[1], max(0, limit - row[1])


def increment_daily_usage(user_id: int, kind: str) -> None:
    today = datetime.now().strftime("%Y-%m-%d")
    date_col = "img_date" if kind == "img" else "voice_date"
    cnt_col = "img_count" if kind == "img" else "voice_count"
    used, _ = get_daily_quota(user_id, kind)
    cur.execute(
        f"UPDATE users SET {date_col} = ?, {cnt_col} = ? WHERE user_id = ?",
        (today, used + 1, user_id),
    )
    conn.commit()


# --- WORD / EXCEL ---
def build_docx(data: dict) -> io.BytesIO:
    doc = Document()
    if data.get("title"):
        doc.add_heading(str(data["title"]).strip(), level=0)
    if data.get("subtitle"):
        p = doc.add_paragraph(str(data["subtitle"]).strip())
        p.italic = True
    for sec in data.get("sections") or []:
        if not isinstance(sec, dict):
            continue
        if sec.get("heading"):
            doc.add_heading(str(sec["heading"]).strip(), level=1)
        if sec.get("text"):
            for para in str(sec["text"]).split("\n"):
                if para.strip():
                    doc.add_paragraph(para.strip())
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
    ws.title = (str(data.get("sheet") or "Данные").strip()[:31]) or "Данные"
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="2B547E", end_color="2B547E", fill_type="solid")
    headers = data.get("headers") or []
    if headers:
        clean_h = [str(h) for h in headers]
        ws.append(clean_h)
        for i in range(1, len(clean_h) + 1):
            c = ws.cell(row=1, column=i)
            c.font = header_font
            c.fill = header_fill
            c.alignment = Alignment(horizontal="center", vertical="center")
    for row in data.get("rows") or []:
        if isinstance(row, list):
            ws.append([v if isinstance(v, (int, float)) else str(v) for v in row])
    for col_cells in ws.columns:
        max_len = max((len(str(c.value or "")) for c in col_cells), default=10)
        ws.column_dimensions[col_cells[0].column_letter].width = min(max_len + 4, 45)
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
                    "content": "Translate into a concise, vivid English prompt for an AI image generator. Return ONLY the English prompt.",
                },
                {"role": "user", "content": user_text},
            ],
        )
        return (resp.choices[0].message.content or "").strip() or user_text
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
                raise RuntimeError("Empty image")
            return data


# --- ИЗМЕНЕНИЕ ГОЛОСА (FFMPEG) ---
VOICE_EFFECTS = {
    "bass": ("🐻 Глубокий бас", "asetrate=44100*0.75,aresample=44100,atempo=1.25"),
    "chipmunk": ("🐿 Бурундук", "asetrate=44100*1.45,aresample=44100,atempo=0.72"),
    "robot": ("🤖 Робот", "asetrate=44100*0.9,aresample=44100,aecho=0.8:0.88:6:0.4"),
    "radio": ("📻 Рация", "highpass=f=300,lowpass=f=3000,aecho=0.6:0.4:20:0.3"),
}


async def apply_voice_effect(src_path: str, effect_key: str) -> str:
    _, af = VOICE_EFFECTS[effect_key]
    out_path = src_path + f"_{effect_key}.ogg"
    proc = await asyncio.create_subprocess_exec(
        "ffmpeg", "-y", "-i", src_path, "-af", af, "-c:a", "libopus", out_path,
        stdout=asyncio.subprocess.PIPE,
        stderr=asyncio.subprocess.PIPE,
    )
    _, stderr = await proc.communicate()
    if proc.returncode != 0:
        raise RuntimeError(stderr.decode("utf-8", errors="ignore")[-200:])
    return out_path


# --- КЛАВИАТУРЫ ---
def lang_keyboard(first_time: bool = False) -> InlineKeyboardMarkup:
    prefix = "setlang_first_" if first_time else "setlang_"
    rows = [
        [
            InlineKeyboardButton(text="🇷🇺 Русский", callback_data=f"{prefix}ru"),
            InlineKeyboardButton(text="🇨🇳 中文", callback_data=f"{prefix}zh"),
        ],
        [
            InlineKeyboardButton(text="🇺🇸 English (US)", callback_data=f"{prefix}en_us"),
            InlineKeyboardButton(text="🇬🇧 English (UK)", callback_data=f"{prefix}en_uk"),
        ],
    ]
    if not first_time:
        rows.append([InlineKeyboardButton(text="⬅️", callback_data="back_main")])
    return InlineKeyboardMarkup(inline_keyboard=rows)


def main_menu(user_id: int) -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(text=tr(user_id, "btn_ai"), callback_data="ai_start"),
                InlineKeyboardButton(text=tr(user_id, "btn_img"), callback_data="img_start"),
            ],
            [
                InlineKeyboardButton(text=tr(user_id, "btn_voice"), callback_data="voice_start"),
                InlineKeyboardButton(text=tr(user_id, "btn_games"), callback_data="games_menu"),
            ],
            [
                InlineKeyboardButton(text=tr(user_id, "btn_profile"), callback_data="profile"),
                InlineKeyboardButton(text=tr(user_id, "btn_topup"), callback_data="buy_stars"),
            ],
            [
                InlineKeyboardButton(text=tr(user_id, "btn_settings"), callback_data="settings_menu"),
            ],
        ]
    )


def games_menu(user_id: int) -> InlineKeyboardMarkup:
    bet = user_bets.get(user_id, 10)
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(text=f"{'✅' if bet == b else ''}{b}⭐", callback_data=f"bet_{b}")
                for b in BET_OPTIONS[:4]
            ],
            [
                InlineKeyboardButton(text=f"{'✅' if bet == b else ''}{b}⭐", callback_data=f"bet_{b}")
                for b in BET_OPTIONS[4:]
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
                InlineKeyboardButton(text="⭐ Пополнить Игровой", callback_data="topup_wallet_game"),
                InlineKeyboardButton(text=tr(user_id, "btn_back"), callback_data="back_main"),
            ],
        ]
    )


def ai_menu_kb(user_id: int) -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(text="🧹 Очистить диалог", callback_data="ai_clear"),
                InlineKeyboardButton(text=tr(user_id, "btn_back"), callback_data="back_main"),
            ]
        ]
    )


def ai_wallet_kb(user_id: int) -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(text="⭐ Пополнить Кошелёк ИИ", callback_data="topup_wallet_ai"),
                InlineKeyboardButton(text=tr(user_id, "btn_back"), callback_data="back_main"),
            ]
        ]
    )


def reset_modes(user_id: int) -> None:
    ai_mode_users.discard(user_id)
    img_mode_users.discard(user_id)
    voice_mode_users.discard(user_id)
    withdraw_state.pop(user_id, None)


# --- КОМАНДЫ ---
@dp.message(Command("start"))
async def cmd_start(message: types.Message):
    args = message.text.split()
    ref_id = 0
    if len(args) > 1 and args[1].startswith("ref_"):
        raw = args[1].replace("ref_", "")
        if raw.isdigit() and int(raw) != message.from_user.id:
            ref_id = int(raw)

    is_new = ensure_user(message.from_user, referred_by=ref_id)
    reset_modes(message.from_user.id)

    if is_new and ref_id:
        new_bal = add_referral_reward(ref_id)
        try:
            await bot.send_message(
                ref_id,
                f"🎉 По твоей ссылке пришёл новый пользователь!\n"
                f"Начислено **+{REF_BONUS} ⭐** на Игровой кошелёк.\n"
                f"Текущий игровой баланс: **{new_bal} ⭐**",
                parse_mode="Markdown",
            )
        except Exception:
            pass

    if not get_lang(message.from_user.id):
        return await message.answer(
            "🌍 Выбери язык / Choose language / 选择语言:",
            reply_markup=lang_keyboard(first_time=True),
        )

    game_s, ai_s = get_wallets(message.from_user.id)
    await message.answer(
        tr(message.from_user.id, "welcome", name=message.from_user.first_name, game=game_s, ai=ai_s),
        reply_markup=main_menu(message.from_user.id),
        parse_mode="Markdown",
    )


@dp.callback_query(F.data.startswith("setlang_"))
async def cb_set_lang(call: types.CallbackQuery):
    parts = call.data.split("_")
    lang = "_".join(parts[2:]) if parts[1] == "first" else "_".join(parts[1:])
    if lang in TEXTS:
        set_lang(call.from_user.id, lang)
    game_s, ai_s = get_wallets(call.from_user.id)
    await call.answer(tr(call.from_user.id, "lang_saved"))
    await call.message.edit_text(
        tr(call.from_user.id, "main_menu", game=game_s, ai=ai_s),
        reply_markup=main_menu(call.from_user.id),
        parse_mode="Markdown",
    )


@dp.callback_query(F.data == "settings_menu")
async def cb_settings(call: types.CallbackQuery):
    reset_modes(call.from_user.id)
    await call.message.edit_text(
        tr(call.from_user.id, "settings"),
        reply_markup=lang_keyboard(first_time=False),
        parse_mode="Markdown",
    )


@dp.callback_query(F.data == "back_main")
async def cb_back(call: types.CallbackQuery):
    reset_modes(call.from_user.id)
    game_s, ai_s = get_wallets(call.from_user.id)
    await call.message.edit_text(
        tr(call.from_user.id, "main_menu", game=game_s, ai=ai_s),
        reply_markup=main_menu(call.from_user.id),
        parse_mode="Markdown",
    )


# --- ПРОФИЛЬ, РЕФЕРАЛЫ И ВЫВОД ---
def profile_text_and_kb(user_id: int) -> tuple[str, InlineKeyboardMarkup]:
    game_s, ai_s, played, total_won, refs = get_user_stats(user_id)
    _, img_free = get_daily_quota(user_id, "img")
    _, voice_free = get_daily_quota(user_id, "voice")
    ref_link = f"https://t.me/{BOT_USERNAME}?start=ref_{user_id}" if BOT_USERNAME else "—"
    text = (
        f"👤 **Профиль**\n\n"
        f"🎮 Игровой кошелёк: **{game_s} ⭐**\n"
        f"🤖 Кошелёк ИИ: **{ai_s} ⭐**\n"
        f"🎨 Бесплатных фото сегодня: **{img_free}/{FREE_IMG_PER_DAY}**\n"
        f"🎙 Бесплатных голосов сегодня: **{voice_free}/{FREE_VOICE_PER_DAY}**\n"
        f"🎲 Сыграно игр: **{played}** | Выиграно: **{total_won} ⭐**\n\n"
        f"👥 Приглашено друзей: **{refs}** (+{REF_BONUS} ⭐ за каждого)\n"
        f"🔗 Твоя ссылка:\n`{ref_link}`"
    )
    kb = InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(text="⭐ Пополнить", callback_data="buy_stars"),
                InlineKeyboardButton(text="💸 Вывести звёзды", callback_data="withdraw_menu"),
            ],
            [InlineKeyboardButton(text=tr(user_id, "btn_back"), callback_data="back_main")],
        ]
    )
    return text, kb


@dp.message(Command("balance"))
async def cmd_balance(message: types.Message):
    ensure_user(message.from_user)
    reset_modes(message.from_user.id)
    text, kb = profile_text_and_kb(message.from_user.id)
    await message.answer(text, reply_markup=kb, parse_mode="Markdown")


@dp.callback_query(F.data == "profile")
async def cb_profile(call: types.CallbackQuery):
    reset_modes(call.from_user.id)
    text, kb = profile_text_and_kb(call.from_user.id)
    await call.message.edit_text(text, reply_markup=kb, parse_mode="Markdown")


@dp.callback_query(F.data == "withdraw_menu")
async def cb_withdraw_menu(call: types.CallbackQuery):
    game_s, ai_s = get_wallets(call.from_user.id)
    kb = InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text=f"🎮 С Игрового ({game_s} ⭐)", callback_data="wd_game")],
            [InlineKeyboardButton(text=f"🤖 С Кошелька ИИ ({ai_s} ⭐)", callback_data="wd_ai")],
            [InlineKeyboardButton(text="⬅️ Назад", callback_data="profile")],
        ]
    )
    await call.message.edit_text(
        f"💸 **Вывод звёзд**\nМинимальная сумма вывода: **{MIN_WITHDRAW} ⭐**.\nВыбери кошелёк, с которого хочешь вывести:",
        reply_markup=kb,
        parse_mode="Markdown",
    )


@dp.callback_query(F.data.in_({"wd_game", "wd_ai"}))
async def cb_withdraw_wallet(call: types.CallbackQuery):
    wallet = "game" if call.data == "wd_game" else "ai"
    game_s, ai_s = get_wallets(call.from_user.id)
    bal = game_s if wallet == "game" else ai_s
    if bal < MIN_WITHDRAW:
        return await call.answer(f"Минимум для вывода — {MIN_WITHDRAW} ⭐ (у тебя {bal} ⭐)", show_alert=True)
    reset_modes(call.from_user.id)
    withdraw_state[call.from_user.id] = {"wallet": wallet}
    await call.message.edit_text(
        f"✍️ Напиши сумму звёзд для вывода (от **{MIN_WITHDRAW}** до **{bal}**):",
        reply_markup=InlineKeyboardMarkup(
            inline_keyboard=[[InlineKeyboardButton(text="❌ Отмена", callback_data="profile")]]
        ),
        parse_mode="Markdown",
    )


# --- ПОПОЛНЕНИЕ (РАЗДЕЛЕНИЕ КОШЕЛЬКОВ) ---
@dp.callback_query(F.data == "buy_stars")
async def cb_buy_stars(call: types.CallbackQuery):
    kb = InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="🎮 Пополнить Игровой кошелёк", callback_data="topup_wallet_game")],
            [InlineKeyboardButton(text="🤖 Пополнить Кошелёк ИИ", callback_data="topup_wallet_ai")],
            [InlineKeyboardButton(text=tr(call.from_user.id, "btn_back"), callback_data="back_main")],
        ]
    )
    await call.message.edit_text(
        tr(call.from_user.id, "choose_wallet"),
        reply_markup=kb,
        parse_mode="Markdown",
    )


@dp.callback_query(F.data.in_({"topup_wallet_game", "topup_wallet_ai"}))
async def cb_choose_topup_amount(call: types.CallbackQuery):
    wallet = "game" if call.data.endswith("game") else "ai"
    label = "🎮 Игровой кошелёк" if wallet == "game" else "🤖 Кошелёк ИИ"
    kb = InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text=f"{a} ⭐", callback_data=f"pay_{wallet}_{a}") for a in TOPUP_OPTIONS[:4]],
            [InlineKeyboardButton(text=f"{a} ⭐", callback_data=f"pay_{wallet}_{a}") for a in TOPUP_OPTIONS[4:]],
            [InlineKeyboardButton(text="⬅️ Назад
