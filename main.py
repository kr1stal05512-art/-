import asyncio
import base64
import html
import io
import json
import logging
import os
import random
import re
import shutil
import sqlite3
import tempfile
from datetime import datetime
from urllib.parse import quote

import aiohttp
import edge_tts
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
BOT_USERNAME_CACHE = ""

# Состояния пользователей в памяти
ai_mode_users = set()
img_mode_users = set()
voice_mode_users = set()
withdraw_input_users = set()
custom_bet_input_users = set()    # Пользователь вводит свою ставку в мини-играх
dev_give_input_users = set()      # Админ вводит @username сумма
dev_withdraw_input_users = set()  # Админ вводит сумму списания из кассы бота
pending_voice_tasks = {}          # user_id: {"type": "audio"|"text", "file_id": ..., "text": ...}
user_bets = {}                    # user_id: текущая ставка
mines_sessions = {}               # user_id: активная игра в мины
chat_histories = {}               # user_id: история диалога с ИИ

START_BONUS = 25
TEST_CREATOR_USERNAMES = {"zahar_07_w", "neverlose_07"}
TEST_CREATOR_BONUS = 3000

FREE_IMG_PER_DAY = 2
IMG_PRICE_STARS = 10
FREE_VOICE_PER_DAY = 2
VOICE_PRICE_STARS = 5
MIN_WITHDRAW_STARS = 200
MIN_BET_STARS = 3
REF_REWARD_STARS = 10
REF_REWARD_IMG = 2
REF_REWARD_VOICE = 1

BET_OPTIONS = [10, 15, 20, 25, 36, 50, 100, 200]
TOPUP_OPTIONS = [10, 15, 20, 25, 36, 50, 100, 150, 200]
AUDIO_EXTS = (".mp3", ".wav", ".ogg", ".oga", ".opus", ".m4a", ".aac", ".flac")
MINES_MULTS = [1.20, 1.45, 1.75, 2.15, 2.65, 3.30, 4.10, 5.15, 6.50, 8.30, 10.70, 14.00, 19.00]
SLOT_SYMBOLS = ["🍫", "🍇", "🍋", "7️⃣"]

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

# Нейросетевые голоса Microsoft Edge TTS
EDGE_VOICES = {
    "ru": {"female": "ru-RU-SvetlanaNeural", "male": "ru-RU-DmitryNeural"},
    "en_us": {"female": "en-US-JennyNeural", "male": "en-US-GuyNeural"},
    "en_uk": {"female": "en-GB-SoniaNeural", "male": "en-GB-RyanNeural"},
    "zh": {"female": "zh-CN-XiaoxiaoNeural", "male": "zh-CN-YunxiNeural"},
}

TEXTS = {
    "ru": {
        "welcome": "👋 Привет, {name}!\n\nДобро пожаловать в <b>НейроКент</b> — нейросеть, решение задач по фото, работа с файлами, генерация и редактирование фото, смена голоса, мини-игры и звёзды.\n\n💰 Баланс: <b>{stars} ⭐</b>\nВыбирай раздел:",
        "main_menu": "🏠 <b>Главное меню</b>\n💰 Баланс: <b>{stars} ⭐</b>\n\nВыбирай раздел:",
        "btn_ai": "🤖 Нейросеть",
        "btn_img": "🎨 Создать / Изменить фото",
        "btn_voice": "🎙 Смена голоса",
        "btn_games": "🎮 Мини-игры",
        "btn_wallet": "⭐ Кошелёк / Вывод",
        "btn_ref": "👥 Пригласить",
        "btn_profile": "👤 Профиль ({stars} ⭐)",
        "btn_settings": "⚙️ Настройки",
        "btn_help": "ℹ️ Помощь",
        "btn_back": "⬅️ В главное меню",
        "btn_topup": "⭐ Пополнить звёзды",
        "ai_prompt": "🤖 <b>Режим нейросети включён.</b>\n\n• Пиши любой вопрос текстом\n• <b>Скидывай фото задания</b> с подписью (например: <i>«кратко и со смыслом»</i> или <i>«развёрнуто»</i>)\n• <b>Отправляй файлы</b> (<code>.docx</code>, <code>.xlsx</code>, <code>.txt</code>) с подписью, что с ними сделать\n• Проси создать Word или Excel",
        "img_prompt": "🎨 <b>Генерация и редактирование фото (без водяных знаков)</b>\n\n• <b>Напиши текстом</b>, что нарисовать с нуля\n• Или <b>скинь своё фото с подписью</b> (например: <i>«добавь солнечные очки и ночной город на фон»</i>), и я перерисую его по твоему запросу!\n\n• Бесплатно сегодня: <b>{free}/{total}</b>\n• Бонусных за друзей: <b>{bonus}</b>\n• Сверх лимита: <b>{price} ⭐</b>\n• Баланс: <b>{stars} ⭐</b>",
        "voice_prompt": "🎙 <b>Изменение голоса и озвучка</b>\n\nОтправь <b>голосовое сообщение</b>, <b>текст</b> или <b>файл</b> (аудио / <code>.txt</code> / <code>.docx</code>), а затем выбери голос (Певец, Женский, Диктор, Демон, Бас, Бурундук, Робот, Рация).\n• Бесплатно сегодня: <b>{free}/{total}</b>\n• Бонусных за друзей: <b>{bonus}</b>\n• Сверх лимита: <b>{price} ⭐</b>\n• Баланс: <b>{stars} ⭐</b>",
        "settings_title": "⚙️ <b>Настройки</b>\n\nТекущий язык: <b>{lang}</b>\nВыбери новый язык интерфейса и нейросети:",
        "lang_saved": "✅ Язык сохранён: <b>{lang}</b>",
    },
    "en_us": {
        "welcome": "👋 Hey, {name}!\n\nWelcome to <b>NeuroKent</b> — AI chat, photo problem solver, file assistant, image generator & editor, voice changer, mini-games & Stars.\n\n💰 Balance: <b>{stars} ⭐</b>\nChoose a section:",
        "main_menu": "🏠 <b>Main Menu</b>\n💰 Balance: <b>{stars} ⭐</b>\n\nChoose a section:",
        "btn_ai": "🤖 AI Chat",
        "btn_img": "🎨 Create / Edit Image",
        "btn_voice": "🎙 Voice Changer",
        "btn_games": "🎮 Mini-Games",
        "btn_wallet": "⭐ Wallet / Withdraw",
        "btn_ref": "👥 Invite Friends",
        "btn_profile": "👤 Profile ({stars} ⭐)",
        "btn_settings": "⚙️ Settings",
        "btn_help": "ℹ️ Help",
        "btn_back": "⬅️ Main Menu",
        "btn_topup": "⭐ Top Up Stars",
        "ai_prompt": "🤖 <b>AI Mode is ON.</b>\n\n• Ask any question\n• <b>Send a photo of a task</b> with a caption\n• <b>Send files</b> (<code>.docx</code>, <code>.xlsx</code>, <code>.txt</code>) with instructions\n• Ask to generate Word or Excel files",
        "img_prompt": "🎨 <b>AI Image Generator & Editor (No Watermark)</b>\n\n• <b>Send text</b> to generate an image\n• Or <b>send a photo with a caption</b> describing what to add or change!\n\n• Free left today: <b>{free}/{total}</b>\n• Referral bonus: <b>{bonus}</b>\n• After limit: <b>{price} ⭐</b>\n• Balance: <b>{stars} ⭐</b>",
        "voice_prompt": "🎙 <b>Voice Changer & Neural TTS</b>\n\nSend a <b>voice note</b>, <b>text message</b>, or <b>file</b> (audio / <code>.txt</code> / <code>.docx</code>), then pick a voice.\n• Free left today: <b>{free}/{total}</b>\n• Referral bonus: <b>{bonus}</b>\n• After limit: <b>{price} ⭐</b>\n• Balance: <b>{stars} ⭐</b>",
        "settings_title": "⚙️ <b>Settings</b>\n\nCurrent language: <b>{lang}</b>\nSelect your preferred language:",
        "lang_saved": "✅ Language updated: <b>{lang}</b>",
    },
    "en_uk": {
        "welcome": "👋 Hello, {name}!\n\nWelcome to <b>NeuroKent</b> — AI assistant, photo task solver, document helper, image generator & editor, voice changer, mini-games & Stars.\n\n💰 Balance: <b>{stars} ⭐</b>\nChoose a section:",
        "main_menu": "🏠 <b>Main Menu</b>\n💰 Balance: <b>{stars} ⭐</b>\n\nChoose a section:",
        "btn_ai": "🤖 AI Chat",
        "btn_img": "🎨 Create / Edit Image",
        "btn_voice": "🎙 Voice Changer",
        "btn_games": "🎮 Mini-Games",
        "btn_wallet": "⭐ Wallet / Withdraw",
        "btn_ref": "👥 Invite Friends",
        "btn_profile": "👤 Profile ({stars} ⭐)",
        "btn_settings": "⚙️ Settings",
        "btn_help": "ℹ️ Help",
        "btn_back": "⬅️ Main Menu",
        "btn_topup": "⭐ Top Up Stars",
        "ai_prompt": "🤖 <b>AI Mode is active.</b>\n\n• Ask any question\n• <b>Send a photo of a task</b> with a caption\n• <b>Send files</b> (<code>.docx</code>, <code>.xlsx</code>, <code>.txt</code>) with instructions\n• Request Word or Excel documents",
        "img_prompt": "🎨 <b>AI Image Generator & Editor (No Watermark)</b>\n\n• <b>Send text</b> to generate an image\n• Or <b>send a photo with a caption</b> describing what to add or change!\n\n• Free left today: <b>{free}/{total}</b>\n• Referral bonus: <b>{bonus}</b>\n• Beyond limit: <b>{price} ⭐</b>\n• Balance: <b>{stars} ⭐</b>",
        "voice_prompt": "🎙 <b>Voice Changer & Neural TTS</b>\n\nSend a <b>voice note</b>, <b>text message</b>, or <b>file</b> (audio / <code>.txt</code> / <code>.docx</code>), then choose a voice.\n• Free left today: <b>{free}/{total}</b>\n• Referral bonus: <b>{bonus}</b>\n• Beyond limit: <b>{price} ⭐</b>\n• Balance: <b>{stars} ⭐</b>",
        "settings_title": "⚙️ <b>Settings</b>\n\nCurrent language: <b>{lang}</b>\nSelect your preferred language:",
        "lang_saved": "✅ Language updated: <b>{lang}</b>",
    },
    "zh": {
        "welcome": "👋 你好，{name}！\n\n欢迎使用 <b>NeuroKent</b> — AI 聊天、拍照解题、文件处理、AI 生图/修图、变声器、小游戏和星星。\n\n💰 余额：<b>{stars} ⭐</b>\n请选择功能：",
        "main_menu": "🏠 <b>主菜单</b>\n💰 余额：<b>{stars} ⭐</b>\n\n请选择功能：",
        "btn_ai": "🤖 AI 助手",
        "btn_img": "🎨 生成 / 修改图片",
        "btn_voice": "🎙 声音变换",
        "btn_games": "🎮 小游戏",
        "btn_wallet": "⭐ 钱包 / 提现",
        "btn_ref": "👥 邀请好友",
        "btn_profile": "👤 个人资料 ({stars} ⭐)",
        "btn_settings": "⚙️ 设置",
        "btn_help": "ℹ️ 帮助",
        "btn_back": "⬅️ 返回主菜单",
        "btn_topup": "⭐ 充值星星",
        "ai_prompt": "🤖 <b>AI 模式已开启</b>\n\n• 发送任何文字问题\n• <b>发送题目照片</b>并附说明\n• <b>发送文件</b>（<code>.docx</code>、<code>.xlsx</code>、<code>.txt</code>）并说明要求\n• 支持生成 Word 或 Excel 文件",
        "img_prompt": "🎨 <b>AI 图片生成与修改（无水印）</b>\n\n• 发送文字生成图片\n• 或发送照片并附文字说明你想添加或修改的内容！\n\n• 今日免费剩余：<b>{free}/{total}</b>\n• 邀请奖励剩余：<b>{bonus}</b>\n• 超出后：<b>{price} ⭐</b> / 张\n• 当前余额：<b>{stars} ⭐</b>",
        "voice_prompt": "🎙 <b>声音变换</b>\n\n发送<b>语音消息</b>、<b>文字</b>或<b>文件</b>，然后选择声音效果。\n• 今日免费剩余：<b>{free}/{total}</b>\n• 邀请奖励剩余：<b>{bonus}</b>\n• 超出后：<b>{price} ⭐</b> / 次\n• 当前余额：<b>{stars} ⭐</b>",
        "settings_title": "⚙️ <b>设置</b>\n\n当前语言：<b>{lang}</b>\n请选择语言：",
        "lang_saved": "✅ 语言已切换为：<b>{lang}</b>",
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
    referred_by INTEGER DEFAULT 0,
    ref_count INTEGER DEFAULT 0,
    ref_unclaimed INTEGER DEFAULT 0,
    ref_stars_earned INTEGER DEFAULT 0,
    ref_img_earned INTEGER DEFAULT 0,
    ref_voice_earned INTEGER DEFAULT 0,
    bonus_img INTEGER DEFAULT 0,
    bonus_voice INTEGER DEFAULT 0,
    got_creator_3000 INTEGER DEFAULT 0
)
""")
cur.execute("""
CREATE TABLE IF NOT EXISTS withdrawals (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    user_id INTEGER,
    username TEXT,
    amount INTEGER,
    status TEXT DEFAULT 'pending',
    created_at TEXT
)
""")
cur.execute("""
CREATE TABLE IF NOT EXISTS bot_finance (
    id INTEGER PRIMARY KEY CHECK (id = 1),
    bot_balance INTEGER DEFAULT 0,
    xtr_received INTEGER DEFAULT 0,
    services_earned INTEGER DEFAULT 0,
    games_profit INTEGER DEFAULT 0,
    dev_withdrawn INTEGER DEFAULT 0
)
""")
cur.execute("INSERT OR IGNORE INTO bot_finance (id, bot_balance, xtr_received, services_earned, games_profit, dev_withdrawn) VALUES (1, 0, 0, 0, 0, 0)")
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
    "referred_by": "INTEGER DEFAULT 0",
    "ref_count": "INTEGER DEFAULT 0",
    "ref_unclaimed": "INTEGER DEFAULT 0",
    "ref_stars_earned": "INTEGER DEFAULT 0",
    "ref_img_earned": "INTEGER DEFAULT 0",
    "ref_voice_earned": "INTEGER DEFAULT 0",
    "bonus_img": "INTEGER DEFAULT 0",
    "bonus_voice": "INTEGER DEFAULT 0",
    "got_creator_3000": "INTEGER DEFAULT 0",
}
for col_name, col_def in migrations.items():
    if col_name not in existing_cols:
        cur.execute(f"ALTER TABLE users ADD COLUMN {col_name} {col_def}")
conn.commit()

# Разовое начисление +3000 ⭐ для @Zahar_07_W и @Neverlose_07, если они уже есть в базе
for _uname in TEST_CREATOR_USERNAMES:
    cur.execute(
        """
        UPDATE users
        SET stars = COALESCE(stars, 0) + ?, got_creator_3000 = 1
        WHERE LOWER(COALESCE(username, '')) = ? AND COALESCE(got_creator_3000, 0) = 0
        """,
        (TEST_CREATOR_BONUS, _uname),
    )
conn.commit()


# --- КАССА БОТА И ПРАВА РАЗРАБОТЧИКА ---
def is_developer(user: types.User) -> bool:
    if user.username and user.username.lower() == ADMIN_USERNAME.lower():
        return True
    if ADMIN_ID_ENV.isdigit() and user.id == int(ADMIN_ID_ENV):
        return True
    return False


def is_developer_by_id(user_id: int) -> bool:
    if ADMIN_ID_ENV.isdigit() and user_id == int(ADMIN_ID_ENV):
        return True
    cur.execute("SELECT LOWER(COALESCE(username, '')) FROM users WHERE user_id = ?", (user_id,))
    row = cur.fetchone()
    return bool(row and row[0] == ADMIN_USERNAME.lower())


def get_bot_finance() -> dict:
    cur.execute("SELECT bot_balance, xtr_received, services_earned, games_profit, dev_withdrawn FROM bot_finance WHERE id = 1")
    row = cur.fetchone()
    if not row:
        return {"bot_balance": 0, "xtr_received": 0, "services_earned": 0, "games_profit": 0, "dev_withdrawn": 0}
    return {
        "bot_balance": row[0],
        "xtr_received": row[1],
        "services_earned": row[2],
        "games_profit": row[3],
        "dev_withdrawn": row[4],
    }


def add_bot_finance(delta_balance: int = 0, delta_xtr: int = 0, delta_services: int = 0, delta_games: int = 0, delta_dev_wd: int = 0) -> None:
    cur.execute(
        """
        UPDATE bot_finance
        SET bot_balance = MAX(0, bot_balance + ?),
            xtr_received = xtr_received + ?,
            services_earned = services_earned + ?,
            games_profit = games_profit + ?,
            dev_withdrawn = dev_withdrawn + ?
        WHERE id = 1
        """,
        (delta_balance, delta_xtr, delta_services, delta_games, delta_dev_wd),
    )
    conn.commit()


def grant_creator_bonus_if_needed(user: types.User) -> None:
    uname = (user.username or "").lstrip("@").lower()
    if uname not in TEST_CREATOR_USERNAMES:
        return
    cur.execute(
        """
        UPDATE users
        SET stars = COALESCE(stars, 0) + ?, got_creator_3000 = 1
        WHERE user_id = ? AND COALESCE(got_creator_3000, 0) = 0
        """,
        (TEST_CREATOR_BONUS, user.id),
    )
    conn.commit()


def ensure_user(user: types.User, referred_by: int = 0) -> tuple:
    """
    Возвращает (ref_status, is_new_user).
    """
    cur.execute("SELECT user_id, COALESCE(referred_by, 0) FROM users WHERE user_id = ?", (user.id,))
    row = cur.fetchone()
    valid_ref = referred_by if (referred_by and referred_by != user.id) else 0
    if valid_ref:
        cur.execute("SELECT user_id FROM users WHERE user_id = ?", (valid_ref,))
        if cur.fetchone() is None:
            valid_ref = 0

    if row is None:
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        cur.execute(
            """
            INSERT INTO users (user_id, username, first_name, stars, games_played, total_won, created_at, referred_by)
            VALUES (?, ?, ?, ?, 0, 0, ?, ?)
            """,
            (user.id, user.username or "", user.first_name or "", START_BONUS, now_str, valid_ref),
        )
        if valid_ref:
            cur.execute(
                """
                UPDATE users
                SET ref_count = COALESCE(ref_count, 0) + 1,
                    ref_unclaimed = COALESCE(ref_unclaimed, 0) + 1
                WHERE user_id = ?
                """,
                (valid_ref,),
            )
            conn.commit()
            grant_creator_bonus_if_needed(user)
            return "new_ref", True
        conn.commit()
        grant_creator_bonus_if_needed(user)
        return "ok", True

    current_ref = row[1]
    cur.execute(
        "UPDATE users SET username = ?, first_name = ? WHERE user_id = ?",
        (user.username or "", user.first_name or "", user.id),
    )
    if valid_ref and current_ref == 0:
        cur.execute("UPDATE users SET referred_by = ? WHERE user_id = ?", (valid_ref, user.id))
        cur.execute(
            """
            UPDATE users
            SET ref_count = COALESCE(ref_count, 0) + 1,
                ref_unclaimed = COALESCE(ref_unclaimed, 0) + 1
            WHERE user_id = ?
            """,
            (valid_ref,),
        )
        conn.commit()
        grant_creator_bonus_if_needed(user)
        return "existing_ref", False

    conn.commit()
    grant_creator_bonus_if_needed(user)
    return "ok", False


def get_user_display(user_id: int) -> str:
    cur.execute("SELECT COALESCE(username, ''), COALESCE(first_name, '') FROM users WHERE user_id = ?", (user_id,))
    row = cur.fetchone()
    if not row:
        return f"id:{user_id}"
    uname, fname = row
    if uname:
        return f"@{html.escape(uname)} (<code>{user_id}</code>)"
    return f"{html.escape(fname or 'User')} (<code>{user_id}</code>)"


def get_user_lang(user_id: int) -> str:
    cur.execute("SELECT COALESCE(lang, '') FROM users WHERE user_id = ?", (user_id,))
    row = cur.fetchone()
    return row[0] if row else ""


def set_user_lang(user_id: int, lang: str) -> None:
    cur.execute("UPDATE users SET lang = ? WHERE user_id = ?", (lang, user_id))
    conn.commit()


def get_admin_chat_id():
    if ADMIN_ID_ENV.isdigit():
        return int(ADMIN_ID_ENV)
    cur.execute("SELECT user_id FROM users WHERE LOWER(username) = LOWER(?) LIMIT 1", (ADMIN_USERNAME,))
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


def get_ref_stats(user_id: int) -> dict:
    cur.execute(
        """
        SELECT COALESCE(ref_count, 0), COALESCE(ref_unclaimed, 0),
               COALESCE(ref_stars_earned, 0), COALESCE(ref_img_earned, 0), COALESCE(ref_voice_earned, 0),
               COALESCE(bonus_img, 0), COALESCE(bonus_voice, 0)
        FROM users WHERE user_id = ?
        """,
        (user_id,),
    )
    row = cur.fetchone()
    if not row:
        return {
            "count": 0, "unclaimed": 0, "stars_earned": 0,
            "img_earned": 0, "voice_earned": 0, "bonus_img": 0, "bonus_voice": 0,
        }
    return {
        "count": row[0],
        "unclaimed": row[1],
        "stars_earned": row[2],
        "img_earned": row[3],
        "voice_earned": row[4],
        "bonus_img": row[5],
        "bonus_voice": row[6],
    }


def get_total_bot_referrals() -> int:
    cur.execute("SELECT COALESCE(SUM(ref_count), 0) FROM users")
    row = cur.fetchone()
    return row[0] if row else 0


def get_bonus_count(user_id: int, col: str) -> int:
    cur.execute(f"SELECT COALESCE({col}, 0) FROM users WHERE user_id = ?", (user_id,))
    row = cur.fetchone()
    return row[0] if row else 0


def update_bonus_count(user_id: int, col: str, delta: int) -> int:
    new_val = max(0, get_bonus_count(user_id, col) + delta)
    cur.execute(f"UPDATE users SET {col} = ? WHERE user_id = ?", (new_val, user_id))
    conn.commit()
    return new_val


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
    withdraw_input_users.discard(user_id)
    custom_bet_input_users.discard(user_id)
    dev_give_input_users.discard(user_id)
    dev_withdraw_input_users.discard(user_id)


async def notify_admin(text: str, reply_markup: InlineKeyboardMarkup = None) -> None:
    admin_id = get_admin_chat_id()
    if not admin_id:
        return
    try:
        await bot.send_message(admin_id, text, reply_markup=reply_markup, parse_mode="HTML")
    except Exception as e:
        logging.error(f"Не удалось отправить уведомление админу: {e}")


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
    if lower.endswith((".txt", ".csv", ".py", ".md")):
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


# --- ГЕНЕРАЦИЯ И РЕДАКТИРОВАНИЕ ФОТО (БЕЗ ВОДЯНОГО ЗНАКА) ---
async def translate_to_image_prompt(user_text: str) -> str:
    if not ai_client:
        return user_text
    try:
        resp = await ai_client.chat.completions.create(
            model=AI_MODEL,
            messages=[
                {
                    "role": "system",
                    "content": "Translate the user's image description into a concise, vivid English prompt for an AI image generator. Do not include any watermarks or text unless requested. Return ONLY the English prompt.",
                },
                {"role": "user", "content": user_text},
            ],
        )
        translated = (resp.choices[0].message.content or "").strip()
        return translated or user_text
    except Exception:
        return user_text


async def build_edited_image_prompt(b64_img: str, edit_request: str) -> str:
    if not ai_client:
        return edit_request
    resp = await ai_client.chat.completions.create(
        model=AI_VISION_MODEL,
        messages=[
            {
                "role": "user",
                "content": [
                    {
                        "type": "text",
                        "text": (
                            "Describe this photo in rich visual detail (subject, pose, clothes, lighting, camera angle, background), "
                            f"and seamlessly apply the following edit requested by the user: '{edit_request}'. "
                            "Return ONLY a single cohesive English prompt for an AI image generator (Flux) that recreates this photo with the requested changes, photorealistic, high quality, no watermark."
                        ),
                    },
                    {"type": "image_url", "image_url": {"url": f"data:image/jpeg;base64,{b64_img}"}},
                ],
            }
        ],
    )
    return (resp.choices[0].message.content or "").strip() or edit_request


async def fetch_generated_image(prompt: str) -> bytes:
    seed = random.randint(1, 9999999)
    url = (
        f"https://image.pollinations.ai/prompt/{quote(prompt)}"
        f"?width=1024&height=1024&model=flux&nologo=true&enhance=true&seed={seed}"
    )
    timeout = aiohttp.ClientTimeout(total=90)
    async with aiohttp.ClientSession(timeout=timeout) as session:
        async with session.get(url) as resp:
            if resp.status != 200:
                raise RuntimeError(f"HTTP {resp.status}")
            data = await resp.read()
            if len(data) < 1000:
                raise RuntimeError("Empty image response")
            return data


# --- ОЗВУЧКА EDGE-TTS И СМЕНА ГОЛОСА (8 ЭФФЕКТОВ) ---
VOICE_EFFECTS = {
    "singer": (
        "🎤 Певец (сцена)",
        "aresample=48000,chorus=0.5:0.9:50|60|40:0.4|0.32|0.3:0.25|0.4|0.3:2|2.3|1.3,aecho=0.8:0.88:60:0.4",
        "male",
        "aresample=48000,chorus=0.5:0.9:50|60|40:0.4|0.32|0.3:0.25|0.4|0.3:2|2.3|1.3,aecho=0.8:0.88:60:0.4",
    ),
    "female": (
        "👩 Женский голос",
        "aresample=48000,asetrate=48000*1.22,aresample=48000,atempo=0.82",
        "female",
        None,
    ),
    "announcer": (
        "🎙 Мужской диктор",
        "aresample=48000,asetrate=48000*0.88,aresample=48000,atempo=1.12,equalizer=f=120:width_type=h:width=100:g=5",
        "male",
        None,
    ),
    "demon": (
        "😈 Демон (эхо)",
        "aresample=48000,asetrate=48000*0.65,aresample=48000,atempo=1.35,aecho=0.8:0.85:90:0.5",
        "male",
        "aresample=48000,asetrate=48000*0.68,aresample=48000,atempo=1.30,aecho=0.8:0.85:90:0.5",
    ),
    "bass": (
        "🐻 Глубокий бас",
        "aresample=48000,asetrate=48000*0.75,aresample=48000,atempo=1.25",
        "male",
        "aresample=48000,asetrate=48000*0.78,aresample=48000,atempo=1.22",
    ),
    "chipmunk": (
        "🐿 Бурундук",
        "aresample=48000,asetrate=48000*1.45,aresample=48000,atempo=0.72",
        "female",
        "aresample=48000,asetrate=48000*1.40,aresample=48000,atempo=0.74",
    ),
    "robot": (
        "🤖 Робот",
        "aresample=48000,vibrato=f=55:d=0.9,aecho=0.8:0.88:12:0.5",
        "male",
        "aresample=48000,vibrato=f=55:d=0.9,aecho=0.8:0.88:12:0.5",
    ),
    "radio": (
        "📻 Рация",
        "aresample=48000,highpass=f=350,lowpass=f=2500,volume=1.8",
        "male",
        "aresample=48000,highpass=f=350,lowpass=f=2500,volume=1.8",
    ),
}


def get_ffmpeg_bin() -> str:
    try:
        import imageio_ffmpeg
        exe = imageio_ffmpeg.get_ffmpeg_exe()
        if exe and os.path.exists(exe):
            return exe
    except Exception:
        pass
    sys_ffmpeg = shutil.which("ffmpeg")
    if sys_ffmpeg:
        return sys_ffmpeg
    raise FileNotFoundError("ffmpeg binary not found")


async def synthesize_text_edge_tts(text: str, lang_code: str = "ru", gender: str = "female") -> bytes:
    clean = re.sub(r"\s+", " ", text).strip()[:2000]
    if not clean:
        raise RuntimeError("Пустой текст для озвучки")
    voice_map = EDGE_VOICES.get(lang_code, EDGE_VOICES["ru"])
    voice_name = voice_map.get(gender, voice_map["female"])
    communicate = edge_tts.Communicate(clean, voice_name)
    out = io.BytesIO()
    async for chunk in communicate.stream():
        if chunk["type"] == "audio":
            out.write(chunk["data"])
    data = out.getvalue()
    if not data:
        raise RuntimeError("Не удалось озвучить текст")
    return data


async def process_voice_effect(input_bytes: bytes, af_filter: str | None, in_ext: str = ".ogg") -> tuple:
    """Возвращает (audio_bytes, is_voice_ogg)."""
    ffmpeg_bin = get_ffmpeg_bin()

    with tempfile.NamedTemporaryFile(suffix=in_ext, delete=False) as fin, \
         tempfile.NamedTemporaryFile(suffix=".ogg", delete=False) as fout_ogg, \
         tempfile.NamedTemporaryFile(suffix=".mp3", delete=False) as fout_mp3:
        in_path = fin.name
        out_ogg = fout_ogg.name
        out_mp3 = fout_mp3.name
        fin.write(input_bytes)

    filter_args = ["-af", af_filter] if af_filter else []
    try:
        attempts = [
            (["-vn", *filter_args, "-ar", "48000", "-ac", "1", "-c:a", "libopus", out_ogg], out_ogg, True),
            (["-vn", *filter_args, "-ar", "48000", "-ac", "1", "-c:a", "opus", "-strict", "-2", out_ogg], out_ogg, True),
            (["-vn", *filter_args, "-ar", "44100", "-ac", "1", "-c:a", "libmp3lame", out_mp3], out_mp3, False),
        ]
        last_err = ""
        for args, out_path, is_voice in attempts:
            proc = await asyncio.create_subprocess_exec(
                ffmpeg_bin, "-y", "-i", in_path, *args,
                stdout=asyncio.subprocess.PIPE,
                stderr=asyncio.subprocess.PIPE,
            )
            _, stderr = await proc.communicate()
            if proc.returncode == 0 and os.path.exists(out_path) and os.path.getsize(out_path) > 0:
                with open(out_path, "rb") as f:
                    return f.read(), is_voice
            last_err = stderr.decode("utf-8", errors="ignore")[-250:]
        raise RuntimeError(last_err or "Не удалось обработать аудио")
    finally:
        for p in (in_path, out_ogg, out_mp3):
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
    rows = [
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
            InlineKeyboardButton(text=t(user_id, "btn_ref"), callback_data="ref_menu"),
        ],
        [
            InlineKeyboardButton(text=t(user_id, "btn_profile", stars=stars), callback_data="profile"),
            InlineKeyboardButton(text=t(user_id, "btn_settings"), callback_data="settings_menu"),
        ],
        [
            InlineKeyboardButton(text=t(user_id, "btn_help"), callback_data="help_menu"),
        ],
    ]
    if is_developer_by_id(user_id):
        rows.append([InlineKeyboardButton(text="👑 Меню разработчика", callback_data="dev_menu")])
    return InlineKeyboardMarkup(inline_keyboard=rows)


def dev_menu_kb() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="🎁 Выдать звёзды по @username", callback_data="dev_give_stars")],
            [InlineKeyboardButton(text="💸 Вывести звёзды из кассы бота", callback_data="dev_withdraw_bot")],
            [InlineKeyboardButton(text="🔄 Обновить статистику", callback_data="dev_menu")],
            [InlineKeyboardButton(text="⬅️ В главное меню", callback_data="back_main")],
        ]
    )


def build_dev_menu_text() -> str:
    fin = get_bot_finance()
    cur.execute("SELECT COUNT(*), COALESCE(SUM(stars), 0) FROM users")
    u_count, u_stars = cur.fetchone()
    cur.execute("SELECT COUNT(*) FROM withdrawals WHERE status = 'pending'")
    pending_wd = cur.fetchone()[0]
    return (
        f"👑 <b>Меню разработчика (@{ADMIN_USERNAME})</b>\n\n"
        f"🏦 <b>Общий баланс (касса) бота:</b> <b>{fin['bot_balance']} ⭐</b>\n"
        f"• 💳 Реальные оплаты XTR: <b>{fin['xtr_received']} ⭐</b>\n"
        f"• 🛠 Оплаты услуг (фото/голос): <b>{fin['services_earned']} ⭐</b>\n"
        f"• 🎮 Прибыль с мини-игр: <b>{fin['games_profit']} ⭐</b>\n"
        f"• 📤 Снято разработчиком: <b>{fin['dev_withdrawn']} ⭐</b>\n\n"
        f"📊 <b>Мониторинг:</b>\n"
        f"• Всего пользователей: <b>{u_count}</b>\n"
        f"• Звёзд на руках у игроков: <b>{u_stars} ⭐</b>\n"
        f"• Заявок на вывод в ожидании: <b>{pending_wd}</b>"
    )


def games_menu(user_id: int) -> InlineKeyboardMarkup:
    bet = user_bets.get(user_id, 10)
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text=f"{'✅' if bet == b else ''}{b}⭐", callback_data=f"bet_{b}") for b in BET_OPTIONS[:4]],
            [InlineKeyboardButton(text=f"{'✅' if bet == b else ''}{b}⭐", callback_data=f"bet_{b}") for b in BET_OPTIONS[4:]],
            [InlineKeyboardButton(text=f"✏️ Своя ставка (от {MIN_BET_STARS} ⭐)", callback_data="bet_custom")],
            [
                InlineKeyboardButton(text="💣 Мины (поле 4×4)", callback_data="play_mines"),
                InlineKeyboardButton(text="🪙 Монетка (выбор)", callback_data="play_coin"),
            ],
            [
                InlineKeyboardButton(text="🎲 Кубик (выбор)", callback_data="play_dice"),
                InlineKeyboardButton(text="🎰 Слоты (рычаг)", callback_data="play_slots"),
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
                InlineKeyboardButton(text=VOICE_EFFECTS["singer"][0], callback_data="vfx_singer"),
                InlineKeyboardButton(text=VOICE_EFFECTS["female"][0], callback_data="vfx_female"),
            ],
            [
                InlineKeyboardButton(text=VOICE_EFFECTS["announcer"][0], callback_data="vfx_announcer"),
                InlineKeyboardButton(text=VOICE_EFFECTS["demon"][0], callback_data="vfx_demon"),
            ],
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
            [InlineKeyboardButton(text="⭐ Пополнить звёздами", callback_data="buy_stars")],
            [InlineKeyboardButton(text=f"📤 Вывести звёзды (от {MIN_WITHDRAW_STARS} ⭐)", callback_data="wallet_withdraw")],
            [InlineKeyboardButton(text=t(user_id, "btn_back"), callback_data="back_main")],
        ]
    )


def ref_reward_kb(user_id: int, include_back: bool = True) -> InlineKeyboardMarkup:
    rows = [
        [InlineKeyboardButton(text=f"⭐ Забрать +{REF_REWARD_STARS} звёзд", callback_data="ref_claim_stars")],
        [InlineKeyboardButton(text=f"🎨 Забрать +{REF_REWARD_IMG} генерации фото", callback_data="ref_claim_img")],
        [InlineKeyboardButton(text=f"🎙 Забрать +{REF_REWARD_VOICE} смену голоса", callback_data="ref_claim_voice")],
    ]
    if include_back:
        rows.append([InlineKeyboardButton(text=t(user_id, "btn_back"), callback_data="back_main")])
    return InlineKeyboardMarkup(inline_keyboard=rows)


def back_to_main_kb(user_id: int) -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        inline_keyboard=[[InlineKeyboardButton(text=t(user_id, "btn_back"), callback_data="back_main")]]
    )


def build_ref_menu_text(user_id: int) -> tuple:
    stats = get_ref_stats(user_id)
    ref_link = f"https://t.me/{BOT_USERNAME_CACHE}?start=ref_{user_id}" if BOT_USERNAME_CACHE else f"/start ref_{user_id}"
    text = (
        f"👥 <b>Реферальная программа</b>\n\n"
        f"Приглашай друзей по своей ссылке (засчитывается 1 раз даже если друг уже заходил в бот) и за <b>каждого</b> выбирай награду:\n"
        f"• <b>+{REF_REWARD_STARS} ⭐</b> на баланс\n"
        f"• <b>+{REF_REWARD_IMG} бесплатные генерации фото</b>\n"
        f"• <b>+{REF_REWARD_VOICE} бесплатная смена голоса</b>\n\n"
        f"🔗 <b>Твоя ссылка:</b>\n<code>{ref_link}</code>\n\n"
        f"📊 <b>Твоя статистика:</b>\n"
        f"• Приглашено друзей: <b>{stats['count']}</b>\n"
        f"• Доступно наград к выбору: <b>{stats['unclaimed']}</b>\n"
        f"• Получено звёзд: <b>{stats['stars_earned']} ⭐</b>\n"
        f"• Получено фото: <b>{stats['img_earned']}</b> (осталось бонусных: <b>{stats['bonus_img']}</b>)\n"
        f"• Получено смен голоса: <b>{stats['voice_earned']}</b> (осталось бонусных: <b>{stats['bonus_voice']}</b>)"
    )
    kb = ref_reward_kb(user_id, include_back=True) if stats["unclaimed"] > 0 else back_to_main_kb(user_id)
    return text, kb


# --- КОМАНДЫ ---
@dp.message(Command("start"))
async def cmd_start(message: types.Message):
    parts = (message.text or "").split()
    referred_by = 0
    if len(parts) > 1 and parts[1].startswith("ref_"):
        raw_id = parts[1].replace("ref_", "")
        if raw_id.isdigit():
            referred_by = int(raw_id)

    ref_status, is_new = ensure_user(message.from_user, referred_by=referred_by)
    clear_user_modes(message.from_user.id)

    if not is_developer(message.from_user):
        cur.execute("SELECT COUNT(*) FROM users")
        total_users = cur.fetchone()[0]
        badge = "🆕 <b>Новый пользователь</b>" if is_new else "👀 <b>Вход в бота (/start)</b>"
        await notify_admin(
            f"{badge}\n"
            f"👤 Пользователь: {get_user_display(message.from_user.id)}\n"
            f"💰 Его баланс: <b>{get_stars(message.from_user.id)} ⭐</b>\n"
            f"👥 Всего пользователей в боте: <b>{total_users}</b>"
        )

    if ref_status in ("new_ref", "existing_ref") and referred_by and referred_by != message.from_user.id:
        inviter_stats = get_ref_stats(referred_by)
        tag_note = " (новый пользователь)" if ref_status == "new_ref" else " (засчитано 1 раз по ссылке)"
        if inviter_stats["count"] > 0:
            try:
                await bot.send_message(
                    referred_by,
                    f"🎉 По твоей ссылке засчитан пользователь: {get_user_display(message.from_user.id)}!\n"
                    f"Всего приглашено: <b>{inviter_stats['count']}</b> | Доступно наград: <b>{inviter_stats['unclaimed']}</b>\n\n"
                    f"Выбери награду:",
                    reply_markup=ref_reward_kb(referred_by, include_back=True),
                    parse_mode="HTML",
                )
            except Exception:
                pass
            await notify_admin(
                f"👥 <b>Новое приглашение в боте{tag_note}!</b>\n\n"
                f"🔹 Пригласил: {get_user_display(referred_by)}\n"
                f"🔸 Пришёл: {get_user_display(message.from_user.id)}\n"
                f"📊 У пригласившего всего друзей: <b>{inviter_stats['count']}</b>\n"
                f"🌐 Всего приглашений по боту: <b>{get_total_bot_referrals()}</b>"
            )

    if not get_user_lang(message.from_user.id):
        return await message.answer(
            "🌍 Выбери язык / Choose your language / 请选择语言:",
            reply_markup=lang_select_kb(first_time=True),
        )

    stars = get_stars(message.from_user.id)
    await message.answer(
        t(message.from_user.id, "welcome", name=html.escape(message.from_user.first_name or ""), stars=stars),
        reply_markup=main_menu(message.from_user.id),
        parse_mode="HTML",
    )


@dp.message(Command("admin"))
async def cmd_admin(message: types.Message):
    ensure_user(message.from_user)
    if not is_developer(message.from_user):
        return
    clear_user_modes(message.from_user.id)
    await message.answer(build_dev_menu_text(), reply_markup=dev_menu_kb(), parse_mode="HTML")


@dp.callback_query(F.data == "dev_menu")
async def cb_dev_menu(call: types.CallbackQuery):
    if not is_developer(call.from_user):
        return await call.answer("Доступно только разработчику!", show_alert=True)
    clear_user_modes(call.from_user.id)
    try:
        await call.message.edit_text(build_dev_menu_text(), reply_markup=dev_menu_kb(), parse_mode="HTML")
    except Exception:
        await call.answer("Данные актуальны")


@dp.callback_query(F.data == "dev_give_stars")
async def cb_dev_give_stars(call: types.CallbackQuery):
    if not is_developer(call.from_user):
        return await call.answer("Доступно только разработчику!", show_alert=True)
    clear_user_modes(call.from_user.id)
    dev_give_input_users.add(call.from_user.id)
    kb = InlineKeyboardMarkup(
        inline_keyboard=[[InlineKeyboardButton(text="⬅️ Назад в меню разработчика", callback_data="dev_menu")]]
    )
    await call.message.edit_text(
        "🎁 <b>Выдача звёзд пользователю</b>\n\n"
        "Напиши в одном сообщении юзернейм и сумму через пробел, например:\n"
        "<code>@Neverlose_07 500</code>\n\n"
        "Можно также списать звёзды, указав число с минусом: <code>@Neverlose_07 -100</code>",
        reply_markup=kb,
        parse_mode="HTML",
    )


@dp.callback_query(F.data == "dev_withdraw_bot")
async def cb_dev_withdraw_bot(call: types.CallbackQuery):
    if not is_developer(call.from_user):
        return await call.answer("Доступно только разработчику!", show_alert=True)
    clear_user_modes(call.from_user.id)
    fin = get_bot_finance()
    dev_withdraw_input_users.add(call.from_user.id)
    kb = InlineKeyboardMarkup(
        inline_keyboard=[[InlineKeyboardButton(text="⬅️ Назад в меню разработчика", callback_data="dev_menu")]]
    )
    await call.message.edit_text(
        f"💸 <b>Вывод звёзд из кассы бота</b>\n\n"
        f"🏦 В кассе бота: <b>{fin['bot_balance']} ⭐</b>\n"
        f"💳 Из них реальных оплат XTR: <b>{fin['xtr_received']} ⭐</b>\n\n"
        f"Введи сумму звёзд, которую хочешь снять с кассы бота и зачислить себе на баланс аккаунта в боте "
        f"(реальные XTR выводятся через интерфейс Telegram / Fragment, так как API Telegram не переводит XTR напрямую):",
        reply_markup=kb,
        parse_mode="HTML",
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
            t(call.from_user.id, "welcome", name=html.escape(call.from_user.first_name or ""), stars=stars),
            reply_markup=main_menu(call.from_user.id),
            parse_mode="HTML",
        )
    else:
        await call.message.edit_text(
            t(call.from_user.id, "lang_saved", lang=LANG_NAMES[lang_code]),
            reply_markup=main_menu(call.from_user.id),
            parse_mode="HTML",
        )


@dp.callback_query(F.data == "settings_menu")
async def cb_settings(call: types.CallbackQuery):
    clear_user_modes(call.from_user.id)
    lang = get_user_lang(call.from_user.id) or "ru"
    await call.message.edit_text(
        t(call.from_user.id, "settings_title", lang=LANG_NAMES.get(lang, "🇷🇺 Русский")),
        reply_markup=lang_select_kb(first_time=False),
        parse_mode="HTML",
    )


@dp.message(Command("ai"))
async def cmd_ai(message: types.Message):
    ensure_user(message.from_user)
    clear_user_modes(message.from_user.id)
    ai_mode_users.add(message.from_user.id)
    await message.answer(
        t(message.from_user.id, "ai_prompt"),
        reply_markup=ai_menu_kb(message.from_user.id),
        parse_mode="HTML",
    )


@dp.message(Command("img"))
async def cmd_img(message: types.Message):
    ensure_user(message.from_user)
    clear_user_modes(message.from_user.id)
    img_mode_users.add(message.from_user.id)
    _, free_left = get_daily_quota(message.from_user.id, "img_date", "img_count", FREE_IMG_PER_DAY)
    bonus = get_bonus_count(message.from_user.id, "bonus_img")
    stars = get_stars(message.from_user.id)
    await message.answer(
        t(message.from_user.id, "img_prompt", free=free_left, total=FREE_IMG_PER_DAY, bonus=bonus, price=IMG_PRICE_STARS, stars=stars),
        reply_markup=img_menu_kb(message.from_user.id),
        parse_mode="HTML",
    )


@dp.message(Command("voice"))
async def cmd_voice(message: types.Message):
    ensure_user(message.from_user)
    clear_user_modes(message.from_user.id)
    voice_mode_users.add(message.from_user.id)
    _, free_left = get_daily_quota(message.from_user.id, "voice_date", "voice_count", FREE_VOICE_PER_DAY)
    bonus = get_bonus_count(message.from_user.id, "bonus_voice")
    stars = get_stars(message.from_user.id)
    await message.answer(
        t(message.from_user.id, "voice_prompt", free=free_left, total=FREE_VOICE_PER_DAY, bonus=bonus, price=VOICE_PRICE_STARS, stars=stars),
        reply_markup=back_to_main_kb(message.from_user.id),
        parse_mode="HTML",
    )


@dp.message(Command("wallet"))
async def cmd_wallet(message: types.Message):
    ensure_user(message.from_user)
    clear_user_modes(message.from_user.id)
    stars = get_stars(message.from_user.id)
    await message.answer(
        f"⭐ <b>Кошелёк (только Telegram Stars)</b>\n\n"
        f"💰 Твой баланс: <b>{stars} ⭐</b>\n"
        f"📥 Пополнение: только звёздами\n"
        f"📤 Вывод: только звёздами от <b>{MIN_WITHDRAW_STARS} ⭐</b>",
        reply_markup=wallet_menu_kb(message.from_user.id),
        parse_mode="HTML",
    )


@dp.message(Command("ref"))
async def cmd_ref(message: types.Message):
    ensure_user(message.from_user)
    clear_user_modes(message.from_user.id)
    text, kb = build_ref_menu_text(message.from_user.id)
    await message.answer(text, reply_markup=kb, parse_mode="HTML")


@dp.message(Command("games"))
async def cmd_games(message: types.Message):
    ensure_user(message.from_user)
    clear_user_modes(message.from_user.id)
    stars = get_stars(message.from_user.id)
    bet = user_bets.get(message.from_user.id, 10)
    await message.answer(
        f"🎮 <b>Мини-игры на звёзды</b>\nБаланс: <b>{stars} ⭐</b> | Ставка: <b>{bet} ⭐</b>\n\n"
        f"Выбери ставку (или задай свою от {MIN_BET_STARS} ⭐) и запускай игру:",
        reply_markup=games_menu(message.from_user.id),
        parse_mode="HTML",
    )


@dp.message(Command("balance"))
async def cmd_balance(message: types.Message):
    ensure_user(message.from_user)
    clear_user_modes(message.from_user.id)
    stars, played, total_won = get_user_stats(message.from_user.id)
    _, img_free = get_daily_quota(message.from_user.id, "img_date", "img_count", FREE_IMG_PER_DAY)
    _, voice_free = get_daily_quota(message.from_user.id, "voice_date", "voice_count", FREE_VOICE_PER_DAY)
    rstat = get_ref_stats(message.from_user.id)
    kb = InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="⭐ Кошелёк и вывод", callback_data="wallet_menu")],
            [InlineKeyboardButton(text="👥 Пригласить друзей", callback_data="ref_menu")],
            [InlineKeyboardButton(text=t(message.from_user.id, "btn_back"), callback_data="back_main")],
        ]
    )
    await message.answer(
        f"👤 <b>Профиль</b>\n\n"
        f"🆔 ID: <code>{message.from_user.id}</code>\n"
        f"💰 Баланс: <b>{stars} ⭐</b>\n"
        f"🎨 Фото сегодня: <b>{img_free}/{FREE_IMG_PER_DAY}</b> (+бонус: <b>{rstat['bonus_img']}</b>)\n"
        f"🎙 Смен голоса сегодня: <b>{voice_free}/{FREE_VOICE_PER_DAY}</b> (+бонус: <b>{rstat['bonus_voice']}</b>)\n"
        f"👥 Приглашено друзей: <b>{rstat['count']}</b>\n"
        f"🎲 Игр: <b>{played}</b> | Выиграно: <b>{total_won} ⭐</b>",
        reply_markup=kb,
        parse_mode="HTML",
    )


@dp.message(Command("help"))
async def cmd_help(message: types.Message):
    ensure_user(message.from_user)
    clear_user_modes(message.from_user.id)
    await message.answer(
        "ℹ️ <b>Возможности НейроКента:</b>\n\n"
        "• <b>🤖 Нейросеть</b> — чат, решение заданий по фото, работа с файлами и создание Word/Excel.\n"
        f"• <b>🎨 Создать / Изменить фото</b> — генерация и редактирование фото без водяных знаков ({FREE_IMG_PER_DAY} бесплатно/день, далее <b>{IMG_PRICE_STARS} ⭐</b>).\n"
        f"• <b>🎙 Смена голоса</b> — 8 голосов (Певец, Женский, Диктор, Демон и др.), {FREE_VOICE_PER_DAY} бесплатно/день, далее <b>{VOICE_PRICE_STARS} ⭐</b>.\n"
        f"• <b>👥 Пригласить</b> — за 1 друга на выбор +{REF_REWARD_STARS} ⭐, +{REF_REWARD_IMG} фото или +{REF_REWARD_VOICE} смена голоса.\n"
        f"• <b>⭐ Кошелёк</b> — пополнение и вывод только звёздами (вывод от <b>{MIN_WITHDRAW_STARS} ⭐</b>).\n"
        f"• <b>🎮 Мини-игры</b> — интерактивные Мины 4×4, Монетка, Кубик и Слоты (ставка от <b>{MIN_BET_STARS} ⭐</b>).",
        reply_markup=back_to_main_kb(message.from_user.id),
        parse_mode="HTML",
    )


# --- НАВИГАЦИЯ И РЕФЕРАЛКА ---
@dp.callback_query(F.data == "back_main")
async def cb_back(call: types.CallbackQuery):
    clear_user_modes(call.from_user.id)
    stars = get_stars(call.from_user.id)
    await call.message.edit_text(
        t(call.from_user.id, "main_menu", stars=stars),
        reply_markup=main_menu(call.from_user.id),
        parse_mode="HTML",
    )


@dp.callback_query(F.data == "ref_menu")
async def cb_ref_menu(call: types.CallbackQuery):
    clear_user_modes(call.from_user.id)
    text, kb = build_ref_menu_text(call.from_user.id)
    await call.message.edit_text(text, reply_markup=kb, parse_mode="HTML")


@dp.callback_query(F.data.startswith("ref_claim_"))
async def cb_ref_claim(call: types.CallbackQuery):
    user_id = call.from_user.id
    choice = call.data.replace("ref_claim_", "")
    stats = get_ref_stats(user_id)
    if stats["unclaimed"] <= 0:
        return await call.answer("Нет доступных наград. Пригласи друзей по своей ссылке!", show_alert=True)

    cur.execute("UPDATE users SET ref_unclaimed = ref_unclaimed - 1 WHERE user_id = ? AND ref_unclaimed > 0", (user_id,))
    if choice == "stars":
        update_stars(user_id, REF_REWARD_STARS)
        cur.execute("UPDATE users SET ref_stars_earned = COALESCE(ref_stars_earned, 0) + ? WHERE user_id = ?", (REF_REWARD_STARS, user_id))
        reward_label = f"+{REF_REWARD_STARS} ⭐"
    elif choice == "img":
        update_bonus_count(user_id, "bonus_img", REF_REWARD_IMG)
        cur.execute("UPDATE users SET ref_img_earned = COALESCE(ref_img_earned, 0) + ? WHERE user_id = ?", (REF_REWARD_IMG, user_id))
        reward_label = f"+{REF_REWARD_IMG} генерации фото"
    elif choice == "voice":
        update_bonus_count(user_id, "bonus_voice", REF_REWARD_VOICE)
        cur.execute("UPDATE users SET ref_voice_earned = COALESCE(ref_voice_earned, 0) + ? WHERE user_id = ?", (REF_REWARD_VOICE, user_id))
        reward_label = f"+{REF_REWARD_VOICE} смена голоса"
    else:
        return await call.answer()
    conn.commit()

    updated = get_ref_stats(user_id)
    await call.answer(f"Награда получена: {reward_label}!", show_alert=True)
    text, kb = build_ref_menu_text(user_id)
    await call.message.edit_text(text, reply_markup=kb, parse_mode="HTML")

    await notify_admin(
        f"🎁 <b>Забрана награда за приглашение</b>\n\n"
        f"👤 Пользователь: {get_user_display(user_id)}\n"
        f"🏆 Выбрал: <b>{reward_label}</b>\n"
        f"📊 Его итоги: приглашено <b>{updated['count']}</b> | "
        f"получено: <b>{updated['stars_earned']} ⭐</b>, <b>{updated['img_earned']} фото</b>, <b>{updated['voice_earned']} голос</b>"
    )


@dp.callback_query(F.data == "profile")
async def cb_profile(call: types.CallbackQuery):
    stars, played, total_won = get_user_stats(call.from_user.id)
    _, img_free = get_daily_quota(call.from_user.id, "img_date", "img_count", FREE_IMG_PER_DAY)
    _, voice_free = get_daily_quota(call.from_user.id, "voice_date", "voice_count", FREE_VOICE_PER_DAY)
    rstat = get_ref_stats(call.from_user.id)
    kb = InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="⭐ Кошелёк и вывод", callback_data="wallet_menu")],
            [InlineKeyboardButton(text="👥 Пригласить друзей", callback_data="ref_menu")],
            [InlineKeyboardButton(text=t(call.from_user.id, "btn_back"), callback_data="back_main")],
        ]
    )
    await call.message.edit_text(
        f"👤 <b>Профиль</b>\n\n"
        f"🆔 ID: <code>{call.from_user.id}</code>\n"
        f"💰 Баланс: <b>{stars} ⭐</b>\n"
        f"🎨 Фото сегодня: <b>{img_free}/{FREE_IMG_PER_DAY}</b> (+бонус: <b>{rstat['bonus_img']}</b>)\n"
        f"🎙 Смен голоса сегодня: <b>{voice_free}/{FREE_VOICE_PER_DAY}</b> (+бонус: <b>{rstat['bonus_voice']}</b>)\n"
        f"👥 Приглашено друзей: <b>{rstat['count']}</b>\n"
        f"🎲 Игр: <b>{played}</b> | Выиграно: <b>{total_won} ⭐</b>",
        reply_markup=kb,
        parse_mode="HTML",
    )


@dp.callback_query(F.data == "help_menu")
async def cb_help(call: types.CallbackQuery):
    await call.message.edit_text(
        "ℹ️ <b>Возможности НейроКента:</b>\n\n"
        "• <b>🤖 Нейросеть</b> — чат, решение заданий по фото, работа с файлами и создание Word/Excel.\n"
        f"• <b>🎨 Создать / Изменить фото</b> — генерация и редактирование фото без водяных знаков ({FREE_IMG_PER_DAY} бесплатно/день, далее <b>{IMG_PRICE_STARS} ⭐</b>).\n"
        f"• <b>🎙 Смена голоса</b> — 8 голосов (Певец, Женский, Диктор, Демон и др.), {FREE_VOICE_PER_DAY} бесплатно/день, далее <b>{VOICE_PRICE_STARS} ⭐</b>.\n"
        f"• <b>👥 Пригласить</b> — за 1 друга на выбор +{REF_REWARD_STARS} ⭐, +{REF_REWARD_IMG} фото или +{REF_REWARD_VOICE} смена голоса.\n"
        f"• <b>⭐ Кошелёк</b> — пополнение и вывод только звёздами (вывод от <b>{MIN_WITHDRAW_STARS} ⭐</b>).\n"
        f"• <b>🎮 Мини-игры</b> — интерактивные Мины 4×4, Монетка, Кубик и Слоты (ставка от <b>{MIN_BET_STARS} ⭐</b>).",
        reply_markup=back_to_main_kb(call.from_user.id),
        parse_mode="HTML",
    )


# --- КОШЕЛЁК И ВЫВОД ТОЛЬКО ЗВЁЗДАМИ (ОТ 200 ⭐) ---
@dp.callback_query(F.data == "wallet_menu")
async def cb_wallet_menu(call: types.CallbackQuery):
    clear_user_modes(call.from_user.id)
    stars = get_stars(call.from_user.id)
    await call.message.edit_text(
        f"⭐ <b>Кошелёк (только Telegram Stars)</b>\n\n"
        f"💰 Твой баланс: <b>{stars} ⭐</b>\n"
        f"📥 Пополнение: только звёздами\n"
        f"📤 Вывод: только звёздами от <b>{MIN_WITHDRAW_STARS} ⭐</b>",
        reply_markup=wallet_menu_kb(call.from_user.id),
        parse_mode="HTML",
    )


@dp.callback_query(F.data == "wallet_withdraw")
async def cb_wallet_withdraw(call: types.CallbackQuery):
    clear_user_modes(call.from_user.id)
    stars = get_stars(call.from_user.id)
    if stars < MIN_WITHDRAW_STARS:
        return await call.answer(
            f"Минимум для вывода — {MIN_WITHDRAW_STARS} ⭐ (у тебя {stars} ⭐).",
            show_alert=True,
        )
    withdraw_input_users.add(call.from_user.id)
    await call.message.edit_text(
        f"📤 <b>Заявка на вывод звёзд</b>\n\n"
        f"Вывод осуществляется <b>только в Telegram Stars</b> на твой аккаунт.\n"
        f"Доступно: <b>{stars} ⭐</b>\n\n"
        f"Введи количество звёзд для вывода (целое число от <b>{MIN_WITHDRAW_STARS}</b> до <b>{stars}</b>):",
        reply_markup=back_to_main_kb(call.from_user.id),
        parse_mode="HTML",
    )


@dp.callback_query(F.data.startswith("wd_approve_") | F.data.startswith("wd_reject_"))
async def cb_admin_withdraw_action(call: types.CallbackQuery):
    if not is_developer(call.from_user):
        return await call.answer("Нет доступа", show_alert=True)

    parts = call.data.split("_")
    action = parts[1]
    wd_id = int(parts[2])

    cur.execute("SELECT user_id, amount, status FROM withdrawals WHERE id = ?", (wd_id,))
    row = cur.fetchone()
    if not row:
        return await call.answer("Заявка не найдена.", show_alert=True)
    target_user_id, amount, status = row
    if status != "pending":
        return await call.answer(f"Заявка #{wd_id} уже обработана ({status}).", show_alert=True)

    if action == "approve":
        cur.execute("UPDATE withdrawals SET status = 'approved' WHERE id = ?", (wd_id,))
        conn.commit()
        await call.message.edit_text(call.message.html_text + "\n\n✅ <b>Статус: ВЫПЛАЧЕНО</b>", parse_mode="HTML")
        try:
            await bot.send_message(
                target_user_id,
                f"✅ Твоя заявка на вывод <b>#{wd_id}</b> (<b>{amount} ⭐</b>) выполнена!",
                parse_mode="HTML",
            )
        except Exception:
            pass
    else:
        cur.execute("UPDATE withdrawals SET status = 'rejected' WHERE id = ?", (wd_id,))
        conn.commit()
        update_stars(target_user_id, amount)
        await call.message.edit_text(call.message.html_text + "\n\n❌ <b>Статус: ОТКЛОНЕНО (звёзды возвращены)</b>", parse_mode="HTML")
        try:
            await bot.send_message(
                target_user_id,
                f"❌ Заявка на вывод <b>#{wd_id}</b> (<b>{amount} ⭐</b>) отклонена. Звёзды возвращены на твой баланс.",
                parse_mode="HTML",
            )
        except Exception:
            pass


# --- ИНТЕРАКТИВНЫЕ МИНИ-ИГРЫ (СВОЯ СТАВКА ОТ 3 ⭐ + УЧЁТ В КАССЕ БОТА) ---
@dp.callback_query(F.data == "games_menu")
async def cb_games(call: types.CallbackQuery):
    clear_user_modes(call.from_user.id)
    stars = get_stars(call.from_user.id)
    bet = user_bets.get(call.from_user.id, 10)
    await call.message.edit_text(
        f"🎮 <b>Мини-игры на звёзды</b>\nБаланс: <b>{stars} ⭐</b> | Ставка: <b>{bet} ⭐</b>\n\n"
        f"Выбери ставку (или задай свою от {MIN_BET_STARS} ⭐) и запускай игру:",
        reply_markup=games_menu(call.from_user.id),
        parse_mode="HTML",
    )


@dp.callback_query(F.data == "bet_custom")
async def cb_bet_custom(call: types.CallbackQuery):
    clear_user_modes(call.from_user.id)
    stars = get_stars(call.from_user.id)
    if stars < MIN_BET_STARS:
        return await call.answer(f"Минимальная ставка — {MIN_BET_STARS} ⭐ (у тебя {stars} ⭐).", show_alert=True)
    custom_bet_input_users.add(call.from_user.id)
    kb = InlineKeyboardMarkup(
        inline_keyboard=[[InlineKeyboardButton(text="⬅️ Назад к играм", callback_data="games_menu")]]
    )
    await call.message.edit_text(
        f"✏️ <b>Своя ставка</b>\n\n"
        f"Твой баланс: <b>{stars} ⭐</b>\n"
        f"Напиши числом, сколько звёзд хочешь ставить (от <b>{MIN_BET_STARS}</b> до <b>{stars}</b>):",
        reply_markup=kb,
        parse_mode="HTML",
    )


@dp.callback_query(F.data.startswith("bet_"))
async def cb_set_bet(call: types.CallbackQuery):
    raw_val = call.data.split("_")[1]
    if not raw_val.isdigit():
        return await call.answer()
    bet = int(raw_val)
    if user_bets.get(call.from_user.id, 10) == bet:
        return await call.answer()
    if bet in BET_OPTIONS:
        user_bets[call.from_user.id] = bet
    await cb_games(call)


def check_balance(user_id: int) -> tuple:
    bet = max(MIN_BET_STARS, user_bets.get(user_id, 10))
    stars = get_stars(user_id)
    return (stars >= bet), bet, stars


# 1) МИНЫ (Интерактивное поле 4x4, 3 мины)
def render_mines_board(session: dict, reveal_all: bool = False, hit_idx: int = -1) -> InlineKeyboardMarkup:
    rows = []
    mines = session["mines"]
    opened = session["opened"]
    for r in range(4):
        row_btns = []
        for c in range(4):
            idx = r * 4 + c
            if idx in opened:
                row_btns.append(InlineKeyboardButton(text="💎", callback_data="mine_noop"))
            elif reveal_all:
                if idx == hit_idx:
                    row_btns.append(InlineKeyboardButton(text="💥", callback_data="mine_noop"))
                elif idx in mines:
                    row_btns.append(InlineKeyboardButton(text="💣", callback_data="mine_noop"))
                else:
                    row_btns.append(InlineKeyboardButton(text="▫️", callback_data="mine_noop"))
            else:
                row_btns.append(InlineKeyboardButton(text="⬜", callback_data=f"mine_open_{idx}"))
        rows.append(row_btns)

    bet = session["bet"]
    safe_cnt = len(opened)
    if not reveal_all:
        if safe_cnt > 0:
            mult = MINES_MULTS[min(safe_cnt - 1, len(MINES_MULTS) - 1)]
            win_now = int(bet * mult)
            rows.append([InlineKeyboardButton(text=f"💰 Забрать {win_now} ⭐ (x{mult:.2f})", callback_data="mine_cashout")])
        else:
            rows.append([InlineKeyboardButton(text="👆 Нажми на любую клетку поля", callback_data="mine_noop")])
    else:
        rows.append([
            InlineKeyboardButton(text=f"🔄 Новое поле ({bet} ⭐)", callback_data="play_mines"),
            InlineKeyboardButton(text="⬅️ К играм", callback_data="games_menu"),
        ])
    return InlineKeyboardMarkup(inline_keyboard=rows)


@dp.callback_query(F.data == "mine_noop")
async def cb_mine_noop(call: types.CallbackQuery):
    await call.answer()


@dp.callback_query(F.data == "play_mines")
async def play_mines(call: types.CallbackQuery):
    user_id = call.from_user.id
    ok, bet, _ = check_balance(user_id)
    if not ok:
        return await call.answer("Недостаточно звёзд для этой ставки!", show_alert=True)

    update_stars(user_id, -bet)
    mines = set(random.sample(range(16), 3))
    session = {"bet": bet, "mines": mines, "opened": set(), "active": True}
    mines_sessions[user_id] = session

    await call.message.edit_text(
        f"💣 <b>Мины 4×4</b> | Ставка: <b>{bet} ⭐</b>\n"
        f"На поле спрятаны <b>3 мины</b> и <b>13 алмазов</b>.\n"
        f"Открывай клетки по одной и забирай выигрыш в любой момент!",
        reply_markup=render_mines_board(session),
        parse_mode="HTML",
    )


@dp.callback_query(F.data.startswith("mine_open_"))
async def cb_mine_open(call: types.CallbackQuery):
    user_id = call.from_user.id
    session = mines_sessions.get(user_id)
    if not session or not session.get("active"):
        return await call.answer("Эта игра уже завершена. Начни новую!", show_alert=True)

    idx = int(call.data.split("_")[2])
    if idx in session["opened"]:
        return await call.answer()

    bet = session["bet"]
    if idx in session["mines"]:
        session["active"] = False
        bal = get_stars(user_id)
        record_game_stats(user_id, 0)
        add_bot_finance(delta_balance=bet, delta_games=bet)
        return await call.message.edit_text(
            f"💥 <b>БУМ! Ты попал на мину!</b>\n"
            f"Проигрыш: <b>-{bet} ⭐</b> | Баланс: <b>{bal} ⭐</b>",
            reply_markup=render_mines_board(session, reveal_all=True, hit_idx=idx),
            parse_mode="HTML",
        )

    session["opened"].add(idx)
    safe_cnt = len(session["opened"])
    mult = MINES_MULTS[min(safe_cnt - 1, len(MINES_MULTS) - 1)]
    win_now = int(bet * mult)

    if safe_cnt >= 13:
        session["active"] = False
        bal = update_stars(user_id, win_now)
        record_game_stats(user_id, win_now)
        return await call.message.edit_text(
            f"🏆 <b>ВСЕ АЛМАЗЫ ОТКРЫТЫ!</b>\n"
            f"Выигрыш: <b>+{win_now} ⭐</b> (x{mult:.2f}) | Баланс: <b>{bal} ⭐</b>",
            reply_markup=render_mines_board(session, reveal_all=True),
            parse_mode="HTML",
        )

    next_mult = MINES_MULTS[min(safe_cnt, len(MINES_MULTS) - 1)]
    await call.message.edit_text(
        f"💎 <b>Чисто! Открыто алмазов: {safe_cnt}/13</b>\n"
        f"Текущий множитель: <b>x{mult:.2f}</b> (сейчас: <b>{win_now} ⭐</b>)\n"
        f"Следующая клетка: <b>x{next_mult:.2f}</b>",
        reply_markup=render_mines_board(session),
        parse_mode="HTML",
    )


@dp.callback_query(F.data == "mine_cashout")
async def cb_mine_cashout(call: types.CallbackQuery):
    user_id = call.from_user.id
    session = mines_sessions.get(user_id)
    if not session or not session.get("active") or not session["opened"]:
        return await call.answer("Сначала открой хотя бы одну клетку!", show_alert=True)

    session["active"] = False
    bet = session["bet"]
    safe_cnt = len(session["opened"])
    mult = MINES_MULTS[min(safe_cnt - 1, len(MINES_MULTS) - 1)]
    win_now = int(bet * mult)
    bal = update_stars(user_id, win_now)
    record_game_stats(user_id, win_now)

    await call.message.edit_text(
        f"💰 <b>Выигрыш забран!</b>\n"
        f"Открыто алмазов: <b>{safe_cnt}</b> | Множитель: <b>x{mult:.2f}</b>\n"
        f"Зачислено: <b>+{win_now} ⭐</b> | Баланс: <b>{bal} ⭐</b>",
        reply_markup=render_mines_board(session, reveal_all=True),
        parse_mode="HTML",
    )


# 2) МОНЕТКА (Выбор стороны + анимация броска)
@dp.callback_query(F.data == "play_coin")
async def play_coin_menu(call: types.CallbackQuery):
    bet = user_bets.get(call.from_user.id, 10)
    stars = get_stars(call.from_user.id)
    kb = InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(text="🦅 Орёл (x1.85)", callback_data="coin_pick_heads"),
                InlineKeyboardButton(text="🪙 Решка (x1.85)", callback_data="coin_pick_tails"),
            ],
            [InlineKeyboardButton(text="⬅️ К играм", callback_data="games_menu")],
        ]
    )
    await call.message.edit_text(
        f"🪙 <b>Монетка (x1.85)</b>\n"
        f"Ставка: <b>{bet} ⭐</b> | Баланс: <b>{stars} ⭐</b>\n\n"
        f"Выбери сторону, на которую ставишь:",
        reply_markup=kb,
        parse_mode="HTML",
    )


@dp.callback_query(F.data.startswith("coin_pick_"))
async def cb_coin_flip(call: types.CallbackQuery):
    user_id = call.from_user.id
    ok, bet, _ = check_balance(user_id)
    if not ok:
        return await call.answer("Недостаточно звёзд для этой ставки!", show_alert=True)

    pick = call.data.replace("coin_pick_", "")
    pick_label = "🦅 Орёл" if pick == "heads" else "🪙 Решка"
    update_stars(user_id, -bet)

    await call.message.edit_text(
        f"🪙 Ставка <b>{bet} ⭐</b> на <b>{pick_label}</b>\n\n💫 Подбрасываем монетку...",
        parse_mode="HTML",
    )
    await asyncio.sleep(0.6)
    await call.message.edit_text(
        f"🪙 Ставка <b>{bet} ⭐</b> на <b>{pick_label}</b>\n\n🔄 Монетка крутится в воздухе...",
        parse_mode="HTML",
    )
    await asyncio.sleep(0.6)

    result = random.choice(["heads", "tails"])
    res_label = "🦅 Орёл" if result == "heads" else "🪙 Решка"
    if result == pick:
        win = int(bet * 1.85)
        bal = update_stars(user_id, win)
        record_game_stats(user_id, win)
        outcome = f"🎉 Выпало: <b>{res_label}</b>!\nПобеда: <b>+{win} ⭐</b> | Баланс: <b>{bal} ⭐</b>"
    else:
        bal = get_stars(user_id)
        record_game_stats(user_id, 0)
        add_bot_finance(delta_balance=bet, delta_games=bet)
        outcome = f"😔 Выпало: <b>{res_label}</b>.\nПроигрыш: <b>-{bet} ⭐</b> | Баланс: <b>{bal} ⭐</b>"

    kb = InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(text=f"🦅 Орёл ({bet} ⭐)", callback_data="coin_pick_heads"),
                InlineKeyboardButton(text=f"🪙 Решка ({bet} ⭐)", callback_data="coin_pick_tails"),
            ],
            [InlineKeyboardButton(text="⬅️ К играм", callback_data="games_menu")],
        ]
    )
    await call.message.edit_text(
        f"🪙 <b>Результат броска</b> (твой выбор: {pick_label})\n\n{outcome}",
        reply_markup=kb,
        parse_mode="HTML",
    )


# 3) КУБИК (Выбор диапазона или точного числа + 3D анимация Telegram)
def dice_choice_kb(bet: int) -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(text="⬆️ Больше 4–6 (x1.85)", callback_data="dice_pick_high"),
                InlineKeyboardButton(text="⬇️ Меньше 1–3 (x1.85)", callback_data="dice_pick_low"),
            ],
            [
                InlineKeyboardButton(text="1️⃣ x4.5", callback_data="dice_pick_1"),
                InlineKeyboardButton(text="2️⃣ x4.5", callback_data="dice_pick_2"),
                InlineKeyboardButton(text="3️⃣ x4.5", callback_data="dice_pick_3"),
            ],
            [
                InlineKeyboardButton(text="4️⃣ x4.5", callback_data="dice_pick_4"),
                InlineKeyboardButton(text="5️⃣ x4.5", callback_data="dice_pick_5"),
                InlineKeyboardButton(text="6️⃣ x4.5", callback_data="dice_pick_6"),
            ],
            [InlineKeyboardButton(text="⬅️ К играм", callback_data="games_menu")],
        ]
    )


@dp.callback_query(F.data == "play_dice")
async def play_dice_menu(call: types.CallbackQuery):
    bet = user_bets.get(call.from_user.id, 10)
    stars = get_stars(call.from_user.id)
    await call.message.edit_text(
        f"🎲 <b>Кубик</b> | Ставка: <b>{bet} ⭐</b> | Баланс: <b>{stars} ⭐</b>\n\n"
        f"Выбери исход перед броском:\n"
        f"• <b>4–6</b> или <b>1–3</b> → <b>x1.85</b>\n"
        f"• <b>Точное число (1–6)</b> → <b>x4.50</b>",
        reply_markup=dice_choice_kb(bet),
        parse_mode="HTML",
    )


@dp.callback_query(F.data.startswith("dice_pick_"))
async def cb_dice_roll(call: types.CallbackQuery):
    user_id = call.from_user.id
    ok, bet, _ = check_balance(user_id)
    if not ok:
        return await call.answer("Недостаточно звёзд для этой ставки!", show_alert=True)

    pick = call.data.replace("dice_pick_", "")
    update_stars(user_id, -bet)
    await call.answer("Бросаем кубик...")

    dice_msg = await call.message.answer_dice(emoji="🎲")
    await asyncio.sleep(3.0)
    val = dice_msg.dice.value

    if pick == "high":
        pick_label = "Больше (4–6)"
        won = val >= 4
        mult = 1.85
    elif pick == "low":
        pick_label = "Меньше (1–3)"
        won = val <= 3
        mult = 1.85
    else:
        target = int(pick)
        pick_label = f"Точное число {target}"
        won = val == target
        mult = 4.5

    if won:
        win = int(bet * mult)
        bal = update_stars(user_id, win)
        record_game_stats(user_id, win)
        text = (
            f"🎲 Выпало: <b>{val}</b> (ставка: {pick_label})\n"
            f"🎉 Победа: <b>+{win} ⭐</b> (x{mult}) | Баланс: <b>{bal} ⭐</b>"
        )
    else:
        bal = get_stars(user_id)
        record_game_stats(user_id, 0)
        add_bot_finance(delta_balance=bet, delta_games=bet)
        text = (
            f"🎲 Выпало: <b>{val}</b> (ставка: {pick_label})\n"
            f"😔 Проигрыш: <b>-{bet} ⭐</b> | Баланс: <b>{bal} ⭐</b>"
        )

    await call.message.answer(text, reply_markup=dice_choice_kb(bet), parse_mode="HTML")


# 4) СЛОТЫ (Рычаг + реальная анимация 3 барабанов Telegram 🎰)
@dp.callback_query(F.data == "play_slots")
async def play_slots_menu(call: types.CallbackQuery):
    bet = user_bets.get(call.from_user.id, 10)
    stars = get_stars(call.from_user.id)
    kb = InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text=f"🕹 Дёрнуть рычаг ({bet} ⭐)", callback_data="slots_spin")],
            [InlineKeyboardButton(text="⬅️ К играм", callback_data="games_menu")],
        ]
    )
    await call.message.edit_text(
        f"🎰 <b>Слот-машина</b> | Ставка: <b>{bet} ⭐</b> | Баланс: <b>{stars} ⭐</b>\n\n"
        f"• <b>7️⃣ 7️⃣ 7️⃣</b> — Джекпот <b>x5</b>\n"
        f"• <b>3 одинаковых символа</b> — <b>x3</b>\n"
        f"• <b>2 одинаковых символа</b> — <b>x1.4</b>",
        reply_markup=kb,
        parse_mode="HTML",
    )


@dp.callback_query(F.data == "slots_spin")
async def cb_slots_spin(call: types.CallbackQuery):
    user_id = call.from_user.id
    ok, bet, _ = check_balance(user_id)
    if not ok:
        return await call.answer("Недостаточно звёзд для этой ставки!", show_alert=True)

    update_stars(user_id, -bet)
    await call.answer("Крутим барабаны...")

    slot_msg = await call.message.answer_dice(emoji="🎰")
    await asyncio.sleep(2.2)
    val = slot_msg.dice.value

    r1 = (val - 1) & 3
    r2 = ((val - 1) >> 2) & 3
    r3 = ((val - 1) >> 4) & 3
    reels_str = f"{SLOT_SYMBOLS[r1]} | {SLOT_SYMBOLS[r2]} | {SLOT_SYMBOLS[r3]}"

    if val == 64:
        win = bet * 5
        bal = update_stars(user_id, win)
        record_game_stats(user_id, win)
        text = f"🎰 [ {reels_str} ] — <b>ДЖЕКПОТ 777!</b>\nВыигрыш: <b>+{win} ⭐</b> (x5) | Баланс: <b>{bal} ⭐</b>"
    elif r1 == r2 == r3:
        win = bet * 3
        bal = update_stars(user_id, win)
        record_game_stats(user_id, win)
        text = f"🎰 [ {reels_str} ] — <b>ТРИ В РЯД!</b>\nВыигрыш: <b>+{win} ⭐</b> (x3) | Баланс: <b>{bal} ⭐</b>"
    elif r1 == r2 or r2 == r3 or r1 == r3:
        win = int(bet * 1.4)
        bal = update_stars(user_id, win)
        record_game_stats(user_id, win)
        text = f"🎰 [ {reels_str} ] — <b>ДВА СОВПАДЕНИЯ!</b>\nВыигрыш: <b>+{win} ⭐</b> (x1.4) | Баланс: <b>{bal} ⭐</b>"
    else:
        bal = get_stars(user_id)
        record_game_stats(user_id, 0)
        add_bot_finance(delta_balance=bet, delta_games=bet)
        text = f"🎰 [ {reels_str} ] — мимо.\nПроигрыш: <b>-{bet} ⭐</b> | Баланс: <b>{bal} ⭐</b>"

    kb = InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text=f"🕹 Крутить ещё ({bet} ⭐)", callback_data="slots_spin")],
            [InlineKeyboardButton(text="⬅️ К играм", callback_data="games_menu")],
        ]
    )
    await call.message.answer(text, reply_markup=kb, parse_mode="HTML")


# --- ПОПОЛНЕНИЕ TELEGRAM STARS (ДОБАВЛЕНЫ 10 И 20 ⭐) ---
@dp.callback_query(F.data == "buy_stars")
async def cb_buy_stars(call: types.CallbackQuery):
    kb = InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text=f"{amt} ⭐", callback_data=f"direct_{amt}") for amt in TOPUP_OPTIONS[:3]],
            [InlineKeyboardButton(text=f"{amt} ⭐", callback_data=f"direct_{amt}") for amt in TOPUP_OPTIONS[3:6]],
            [InlineKeyboardButton(text=f"{amt} ⭐", callback_data=f"direct_{amt}") for amt in TOPUP_OPTIONS[6:]],
            [InlineKeyboardButton(text=t(call.from_user.id, "btn_back"), callback_data="back_main")],
        ]
    )
    await call.message.edit_text("⭐ Выбери пакет Telegram Stars для пополнения:", reply_markup=kb)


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
    add_bot_finance(delta_balance=amount, delta_xtr=amount)
    fin = get_bot_finance()

    await notify_admin(
        f"💳 <b>Новое пополнение Telegram Stars!</b>\n"
        f"👤 Пользователь: {get_user_display(message.from_user.id)}\n"
        f"💰 Сумма: <b>+{amount} ⭐</b>\n"
        f"🏦 Общий баланс бота: <b>{fin['bot_balance']} ⭐</b>"
    )
    await message.answer(
        f"✅ Оплата прошла успешно! Начислено <b>+{amount} ⭐</b>.\nБаланс: <b>{bal} ⭐</b>",
        reply_markup=main_menu(message.from_user.id),
        parse_mode="HTML",
    )


# --- РЕЖИМЫ ИИ, КАРТИНОК И ГОЛОСА ---
@dp.callback_query(F.data == "ai_start")
async def cb_ai_start(call: types.CallbackQuery):
    clear_user_modes(call.from_user.id)
    ai_mode_users.add(call.from_user.id)
    await call.message.edit_text(
        t(call.from_user.id, "ai_prompt"),
        reply_markup=ai_menu_kb(call.from_user.id),
        parse_mode="HTML",
    )


@dp.callback_query(F.data == "img_start")
async def cb_img_start(call: types.CallbackQuery):
    clear_user_modes(call.from_user.id)
    img_mode_users.add(call.from_user.id)
    _, free_left = get_daily_quota(call.from_user.id, "img_date", "img_count", FREE_IMG_PER_DAY)
    bonus = get_bonus_count(call.from_user.id, "bonus_img")
    stars = get_stars(call.from_user.id)
    await call.message.edit_text(
        t(call.from_user.id, "img_prompt", free=free_left, total=FREE_IMG_PER_DAY, bonus=bonus, price=IMG_PRICE_STARS, stars=stars),
        reply_markup=img_menu_kb(call.from_user.id),
        parse_mode="HTML",
    )


@dp.callback_query(F.data == "voice_start")
async def cb_voice_start(call: types.CallbackQuery):
    clear_user_modes(call.from_user.id)
    voice_mode_users.add(call.from_user.id)
    _, free_left = get_daily_quota(call.from_user.id, "voice_date", "voice_count", FREE_VOICE_PER_DAY)
    bonus = get_bonus_count(call.from_user.id, "bonus_voice")
    stars = get_stars(call.from_user.id)
    await call.message.edit_text(
        t(call.from_user.id, "voice_prompt", free=free_left, total=FREE_VOICE_PER_DAY, bonus=bonus, price=VOICE_PRICE_STARS, stars=stars),
        reply_markup=back_to_main_kb(call.from_user.id),
        parse_mode="HTML",
    )


@dp.callback_query(F.data == "ai_clear")
async def cb_ai_clear(call: types.CallbackQuery):
    chat_histories.pop(call.from_user.id, None)
    await call.answer("История диалога очищена!", show_alert=False)


# --- СМЕНА ГОЛОСА (ГОЛОСОВОЕ / АУДИО / ТЕКСТ / ФАЙЛ) ---
def voice_price_label(user_id: int) -> str:
    _, free_left = get_daily_quota(user_id, "voice_date", "voice_count", FREE_VOICE_PER_DAY)
    bonus = get_bonus_count(user_id, "bonus_voice")
    if free_left > 0:
        return f"бесплатно (сегодня {free_left}/{FREE_VOICE_PER_DAY})"
    if bonus > 0:
        return f"бесплатно (бонус за друзей: {bonus})"
    return f"{VOICE_PRICE_STARS} ⭐"


@dp.message(F.voice | F.audio)
async def handle_voice_upload(message: types.Message):
    ensure_user(message.from_user)
    file_obj = message.voice or message.audio
    ext = ".ogg"
    if message.audio and message.audio.file_name:
        _, parsed_ext = os.path.splitext(message.audio.file_name)
        if parsed_ext:
            ext = parsed_ext.lower()
    pending_voice_tasks[message.from_user.id] = {"type": "audio", "file_id": file_obj.file_id, "ext": ext}
    await message.answer(
        f"🎙 Аудио получено! Выбери голос ({voice_price_label(message.from_user.id)}):",
        reply_markup=voice_choice_kb(message.from_user.id),
    )


@dp.callback_query(F.data.startswith("vfx_"))
async def cb_apply_voice_effect(call: types.CallbackQuery):
    user_id = call.from_user.id
    effect_key = call.data.replace("vfx_", "")
    if effect_key not in VOICE_EFFECTS:
        return await call.answer()
    task = pending_voice_tasks.get(user_id)
    if not task:
        return await call.answer("Сначала отправь голосовое, текст (в режиме голоса) или файл!", show_alert=True)

    _, free_left = get_daily_quota(user_id, "voice_date", "voice_count", FREE_VOICE_PER_DAY)
    bonus = get_bonus_count(user_id, "bonus_voice")
    mode = "daily" if free_left > 0 else ("bonus" if bonus > 0 else "paid")

    if mode == "paid" and get_stars(user_id) < VOICE_PRICE_STARS:
        return await call.answer(f"Нужно {VOICE_PRICE_STARS} ⭐ для смены голоса!", show_alert=True)

    await call.answer("Обрабатываю голос...")
    wait_msg = await call.message.answer("🎙 Меняю голос, подожди пару секунд...")

    effect_name, audio_filter, tts_gender, tts_filter = VOICE_EFFECTS[effect_key]
    try:
        if task["type"] == "audio":
            buf = io.BytesIO()
            await bot.download(task["file_id"], destination=buf)
            raw_audio = buf.getvalue()
            in_ext = task.get("ext", ".ogg")
            af_to_use = audio_filter
        else:
            lang = get_user_lang(user_id) or "ru"
            raw_audio = await synthesize_text_edge_tts(task["text"], lang_code=lang, gender=tts_gender)
            in_ext = ".mp3"
            af_to_use = tts_filter

        result_bytes, is_voice_ogg = await process_voice_effect(raw_audio, af_to_use, in_ext=in_ext)

        if mode == "daily":
            increment_daily_usage(user_id, "voice_date", "voice_count", FREE_VOICE_PER_DAY)
            _, left_now = get_daily_quota(user_id, "voice_date", "voice_count", FREE_VOICE_PER_DAY)
            status_line = f"Бесплатно! Осталось сегодня: <b>{left_now}/{FREE_VOICE_PER_DAY}</b>"
        elif mode == "bonus":
            left_bonus = update_bonus_count(user_id, "bonus_voice", -1)
            status_line = f"Использован бонус за друзей! Осталось бонусных: <b>{left_bonus}</b>"
        else:
            bal = update_stars(user_id, -VOICE_PRICE_STARS)
            add_bot_finance(delta_balance=VOICE_PRICE_STARS, delta_services=VOICE_PRICE_STARS)
            status_line = f"Списано: <b>{VOICE_PRICE_STARS} ⭐</b> | Баланс: <b>{bal} ⭐</b>"

        caption = f"✨ Готово! Голос: <b>{effect_name}</b>\n{status_line}"
        await wait_msg.delete()
        if is_voice_ogg:
            await call.message.answer_voice(
                BufferedInputFile(result_bytes, filename="changed_voice.ogg"),
                caption=caption,
                reply_markup=voice_choice_kb(user_id),
                parse_mode="HTML",
            )
        else:
            await call.message.answer_audio(
                BufferedInputFile(result_bytes, filename="changed_voice.mp3"),
                caption=caption,
                reply_markup=voice_choice_kb(user_id),
                parse_mode="HTML",
            )
    except FileNotFoundError:
        await wait_msg.edit_text(
            "⚠️ Не найден <code>ffmpeg</code>. Проверь, что в <code>requirements.txt</code> есть <code>imageio-ffmpeg</code>.",
            parse_mode="HTML",
        )
    except Exception as e:
        await wait_msg.edit_text(f"Ошибка при смене голоса (звёзды не списаны): {html.escape(str(e))}", parse_mode="HTML")


# --- ФОТО: РЕДАКТИРОВАНИЕ (В РЕЖИМЕ ФОТО) ИЛИ РЕШЕНИЕ ЗАДАНИЙ (В РЕЖИМЕ ИИ) ---
@dp.message(F.photo)
async def handle_photo_task(message: types.Message):
    ensure_user(message.from_user)
    user_id = message.from_user.id

    if user_id in img_mode_users:
        caption = (message.caption or "").strip()
        if not caption:
            return await message.answer(
                "✏️ Напиши в подписи к фото, что нужно добавить или изменить (например: <i>«добавь очки и фон заката»</i>).",
                reply_markup=img_menu_kb(user_id),
                parse_mode="HTML",
            )

        _, free_left = get_daily_quota(user_id, "img_date", "img_count", FREE_IMG_PER_DAY)
        bonus = get_bonus_count(user_id, "bonus_img")
        mode = "daily" if free_left > 0 else ("bonus" if bonus > 0 else "paid")

        if mode == "paid" and get_stars(user_id) < IMG_PRICE_STARS:
            bal = get_stars(user_id)
            return await message.answer(
                f"⛔ Бесплатные генерации ({FREE_IMG_PER_DAY}/{FREE_IMG_PER_DAY}) закончились.\n"
                f"Цена: <b>{IMG_PRICE_STARS} ⭐</b>, баланс: <b>{bal} ⭐</b>.",
                reply_markup=img_menu_kb(user_id),
                parse_mode="HTML",
            )

        wait_msg = await message.answer("🎨 Изменяю фото по твоему запросу, подожди 10–20 секунд...")
        try:
            photo = message.photo[-1]
            buf = io.BytesIO()
            await bot.download(photo, destination=buf)
            b64_img = base64.b64encode(buf.getvalue()).decode("utf-8")

            edited_prompt = await build_edited_image_prompt(b64_img, caption)
            img_bytes = await fetch_generated_image(edited_prompt)

            if mode == "daily":
                increment_daily_usage(user_id, "img_date", "img_count", FREE_IMG_PER_DAY)
                _, new_free = get_daily_quota(user_id, "img_date", "img_count", FREE_IMG_PER_DAY)
                status_line = f"Бесплатно! Осталось сегодня: <b>{new_free}/{FREE_IMG_PER_DAY}</b>"
            elif mode == "bonus":
                left_bonus = update_bonus_count(user_id, "bonus_img", -1)
                status_line = f"Использован бонус за друзей! Осталось бонусных: <b>{left_bonus}</b>"
            else:
                bal = update_stars(user_id, -IMG_PRICE_STARS)
                add_bot_finance(delta_balance=IMG_PRICE_STARS, delta_services=IMG_PRICE_STARS)
                status_line = f"Списано: <b>{IMG_PRICE_STARS} ⭐</b> | Баланс: <b>{bal} ⭐</b>"

            await wait_msg.delete()
            return await message.answer_photo(
                BufferedInputFile(img_bytes, filename="neurokent_edited.jpg"),
                caption=f"✨ Фото изменено!\n{status_line}",
                reply_markup=img_menu_kb(user_id),
                parse_mode="HTML",
            )
        except Exception as e:
            return await wait_msg.edit_text(f"Ошибка при изменении фото (звёзды не списаны): {e}", reply_markup=img_menu_kb(user_id))

    clear_user_modes(user_id)
    ai_mode_users.add(user_id)

    if not ai_client:
        return await message.answer("⚠️ ИИ не подключён (добавь <code>AI_API_KEY</code>).", parse_mode="HTML")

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


# --- ОБРАБОТКА ФАЙЛОВ (ДЛЯ ГОЛОСА И ДЛЯ ИИ) ---
@dp.message(F.document)
async def handle_document_task(message: types.Message):
    ensure_user(message.from_user)
    user_id = message.from_user.id
    doc = message.document
    fname = doc.file_name or "file.txt"
    lower = fname.lower()

    if lower.endswith(AUDIO_EXTS):
        _, ext = os.path.splitext(lower)
        pending_voice_tasks[user_id] = {"type": "audio", "file_id": doc.file_id, "ext": ext or ".mp3"}
        return await message.answer(
            f"🎙 Аудиофайл <code>{html.escape(fname)}</code> получен! Выбери голос ({voice_price_label(user_id)}):",
            reply_markup=voice_choice_kb(user_id),
            parse_mode="HTML",
        )

    if user_id in voice_mode_users:
        buf = io.BytesIO()
        await bot.download(doc, destination=buf)
        extracted = extract_text_from_file(fname, buf.getvalue()).strip()
        if not extracted:
            return await message.answer(
                "⚠️ Для смены голоса из файла отправь аудио (<code>.mp3</code>, <code>.wav</code>, <code>.ogg</code>, <code>.m4a</code>) или текстовый файл (<code>.txt</code>, <code>.docx</code>).",
                reply_markup=back_to_main_kb(user_id),
                parse_mode="HTML",
            )
        pending_voice_tasks[user_id] = {"type": "text", "text": extracted}
        return await message.answer(
            f"🎙 Текст из файла <code>{html.escape(fname)}</code> готов к озвучке! Выбери голос ({voice_price_label(user_id)}):",
            reply_markup=voice_choice_kb(user_id),
            parse_mode="HTML",
        )

    clear_user_modes(user_id)
    ai_mode_users.add(user_id)
    if not ai_client:
        return await message.answer("⚠️ ИИ не подключён (добавь <code>AI_API_KEY</code>).", parse_mode="HTML")

    wait_msg = await message.answer(f"📂 Читаю файл <code>{html.escape(fname)}</code>...", parse_mode="HTML")
    try:
        buf = io.BytesIO()
        await bot.download(doc, destination=buf)
        content = extract_text_from_file(fname, buf.getvalue())
        if not content.strip():
            return await wait_msg.edit_text(
                "⚠️ Поддерживаются файлы <code>.docx</code>, <code>.xlsx</code>, <code>.txt</code>, <code>.csv</code>, <code>.md</code> (файл пуст или формат не поддерживается).",
                reply_markup=ai_menu_kb(user_id),
                parse_mode="HTML",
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


# --- ТЕКСТОВЫЕ СООБЩЕНИЯ (АДМИНКА, СВОЯ СТАВКА, ВЫВОД, ГОЛОС, КАРТИНКИ, ИИ) ---
@dp.message(F.text)
async def handle_text_modes(message: types.Message):
    ensure_user(message.from_user)
    user_id = message.from_user.id
    if message.text.startswith("/"):
        return

    # 0A. Админ выдаёт звёзды пользователю по @username
    if user_id in dev_give_input_users and is_developer(message.from_user):
        parts = message.text.strip().split()
        if len(parts) != 2:
            return await message.answer("Формат: <code>@username 500</code>", parse_mode="HTML")
        target_uname = parts[0].lstrip("@").lower()
        try:
            amount = int(parts[1])
        except ValueError:
            return await message.answer("Сумма должна быть целым числом, например: <code>@Neverlose_07 500</code>", parse_mode="HTML")

        cur.execute("SELECT user_id, stars FROM users WHERE LOWER(username) = ? LIMIT 1", (target_uname,))
        row = cur.fetchone()
        if not row:
            return await message.answer(f"❌ Пользователь @{html.escape(target_uname)} не найден в базе (он должен хотя бы раз нажать /start).", parse_mode="HTML")

        target_id = row[0]
        new_bal = update_stars(target_id, amount)
        dev_give_input_users.discard(user_id)
        try:
            sign = "+" if amount >= 0 else ""
            await bot.send_message(target_id, f"🎁 Администратор изменил твой баланс: <b>{sign}{amount} ⭐</b>\n💰 Текущий баланс: <b>{new_bal} ⭐</b>", parse_mode="HTML")
        except Exception:
            pass
        return await message.answer(
            f"✅ Готово!\nПользователь: @{html.escape(target_uname)}\nИзменение: <b>{amount} ⭐</b>\nНовый баланс: <b>{new_bal} ⭐</b>",
            reply_markup=dev_menu_kb(),
            parse_mode="HTML",
        )

    # 0B. Админ снимает звёзды с кассы бота себе на баланс
    if user_id in dev_withdraw_input_users and is_developer(message.from_user):
        raw_amt = message.text.strip()
        if not raw_amt.isdigit() or int(raw_amt) <= 0:
            return await message.answer("Введи положительное целое число.")
        amount = int(raw_amt)
        fin = get_bot_finance()
        if amount > fin["bot_balance"]:
            return await message.answer(f"В кассе бота сейчас только <b>{fin['bot_balance']} ⭐</b>.", parse_mode="HTML")

        add_bot_finance(delta_balance=-amount, delta_dev_wd=amount)
        new_dev_bal = update_stars(user_id, amount)
        dev_withdraw_input_users.discard(user_id)
        return await message.answer(
            f"✅ Снято из кассы бота: <b>{amount} ⭐</b>\n"
            f"💰 Зачислено на твой баланс в боте: <b>{new_dev_bal} ⭐</b>\n"
            f"🏦 Остаток в кассе бота: <b>{get_bot_finance()['bot_balance']} ⭐</b>",
            reply_markup=dev_menu_kb(),
            parse_mode="HTML",
        )

    # 0C. Пользователь вводит свою ставку для мини-игр (от 3 ⭐ до своего баланса)
    if user_id in custom_bet_input_users:
        raw_bet = message.text.strip()
        if not raw_bet.isdigit():
            return await message.answer(f"Введи ставку целым числом (минимум <b>{MIN_BET_STARS} ⭐</b>).", parse_mode="HTML")
        bet = int(raw_bet)
        stars = get_stars(user_id)
        if bet < MIN_BET_STARS:
            return await message.answer(f"Минимальная ставка — <b>{MIN_BET_STARS} ⭐</b>.", parse_mode="HTML")
        if bet > stars:
            return await message.answer(f"Недостаточно звёзд. Твой баланс: <b>{stars} ⭐</b>.", parse_mode="HTML")

        user_bets[user_id] = bet
        custom_bet_input_users.discard(user_id)
        return await message.answer(
            f"✅ Ставка установлена: <b>{bet} ⭐</b>\n"
            f"💰 Баланс: <b>{stars} ⭐</b>\n\nВыбирай игру:",
            reply_markup=games_menu(user_id),
            parse_mode="HTML",
        )

    # 1. Заявка на вывод звёзд (от 200 ⭐)
    if user_id in withdraw_input_users:
        raw_amt = message.text.strip()
        if not raw_amt.isdigit():
            return await message.answer("Введи количество звёзд целым числом, например: <code>200</code>", parse_mode="HTML")
        amount = int(raw_amt)
        stars = get_stars(user_id)
        if amount < MIN_WITHDRAW_STARS:
            return await message.answer(f"Минимальная сумма вывода — <b>{MIN_WITHDRAW_STARS} ⭐</b>.", parse_mode="HTML")
        if amount > stars:
            return await message.answer(f"Недостаточно звёзд. Твой баланс: <b>{stars} ⭐</b>.", parse_mode="HTML")

        update_stars(user_id, -amount)
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        uname = f"@{message.from_user.username}" if message.from_user.username else f"id:{user_id}"
        cur.execute(
            "INSERT INTO withdrawals (user_id, username, amount, status, created_at) VALUES (?, ?, ?, 'pending', ?)",
            (user_id, uname, amount, now_str),
        )
        wd_id = cur.lastrowid
        conn.commit()
        withdraw_input_users.discard(user_id)

        admin_kb = InlineKeyboardMarkup(
            inline_keyboard=[
                [
                    InlineKeyboardButton(text="✅ Выплачено", callback_data=f"wd_approve_{wd_id}"),
                    InlineKeyboardButton(text="❌ Отклонить (вернуть ⭐)", callback_data=f"wd_reject_{wd_id}"),
                ]
            ]
        )
        await notify_admin(
            f"🔔 <b>Новая заявка на вывод звёзд #{wd_id}</b>\n\n"
            f"👤 Пользователь: {get_user_display(user_id)}\n"
            f"💰 Сумма: <b>{amount} ⭐</b> (вывод только звёздами)\n"
            f"🕒 Время: {now_str}",
            reply_markup=admin_kb,
        )

        return await message.answer(
            f"✅ Заявка на вывод <b>#{wd_id}</b> создана!\n"
            f"Сумма: <b>{amount} ⭐</b> (вывод звёздами на твой аккаунт Telegram)\n"
            f"Ожидай подтверждения администратора.",
            reply_markup=main_menu(user_id),
            parse_mode="HTML",
        )

    # 2. Смена голоса из текстового сообщения
    if user_id in voice_mode_users:
        pending_voice_tasks[user_id] = {"type": "text", "text": message.text.strip()}
        return await message.answer(
            f"🎙 Текст получен! Выбери голос для озвучки ({voice_price_label(user_id)}):",
            reply_markup=voice_choice_kb(user_id),
        )

    # 3. Генерация фотографий
    if user_id in img_mode_users:
        _, free_left = get_daily_quota(user_id, "img_date", "img_count", FREE_IMG_PER_DAY)
        bonus = get_bonus_count(user_id, "bonus_img")
        mode = "daily" if free_left > 0 else ("bonus" if bonus > 0 else "paid")

        if mode == "paid" and get_stars(user_id) < IMG_PRICE_STARS:
            bal = get_stars(user_id)
            return await message.answer(
                f"⛔ Бесплатные генерации ({FREE_IMG_PER_DAY}/{FREE_IMG_PER_DAY}) закончились.\n"
                f"Цена: <b>{IMG_PRICE_STARS} ⭐</b>, баланс: <b>{bal} ⭐</b>.",
                reply_markup=img_menu_kb(user_id),
                parse_mode="HTML",
            )

        wait_msg = await message.answer("🎨 Рисую картинку (без водяных знаков), подожди 5–15 секунд...")
        try:
            en_prompt = await translate_to_image_prompt(message.text)
            img_bytes = await fetch_generated_image(en_prompt)

            if mode == "daily":
                increment_daily_usage(user_id, "img_date", "img_count", FREE_IMG_PER_DAY)
                _, new_free = get_daily_quota(user_id, "img_date", "img_count", FREE_IMG_PER_DAY)
                status_line = f"Бесплатно! Осталось сегодня: <b>{new_free}/{FREE_IMG_PER_DAY}</b>"
            elif mode == "bonus":
                left_bonus = update_bonus_count(user_id, "bonus_img", -1)
                status_line = f"Использован бонус за друзей! Осталось бонусных: <b>{left_bonus}</b>"
            else:
                bal = update_stars(user_id, -IMG_PRICE_STARS)
                add_bot_finance(delta_balance=IMG_PRICE_STARS, delta_services=IMG_PRICE_STARS)
                status_line = f"Списано: <b>{IMG_PRICE_STARS} ⭐</b> | Баланс: <b>{bal} ⭐</b>"

            await wait_msg.delete()
            return await message.answer_photo(
                BufferedInputFile(img_bytes, filename="neurokent_image.jpg"),
                caption=f"✨ Готово!\n{status_line}",
                reply_markup=img_menu_kb(user_id),
                parse_mode="HTML",
            )
        except Exception as e:
            return await wait_msg.edit_text(f"Ошибка генерации (звёзды не списаны): {e}", reply_markup=img_menu_kb(user_id))

    # 4. Чат с ИИ + Word / Excel
    if user_id not in ai_mode_users:
        return
    if not ai_client:
        return await message.answer("⚠️ ИИ не подключён (добавь <code>AI_API_KEY</code>).", parse_mode="HTML")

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
                    caption=f"📄 Готово: <code>{html.escape(fname)}</code>",
                    reply_markup=ai_menu_kb(user_id),
                    parse_mode="HTML",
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
                    caption=f"📊 Готово: <code>{html.escape(fname)}</code>",
                    reply_markup=ai_menu_kb(user_id),
                    parse_mode="HTML",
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
    global BOT_USERNAME_CACHE
    me = await bot.get_me()
    BOT_USERNAME_CACHE = me.username or ""

    await bot.set_my_commands(
        [
            BotCommand(command="start", description="🏠 Главное меню"),
            BotCommand(command="ai", description="🤖 ИИ, фото-задания и файлы"),
            BotCommand(command="img", description="🎨 Создать / изменить фото"),
            BotCommand(command="voice", description="🎙 Смена голоса (8 эффектов)"),
            BotCommand(command="ref", description="👥 Пригласить друзей и награды"),
            BotCommand(command="wallet", description="⭐ Кошелёк и вывод от 200 ⭐"),
            BotCommand(command="games", description="🎮 Мини-игры на звёзды"),
            BotCommand(command="balance", description="👤 Профиль"),
            BotCommand(command="help", description="ℹ️ Помощь"),
        ]
    )
    await dp.start_polling(bot)


if __name__ == "__main__":
    asyncio.run(main())
