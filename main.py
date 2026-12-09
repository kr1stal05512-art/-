import asyncio
import os
import random
import sqlite3
from aiogram import Bot, Dispatcher, F, types
from aiogram.filters import Command
from aiogram.types import (
    InlineKeyboardMarkup,
    InlineKeyboardButton,
    LabeledPrice,
    PreCheckoutQuery,
)
from openai import AsyncOpenAI

# Токены берутся из настроек Bothost (в код их вставлять не нужно)
BOT_TOKEN = os.getenv("BOT_TOKEN")
AI_API_KEY = os.getenv("AI_API_KEY")
AI_BASE_URL = os.getenv("AI_BASE_URL", "https://api.openai.com/v1")
AI_MODEL = os.getenv("AI_MODEL", "gpt-4o-mini")

bot = Bot(token=BOT_TOKEN)
dp = Dispatcher()
ai_client = AsyncOpenAI(api_key=AI_API_KEY, base_url=AI_BASE_URL) if AI_API_KEY else None

ai_mode_users = set()
user_bets = {}  # user_id: bet (25, 50, 100)

# --- БАЗА ДАННЫХ ---
conn = sqlite3.connect("bot.db")
cur = conn.cursor()
cur.execute("""
CREATE TABLE IF NOT EXISTS users (
    user_id INTEGER PRIMARY KEY,
    stars INTEGER DEFAULT 25
)
""")
conn.commit()


def get_stars(user_id: int) -> int:
    cur.execute("SELECT stars FROM users WHERE user_id = ?", (user_id,))
    row = cur.fetchone()
    if row is None:
        cur.execute("INSERT INTO users (user_id, stars) VALUES (?, 25)", (user_id,))
        conn.commit()
        return 25
    return row[0]


def update_stars(user_id: int, delta: int) -> int:
    current = get_stars(user_id)
    new_balance = max(0, current + delta)
    cur.execute("UPDATE users SET stars = ? WHERE user_id = ?", (new_balance, user_id))
    conn.commit()
    return new_balance


# --- КЛАВИАТУРЫ ---
def main_menu(user_id: int):
    stars = get_stars(user_id)
    return InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text="🤖 Чат с ИИ", callback_data="ai_start")],
        [InlineKeyboardButton(text="🎮 Игры на звёзды", callback_data="games_menu")],
        [InlineKeyboardButton(text=f"⭐ Пополнить баланс ({stars} ⭐)", callback_data="buy_stars")],
    ])


def games_menu(user_id: int):
    bet = user_bets.get(user_id, 25)
    return InlineKeyboardMarkup(inline_keyboard=[
        [
            InlineKeyboardButton(text=f"{'✅ ' if bet == 25 else ''}Ставка 25", callback_data="bet_25"),
            InlineKeyboardButton(text=f"{'✅ ' if bet == 50 else ''}Ставка 50", callback_data="bet_50"),
            InlineKeyboardButton(text=f"{'✅ ' if bet == 100 else ''}Ставка 100", callback_data="bet_100"),
        ],
        [
            InlineKeyboardButton(text="🪙 Монетка (x1.85)", callback_data="play_coin"),
            InlineKeyboardButton(text="🎲 Кубик 4-6 (x1.85)", callback_data="play_dice"),
        ],
        [
            InlineKeyboardButton(text="💣 Мины 3/5 (x1.50)", callback_data="play_mines"),
            InlineKeyboardButton(text="🎰 Слоты (до x5)", callback_data="play_slots"),
        ],
        [InlineKeyboardButton(text="⬅️ Назад", callback_data="back_main")],
    ])


# --- КОМАНДЫ ---
@dp.message(Command("start"))
async def cmd_start(message: types.Message):
    ai_mode_users.discard(message.from_user.id)
    stars = get_stars(message.from_user.id)
    await message.answer(
        f"Привет, {message.from_user.first_name}! 👋\n\n"
        f"Твой баланс: **{stars} ⭐** (новичкам дарим 25 ⭐ на старт).\n"
        f"Выбирай, чем займёмся:",
        reply_markup=main_menu(message.from_user.id),
        parse_mode="Markdown",
    )


@dp.callback_query(F.data == "back_main")
async def cb_back(call: types.CallbackQuery):
    ai_mode_users.discard(call.from_user.id)
    stars = get_stars(call.from_user.id)
    await call.message.edit_text(
        f"Главное меню | Баланс: **{stars} ⭐**",
        reply_markup=main_menu(call.from_user.id),
        parse_mode="Markdown",
    )


# --- МЕНЮ ИГР И СТАВКИ ---
@dp.callback_query(F.data == "games_menu")
async def cb_games(call: types.CallbackQuery):
    stars = get_stars(call.from_user.id)
    bet = user_bets.get(call.from_user.id, 25)
    await call.message.edit_text(
        f"🎮 **Игры на звёзды**\nБаланс: **{stars} ⭐** | Текущая ставка: **{bet} ⭐**\nВыбери игру:",
        reply_markup=games_menu(call.from_user.id),
        parse_mode="Markdown",
    )


@dp.callback_query(F.data.startswith("bet_"))
async def cb_set_bet(call: types.CallbackQuery):
    bet = int(call.data.split("_")[1])
    user_bets[call.from_user.id] = bet
    await cb_games(call)


def check_balance(user_id: int):
    bet = user_bets.get(user_id, 25)
    stars = get_stars(user_id)
    return (stars >= bet), bet, stars


# --- 1. МОНЕТКА (шанс 50%, кэф x1.85 -> плюс владельца 7.5%) ---
@dp.callback_query(F.data == "play_coin")
async def play_coin(call: types.CallbackQuery):
    ok, bet, _ = check_balance(call.from_user.id)
    if not ok:
        return await call.answer("Недостаточно звёзд для этой ставки!", show_alert=True)

    update_stars(call.from_user.id, -bet)
    if random.random() < 0.5:
        win = int(bet * 1.85)
        bal = update_stars(call.from_user.id, win)
        text = f"🪙 Выпал **Орёл**! Ты выиграл **+{win} ⭐**\nБаланс: **{bal} ⭐**"
    else:
        bal = get_stars(call.from_user.id)
        text = f"🪙 Выпала **Решка**. Проигрыш **-{bet} ⭐**\nБаланс: **{bal} ⭐**"

    await call.message.edit_text(text, reply_markup=games_menu(call.from_user.id), parse_mode="Markdown")


# --- 2. КУБИК (выпало 4-6 -> x1.85 -> плюс владельца 7.5%) ---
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
        text = f"🎲 Выпало **{val}**! Победа **+{win} ⭐**\nБаланс: **{bal} ⭐**"
    else:
        bal = get_stars(call.from_user.id)
        text = f"🎲 Выпало **{val}** (нужно 4-6). Проигрыш **-{bet} ⭐**\nБаланс: **{bal} ⭐**"

    await call.message.answer(text, reply_markup=games_menu(call.from_user.id), parse_mode="Markdown")


# --- 3. МИНЫ (3 из 5 целые -> x1.50 -> плюс владельца 10%) ---
@dp.callback_query(F.data == "play_mines")
async def play_mines(call: types.CallbackQuery):
    ok, bet, _ = check_balance(call.from_user.id)
    if not ok:
        return await call.answer("Недостаточно звёзд!", show_alert=True)

    update_stars(call.from_user.id, -bet)
    if random.randint(1, 5) <= 3:
        win = int(bet * 1.5)
        bal = update_stars(call.from_user.id, win)
        text = f"💎 Чистая клетка! Ты забрал **+{win} ⭐**\nБаланс: **{bal} ⭐**"
    else:
        bal = get_stars(call.from_user.id)
        text = f"💣 Бум! Попал на мину. Проигрыш **-{bet} ⭐**\nБаланс: **{bal} ⭐**"

    await call.message.edit_text(text, reply_markup=games_menu(call.from_user.id), parse_mode="Markdown")


# --- 4. СЛОТЫ (30% -> x1.5, 8.8% -> x5 -> плюс владельца ~11%) ---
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
        text = f"🎰 **7️⃣ 7️⃣ 7️⃣ ДЖЕКПОТ!** Выигрыш **+{win} ⭐**\nБаланс: **{bal} ⭐**"
    elif roll < 0.388:
        win = int(bet * 1.5)
        bal = update_stars(call.from_user.id, win)
        text = f"🎰 **🍒 🍒 🍋** Два совпадения! Выигрыш **+{win} ⭐**\nБаланс: **{bal} ⭐**"
    else:
        bal = get_stars(call.from_user.id)
        text = f"🎰 **🍋 🍇 🔔** Мимо. Проигрыш **-{bet} ⭐**\nБаланс: **{bal} ⭐**"

    await call.message.edit_text(text, reply_markup=games_menu(call.from_user.id), parse_mode="Markdown")


# --- ПОПОЛНЕНИЕ ЧЕРЕЗ TELEGRAM STARS ---
@dp.callback_query(F.data == "buy_stars")
async def cb_buy_stars(call: types.CallbackQuery):
    kb = InlineKeyboardMarkup(inline_keyboard=[
        [
            InlineKeyboardButton(text="25 ⭐", callback_data="direct_25"),
            InlineKeyboardButton(text="50 ⭐", callback_data="direct_50"),
            InlineKeyboardButton(text="100 ⭐", callback_data="direct_100"),
        ],
        [InlineKeyboardButton(text="⬅️ Назад", callback_data="back_main")],
    ])
    await call.message.edit_text("Выбери сумму для мгновенного пополнения:", reply_markup=kb)


@dp.callback_query(F.data.startswith("direct_"))
async def cb_send_invoice(call: types.CallbackQuery):
    amount = int(call.data.split("_")[1])
    await call.message.answer_invoice(
        title=f"Пополнение на {amount} ⭐",
        description=f"Покупка {amount} звёзд для игр и ИИ",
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
        f"✅ Оплата прошла! Начислено **+{amount} ⭐**.\nТвой баланс: **{bal} ⭐**",
        parse_mode="Markdown",
    )


# --- РЕЖИМ ИИ ---
@dp.callback_query(F.data == "ai_start")
async def cb_ai_start(call: types.CallbackQuery):
    ai_mode_users.add(call.from_user.id)
    kb = InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text="⬅️ Выйти из ИИ", callback_data="back_main")]
    ])
    await call.message.edit_text(
        "🤖 **Режим ИИ включён.**\nПросто напиши мне любой вопрос текстом!",
        reply_markup=kb,
        parse_mode="Markdown",
    )


@dp.message(F.text)
async def handle_ai_chat(message: types.Message):
    if message.from_user.id not in ai_mode_users:
        return
    if not ai_client:
        return await message.answer("⚠️ ИИ пока не настроен (нужен ключ AI_API_KEY в настройках хостинга).")

    wait_msg = await message.answer("💭 Думаю...")
    try:
        resp = await ai_client.chat.completions.create(
            model=AI_MODEL,
            messages=[{"role": "user", "content": message.text}],
        )
        await wait_msg.edit_text(resp.choices[0].message.content)
    except Exception as e:
        await wait_msg.edit_text(f"Ошибка ИИ: {e}")


async def main():
    await dp.start_polling(bot)


if __name__ == "__main__":
    asyncio.run(main())
