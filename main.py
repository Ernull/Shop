import asyncio
import datetime
import html
import io
import json
import logging
import os
import secrets
import string
from contextlib import asynccontextmanager
from typing import Any, Optional

import asyncpg
from fastapi import FastAPI
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from telegram import (
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    KeyboardButton,
    ReplyKeyboardMarkup,
    Update,
)
from telegram.constants import ChatMemberStatus, ParseMode
from telegram.error import Forbidden, TelegramError
from telegram.ext import (
    Application,
    CallbackQueryHandler,
    CommandHandler,
    ContextTypes,
    MessageHandler,
    filters,
)

# ==============================================================================
# Logging & Configuration
# ==============================================================================
logging.basicConfig(
    format="%(asctime)s | %(levelname)s | %(name)s | %(message)s",
    level=logging.INFO,
)
logger = logging.getLogger("shop_bot")

BOT_TOKEN = os.getenv("TELEGRAM_BOT_TOKEN") or os.getenv("BOT_TOKEN") or ""
DATABASE_URL = os.getenv("DATABASE_URL", "")
ADMIN_IDS: set[int] = {
    int(x.strip())
    for x in os.getenv("ADMIN_IDS", "").split(",")
    if x.strip().isdigit()
}
DEFAULT_CARD_NUMBER = os.getenv("DEFAULT_CARD_NUMBER", "6037-9975-0000-0000")
DEFAULT_CARD_OWNER = os.getenv("DEFAULT_CARD_OWNER", "نام صاحب کارت (از پنل ادمین ویرایش کنید)")
DEFAULT_MIN_DEPOSIT = os.getenv("DEFAULT_MIN_DEPOSIT", "10000")
DEFAULT_MAINTENANCE_MSG = "🚧 فروشگاه موقتاً در حال بروزرسانی و شارژ انبار است. لطفاً کمی بعد دوباره امتحان کنید."

# Reply keyboard labels
BTN_SHOP = "🛒 فروشگاه"
BTN_DEPOSIT = "💳 شارژ کیف پول"
BTN_PROFILE = "👤 حساب کاربری و سفارش‌ها"
BTN_REFERRAL = "🤝 زیرمجموعه‌گیری"
BTN_SUPPORT = "💬 پشتیبانی"
BTN_ADMIN = "🛠 پنل مدیریت"
BTN_CANCEL = "❌ انصراف"

# Toggleable feature registry: key -> (Persian title, default value)
FEATURE_TOGGLES: dict[str, tuple[str, str]] = {
    "feat_maintenance": ("🚧 حالت تعمیر و نگهداری (قفل فروشگاه)", "0"),
    "feat_gift_card": ("کد شارژ / کارت هدیه", "1"),
    "feat_transfer": ("انتقال موجودی بین کاربران", "1"),
    "feat_referral": ("زیرمجموعه‌گیری و پورسانت", "1"),
    "feat_stock_notify": ("اطلاع‌رسانی موجود شدن محصول", "1"),
    "feat_bulk_discount": ("تخفیف خرید عمده", "1"),
    "feat_phone_verify": ("احراز شماره موبایل قبل از شارژ", "0"),
    "feat_pending_limit": ("محدودیت فیش‌های هم‌زمان", "1"),
    "feat_support": ("سیستم تیکت پشتیبانی", "1"),
    "feat_low_stock_alert": ("هشدار کمبود موجودی به ادمین", "1"),
    "feat_dedup_stock": ("جلوگیری از ثبت کد تکراری در انبار", "1"),
}

# Globals managed by FastAPI lifespan
db_pool: Optional[asyncpg.Pool] = None
ptb_app: Optional[Application] = None


# ==============================================================================
# Helpers
# ==============================================================================
PERSIAN_DIGITS = str.maketrans("۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩", "01234567890123456789")
GIFT_ALPHABET = "".join(c for c in (string.ascii_uppercase + string.digits) if c not in "O0I1L")


def normalize_digits(text: str) -> str:
    return text.translate(PERSIAN_DIGITS).replace(",", "").replace("،", "").replace(" ", "").strip()


def parse_positive_int(text: str) -> Optional[int]:
    cleaned = normalize_digits(text)
    if not cleaned.isdigit():
        return None
    val = int(cleaned)
    return val if val > 0 else None


def parse_non_negative_int(text: str) -> Optional[int]:
    cleaned = normalize_digits(text)
    if not cleaned.isdigit():
        return None
    return int(cleaned)


def fmt_price(amount: int) -> str:
    return f"{amount:,} تومان"


def esc(text: Optional[str]) -> str:
    return html.escape(text or "")


def is_admin(user_id: int) -> bool:
    return user_id in ADMIN_IDS


def cancel_kb() -> ReplyKeyboardMarkup:
    return ReplyKeyboardMarkup([[KeyboardButton(BTN_CANCEL)]], resize_keyboard=True)


def clear_state(context: ContextTypes.DEFAULT_TYPE) -> None:
    context.user_data.pop("state", None)
    context.user_data.pop("draft", None)


def calc_discount(total_price: int, disc_type: str, disc_value: int) -> int:
    if disc_type == "percent":
        return min(total_price, (total_price * disc_value) // 100)
    return min(total_price, disc_value)


def generate_gift_code() -> str:
    part1 = "".join(secrets.choice(GIFT_ALPHABET) for _ in range(4))
    part2 = "".join(secrets.choice(GIFT_ALPHABET) for _ in range(4))
    return f"GIFT-{part1}-{part2}"


def json_default(obj: Any) -> Any:
    if isinstance(obj, (datetime.datetime, datetime.date)):
        return obj.isoformat()
    return str(obj)


# ==============================================================================
# Database Layer (PostgreSQL / asyncpg)
# ==============================================================================
def normalize_database_url(url: str) -> str:
    if url.startswith("postgres://"):
        return url.replace("postgres://", "postgresql://", 1)
    return url


async def init_db() -> asyncpg.Pool:
    if not DATABASE_URL:
        raise RuntimeError("DATABASE_URL environment variable is not set.")

    pool = await asyncpg.create_pool(
        dsn=normalize_database_url(DATABASE_URL),
        min_size=2,
        max_size=10,
    )

    schema_sql = """
    CREATE TABLE IF NOT EXISTS users (
        user_id BIGINT PRIMARY KEY,
        username TEXT,
        full_name TEXT NOT NULL DEFAULT '',
        phone TEXT,
        balance BIGINT NOT NULL DEFAULT 0,
        is_banned BOOLEAN NOT NULL DEFAULT FALSE,
        referred_by BIGINT REFERENCES users(user_id) ON DELETE SET NULL,
        referral_earnings BIGINT NOT NULL DEFAULT 0,
        created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
    );

    ALTER TABLE users ADD COLUMN IF NOT EXISTS phone TEXT;
    ALTER TABLE users ADD COLUMN IF NOT EXISTS is_banned BOOLEAN NOT NULL DEFAULT FALSE;
    ALTER TABLE users ADD COLUMN IF NOT EXISTS referred_by BIGINT REFERENCES users(user_id) ON DELETE SET NULL;
    ALTER TABLE users ADD COLUMN IF NOT EXISTS referral_earnings BIGINT NOT NULL DEFAULT 0;

    CREATE TABLE IF NOT EXISTS settings (
        key TEXT PRIMARY KEY,
        value TEXT NOT NULL
    );

    CREATE TABLE IF NOT EXISTS categories (
        id SERIAL PRIMARY KEY,
        name TEXT NOT NULL UNIQUE,
        is_active BOOLEAN NOT NULL DEFAULT TRUE,
        created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
    );

    CREATE TABLE IF NOT EXISTS products (
        id SERIAL PRIMARY KEY,
        category_id INTEGER NOT NULL REFERENCES categories(id) ON DELETE CASCADE,
        name TEXT NOT NULL,
        description TEXT NOT NULL DEFAULT '',
        price BIGINT NOT NULL CHECK (price >= 0),
        is_active BOOLEAN NOT NULL DEFAULT TRUE,
        created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
    );

    CREATE TABLE IF NOT EXISTS orders (
        id SERIAL PRIMARY KEY,
        user_id BIGINT NOT NULL REFERENCES users(user_id),
        product_id INTEGER REFERENCES products(id) ON DELETE SET NULL,
        product_name TEXT NOT NULL,
        quantity INTEGER NOT NULL DEFAULT 1,
        total_price BIGINT NOT NULL,
        discount_code TEXT,
        discount_amount BIGINT NOT NULL DEFAULT 0,
        delivered_items TEXT NOT NULL,
        created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
    );

    ALTER TABLE orders ADD COLUMN IF NOT EXISTS discount_code TEXT;
    ALTER TABLE orders ADD COLUMN IF NOT EXISTS discount_amount BIGINT NOT NULL DEFAULT 0;

    CREATE TABLE IF NOT EXISTS stock_items (
        id SERIAL PRIMARY KEY,
        product_id INTEGER NOT NULL REFERENCES products(id) ON DELETE CASCADE,
        content TEXT NOT NULL,
        is_sold BOOLEAN NOT NULL DEFAULT FALSE,
        sold_to BIGINT REFERENCES users(user_id),
        order_id INTEGER REFERENCES orders(id) ON DELETE SET NULL,
        sold_at TIMESTAMPTZ,
        created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
    );

    CREATE INDEX IF NOT EXISTS idx_stock_available
        ON stock_items (product_id, is_sold, id);

    CREATE TABLE IF NOT EXISTS deposits (
        id SERIAL PRIMARY KEY,
        user_id BIGINT NOT NULL REFERENCES users(user_id),
        amount BIGINT NOT NULL,
        approved_amount BIGINT,
        receipt_file_id TEXT,
        receipt_type TEXT,
        receipt_text TEXT,
        status TEXT NOT NULL DEFAULT 'pending',
        reviewed_by BIGINT,
        reviewed_at TIMESTAMPTZ,
        created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
    );

    CREATE TABLE IF NOT EXISTS transfers (
        id SERIAL PRIMARY KEY,
        from_user_id BIGINT NOT NULL REFERENCES users(user_id),
        to_user_id BIGINT NOT NULL REFERENCES users(user_id),
        amount BIGINT NOT NULL CHECK (amount > 0),
        created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
    );

    CREATE TABLE IF NOT EXISTS discount_codes (
        id SERIAL PRIMARY KEY,
        code TEXT NOT NULL UNIQUE,
        discount_type TEXT NOT NULL CHECK (discount_type IN ('percent', 'fixed')),
        value BIGINT NOT NULL CHECK (value > 0),
        max_uses INTEGER,
        used_count INTEGER NOT NULL DEFAULT 0,
        is_active BOOLEAN NOT NULL DEFAULT TRUE,
        created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
    );

    CREATE TABLE IF NOT EXISTS discount_usages (
        id SERIAL PRIMARY KEY,
        discount_id INTEGER NOT NULL REFERENCES discount_codes(id) ON DELETE CASCADE,
        user_id BIGINT NOT NULL REFERENCES users(user_id),
        order_id INTEGER REFERENCES orders(id) ON DELETE SET NULL,
        used_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
        UNIQUE (discount_id, user_id)
    );

    CREATE TABLE IF NOT EXISTS gift_cards (
        id SERIAL PRIMARY KEY,
        code TEXT NOT NULL UNIQUE,
        amount BIGINT NOT NULL CHECK (amount > 0),
        is_redeemed BOOLEAN NOT NULL DEFAULT FALSE,
        redeemed_by BIGINT REFERENCES users(user_id) ON DELETE SET NULL,
        redeemed_at TIMESTAMPTZ,
        created_by BIGINT,
        created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
    );

    CREATE TABLE IF NOT EXISTS stock_alerts (
        product_id INTEGER NOT NULL REFERENCES products(id) ON DELETE CASCADE,
        user_id BIGINT NOT NULL REFERENCES users(user_id) ON DELETE CASCADE,
        created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
        PRIMARY KEY (product_id, user_id)
    );

    CREATE TABLE IF NOT EXISTS tickets (
        id SERIAL PRIMARY KEY,
        user_id BIGINT NOT NULL REFERENCES users(user_id) ON DELETE CASCADE,
        message TEXT NOT NULL,
        status TEXT NOT NULL DEFAULT 'open',
        created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
    );
    """

    async with pool.acquire() as conn:
        await conn.execute(schema_sql)
        defaults = {
            "card_number": DEFAULT_CARD_NUMBER,
            "card_owner": DEFAULT_CARD_OWNER,
            "min_deposit": DEFAULT_MIN_DEPOSIT,
            "min_transfer": "10000",
            "maintenance_msg": DEFAULT_MAINTENANCE_MSG,
            "force_channel": "",
            "force_channel_link": "",
            "log_channel": "",
            "referral_percent": "5",
            "bulk_min_qty": "5",
            "bulk_discount_percent": "10",
            "max_pending_deposits": "2",
            "low_stock_threshold": "3",
        }
        for k, (_, default_val) in FEATURE_TOGGLES.items():
            defaults[k] = default_val

        for k, v in defaults.items():
            await conn.execute(
                "INSERT INTO settings (key, value) VALUES ($1, $2) ON CONFLICT (key) DO NOTHING",
                k,
                v,
            )

    logger.info("PostgreSQL schema initialized successfully.")
    return pool


async def get_setting(key: str, fallback: str = "") -> str:
    assert db_pool is not None
    async with db_pool.acquire() as conn:
        val = await conn.fetchval("SELECT value FROM settings WHERE key = $1", key)
    return val if val is not None else fallback


async def get_int_setting(key: str, fallback: int) -> int:
    raw = await get_setting(key, str(fallback))
    return int(raw) if raw.isdigit() else fallback


async def is_feature_enabled(key: str) -> bool:
    default_val = FEATURE_TOGGLES.get(key, ("", "0"))[1]
    return (await get_setting(key, default_val)) == "1"


async def set_setting(key: str, value: str) -> None:
    assert db_pool is not None
    async with db_pool.acquire() as conn:
        await conn.execute(
            """
            INSERT INTO settings (key, value) VALUES ($1, $2)
            ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value
            """,
            key,
            value,
        )


async def build_main_menu_kb(user_id: int) -> ReplyKeyboardMarkup:
    rows = [
        [KeyboardButton(BTN_SHOP)],
        [KeyboardButton(BTN_DEPOSIT), KeyboardButton(BTN_PROFILE)],
    ]
    extra_row = []
    if await is_feature_enabled("feat_referral"):
        extra_row.append(KeyboardButton(BTN_REFERRAL))
    if await is_feature_enabled("feat_support"):
        extra_row.append(KeyboardButton(BTN_SUPPORT))
    if extra_row:
        rows.append(extra_row)
    if is_admin(user_id):
        rows.append([KeyboardButton(BTN_ADMIN)])
    return ReplyKeyboardMarkup(rows, resize_keyboard=True)


async def upsert_user(user, referred_by: Optional[int] = None) -> tuple[asyncpg.Record, bool]:
    assert db_pool is not None
    full_name = " ".join(filter(None, [user.first_name, user.last_name])).strip() or "کاربر"
    async with db_pool.acquire() as conn:
        existing = await conn.fetchrow("SELECT * FROM users WHERE user_id = $1", user.id)
        if existing:
            row = await conn.fetchrow(
                """
                UPDATE users SET username = $2, full_name = $3
                WHERE user_id = $1
                RETURNING *
                """,
                user.id,
                user.username,
                full_name,
            )
            return row, False

        valid_ref: Optional[int] = None
        if referred_by and referred_by != user.id:
            ref_exists = await conn.fetchval("SELECT 1 FROM users WHERE user_id = $1", referred_by)
            if ref_exists:
                valid_ref = referred_by

        row = await conn.fetchrow(
            """
            INSERT INTO users (user_id, username, full_name, referred_by)
            VALUES ($1, $2, $3, $4)
            RETURNING *
            """,
            user.id,
            user.username,
            full_name,
            valid_ref,
        )
        return row, True


async def send_log(bot, html_text: str) -> None:
    log_ch = (await get_setting("log_channel", "")).strip()
    if not log_ch:
        return
    chat_id: Any = int(log_ch) if log_ch.lstrip("-").isdigit() else log_ch
    try:
        await bot.send_message(chat_id=chat_id, text=html_text, parse_mode=ParseMode.HTML)
    except TelegramError as e:
        logger.warning("Failed sending log to %s: %s", log_ch, e)


# ==============================================================================
# Guards: Ban, Maintenance Mode & Forced Channel Join
# ==============================================================================
async def check_user_access(update: Update, user_row: asyncpg.Record) -> bool:
    if is_admin(user_row["user_id"]):
        return True
    if user_row["is_banned"]:
        msg = "⛔ حساب کاربری شما توسط مدیریت مسدود شده است."
        if update.callback_query:
            await update.callback_query.answer(msg, show_alert=True)
        elif update.effective_message:
            await update.effective_message.reply_text(msg)
        return False

    if await is_feature_enabled("feat_maintenance"):
        maint_text = await get_setting("maintenance_msg", DEFAULT_MAINTENANCE_MSG)
        if update.callback_query:
            await update.callback_query.answer(maint_text[:190], show_alert=True)
        elif update.effective_message:
            await update.effective_message.reply_text(maint_text)
        return False
    return True


async def is_user_joined(bot, user_id: int) -> tuple[bool, str, str]:
    if is_admin(user_id):
        return True, "", ""

    channel = (await get_setting("force_channel", "")).strip()
    if not channel:
        return True, "", ""

    link = (await get_setting("force_channel_link", "")).strip()
    if not link and channel.startswith("@"):
        link = f"https://t.me/{channel.lstrip('@')}"

    chat_id: Any = int(channel) if channel.lstrip("-").isdigit() else channel
    try:
        member = await bot.get_chat_member(chat_id=chat_id, user_id=user_id)
        allowed_statuses = {
            ChatMemberStatus.OWNER,
            ChatMemberStatus.ADMINISTRATOR,
            ChatMemberStatus.MEMBER,
        }
        return member.status in allowed_statuses, channel, link
    except TelegramError as e:
        logger.warning("Force-join check failed for channel %s: %s", channel, e)
        return True, channel, link


async def send_force_join_prompt(update: Update, channel: str, link: str) -> None:
    buttons = []
    if link:
        buttons.append([InlineKeyboardButton("📢 عضویت در کانال", url=link)])
    buttons.append([InlineKeyboardButton("✅ عضو شدم (بررسی مجدد)", callback_data="check_join")])
    kb = InlineKeyboardMarkup(buttons)

    text = (
        "🔒 <b>عضویت اجباری در کانال</b>\n\n"
        f"برای استفاده از ربات فروشگاهی، ابتدا در کانال {esc(channel)} عضو شوید "
        "و سپس دکمه «عضو شدم» را بزنید."
    )
    if update.callback_query:
        try:
            await update.callback_query.edit_message_text(text, parse_mode=ParseMode.HTML, reply_markup=kb)
        except TelegramError:
            await update.effective_message.reply_text(text, parse_mode=ParseMode.HTML, reply_markup=kb)
    elif update.effective_message:
        await update.effective_message.reply_text(text, parse_mode=ParseMode.HTML, reply_markup=kb)


async def ensure_joined(update: Update, context: ContextTypes.DEFAULT_TYPE) -> bool:
    user = update.effective_user
    if not user:
        return False
    allowed, channel, link = await is_user_joined(context.bot, user.id)
    if not allowed:
        await send_force_join_prompt(update, channel, link)
        return False
    return True


# ==============================================================================
# Discount Code & Gift Card Helpers
# ==============================================================================
async def validate_discount_for_user(code_raw: str, user_id: int) -> tuple[Optional[asyncpg.Record], Optional[str]]:
    assert db_pool is not None
    code = code_raw.strip().upper()
    async with db_pool.acquire() as conn:
        disc = await conn.fetchrow(
            "SELECT * FROM discount_codes WHERE UPPER(code) = $1 AND is_active = TRUE",
            code,
        )
        if not disc:
            return None, "کد تخفیف نامعتبر یا غیرفعال است."
        if disc["max_uses"] is not None and disc["used_count"] >= disc["max_uses"]:
            return None, "ظرفیت استفاده از این کد تخفیف به پایان رسیده است."
        already_used = await conn.fetchval(
            "SELECT 1 FROM discount_usages WHERE discount_id = $1 AND user_id = $2",
            disc["id"],
            user_id,
        )
        if already_used:
            return None, "شما قبلاً از این کد تخفیف استفاده کرده‌اید."
    return disc, None


async def redeem_gift_card_atomic(code_raw: str, user_id: int) -> tuple[Optional[dict[str, Any]], Optional[str]]:
    assert db_pool is not None
    code = code_raw.strip().upper()
    async with db_pool.acquire() as conn:
        async with conn.transaction():
            card = await conn.fetchrow(
                "SELECT * FROM gift_cards WHERE UPPER(code) = $1 FOR UPDATE",
                code,
            )
            if not card:
                return None, "کد شارژ واردشده معتبر نیست."
            if card["is_redeemed"]:
                return None, "این کد شارژ قبلاً استفاده شده است."

            await conn.execute(
                """
                UPDATE gift_cards
                SET is_redeemed = TRUE, redeemed_by = $1, redeemed_at = NOW()
                WHERE id = $2
                """,
                user_id,
                card["id"],
            )
            new_balance = await conn.fetchval(
                "UPDATE users SET balance = balance + $1 WHERE user_id = $2 RETURNING balance",
                card["amount"],
                user_id,
            )
            return {
                "code": card["code"],
                "amount": card["amount"],
                "new_balance": new_balance,
            }, None


# ==============================================================================
# Core Shop Handlers (User Side)
# ==============================================================================
async def cmd_start(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    clear_state(context)

    ref_id: Optional[int] = None
    if context.args and context.args[0].startswith("ref_"):
        raw_ref = context.args[0][4:]
        if raw_ref.isdigit():
            ref_id = int(raw_ref)

    user, is_new = await upsert_user(update.effective_user, referred_by=ref_id)
    if not await check_user_access(update, user):
        return

    if is_new and user["referred_by"] and await is_feature_enabled("feat_referral"):
        try:
            await context.bot.send_message(
                user["referred_by"],
                f"🎉 کاربر <b>{esc(user['full_name'])}</b> با لینک دعوت شما عضو فروشگاه شد!",
                parse_mode=ParseMode.HTML,
            )
        except TelegramError:
            pass

    if not await ensure_joined(update, context):
        return

    text = (
        f"سلام <b>{esc(user['full_name'])}</b> عزیز! به فروشگاه خوش آمدید 👋\n\n"
        f"💰 موجودی فعلی شما: <b>{fmt_price(user['balance'])}</b>\n"
        "از منوی زیر می‌توانید محصولات را مشاهده کنید، کیف پول خود را شارژ کنید "
        "و بلافاصله پس از خرید، سفارش خود را به صورت <b>خودکار</b> تحویل بگیرید."
    )
    await update.effective_message.reply_text(
        text,
        parse_mode=ParseMode.HTML,
        reply_markup=await build_main_menu_kb(update.effective_user.id),
    )


async def cmd_cancel(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    clear_state(context)
    await update.effective_message.reply_text(
        "عملیات لغو شد.",
        reply_markup=await build_main_menu_kb(update.effective_user.id),
    )


async def show_categories_for_user(
    update: Update, context: ContextTypes.DEFAULT_TYPE, edit: bool = False
) -> None:
    assert db_pool is not None
    async with db_pool.acquire() as conn:
        rows = await conn.fetch(
            """
            SELECT c.id, c.name, COUNT(p.id) FILTER (WHERE p.is_active) AS prod_count
            FROM categories c
            LEFT JOIN products p ON p.category_id = c.id
            WHERE c.is_active = TRUE
            GROUP BY c.id
            ORDER BY c.id ASC
            """
        )

    if not rows:
        msg = "فعلاً هیچ دسته‌بندی فعالی در فروشگاه ثبت نشده است."
        if edit and update.callback_query:
            await update.callback_query.edit_message_text(msg)
        else:
            await update.effective_message.reply_text(msg)
        return

    buttons = [
        [InlineKeyboardButton(f"📁 {r['name']} ({r['prod_count']} محصول)", callback_data=f"shop_cat:{r['id']}")]
        for r in rows
    ]
    kb = InlineKeyboardMarkup(buttons)
    text = "🛍 <b>دسته‌بندی‌های فروشگاه</b>\nلطفاً یک دسته‌بندی را انتخاب کنید:"

    if edit and update.callback_query:
        await update.callback_query.edit_message_text(text, parse_mode=ParseMode.HTML, reply_markup=kb)
    else:
        await update.effective_message.reply_text(text, parse_mode=ParseMode.HTML, reply_markup=kb)


async def show_products_in_category(query, cat_id: int) -> None:
    assert db_pool is not None
    async with db_pool.acquire() as conn:
        cat = await conn.fetchrow("SELECT id, name FROM categories WHERE id = $1 AND is_active = TRUE", cat_id)
        if not cat:
            await query.edit_message_text("این دسته‌بندی در حال حاضر فعال نیست.")
            return

        products = await conn.fetch(
            """
            SELECT p.id, p.name, p.price,
                   COUNT(s.id) FILTER (WHERE s.is_sold = FALSE) AS stock_count
            FROM products p
            LEFT JOIN stock_items s ON s.product_id = p.id
            WHERE p.category_id = $1 AND p.is_active = TRUE
            GROUP BY p.id
            ORDER BY p.id ASC
            """,
            cat_id,
        )

    if not products:
        kb = InlineKeyboardMarkup([[InlineKeyboardButton("🔙 بازگشت به دسته‌بندی‌ها", callback_data="shop_cats")]])
        await query.edit_message_text(
            f"در دسته‌بندی <b>{esc(cat['name'])}</b> فعلاً محصول فعالی وجود ندارد.",
            parse_mode=ParseMode.HTML,
            reply_markup=kb,
        )
        return

    buttons = []
    for p in products:
        stock_label = f"موجودی: {p['stock_count']}" if p["stock_count"] > 0 else "ناموجود ❌"
        label = f"{p['name']} | {fmt_price(p['price'])} ({stock_label})"
        buttons.append([InlineKeyboardButton(label, callback_data=f"shop_prod:{p['id']}")])
    buttons.append([InlineKeyboardButton("🔙 بازگشت به دسته‌بندی‌ها", callback_data="shop_cats")])

    await query.edit_message_text(
        f"📁 دسته‌بندی: <b>{esc(cat['name'])}</b>\nمحصول مورد نظر را انتخاب کنید:",
        parse_mode=ParseMode.HTML,
        reply_markup=InlineKeyboardMarkup(buttons),
    )


async def build_product_detail_payload(
    prod_id: int, user_id: int, context: ContextTypes.DEFAULT_TYPE
) -> tuple[Optional[str], Optional[InlineKeyboardMarkup]]:
    assert db_pool is not None
    async with db_pool.acquire() as conn:
        p = await conn.fetchrow(
            """
            SELECT p.*, c.name AS category_name,
                   COUNT(s.id) FILTER (WHERE s.is_sold = FALSE) AS stock_count
            FROM products p
            JOIN categories c ON c.id = p.category_id
            LEFT JOIN stock_items s ON s.product_id = p.id
            WHERE p.id = $1 AND p.is_active = TRUE AND c.is_active = TRUE
            GROUP BY p.id, c.name
            """,
            prod_id,
        )
        balance = await conn.fetchval("SELECT balance FROM users WHERE user_id = $1", user_id) or 0

    if not p:
        return None, None

    bulk_enabled = await is_feature_enabled("feat_bulk_discount")
    bulk_min = await get_int_setting("bulk_min_qty", 5)
    bulk_pct = await get_int_setting("bulk_discount_percent", 10)
    bulk_line = (
        f"🔥 تخفیف خرید عمده: خرید <b>{bulk_min} عدد به بالا</b> = <b>{bulk_pct}٪ تخفیف خودکار</b>\n"
        if bulk_enabled and bulk_pct > 0
        else ""
    )

    active_code = context.user_data.get("active_discount")
    disc_line = ""
    if active_code:
        disc, _ = await validate_discount_for_user(active_code, user_id)
        if disc:
            d_amt = calc_discount(p["price"], disc["discount_type"], disc["value"])
            after_price = max(0, p["price"] - d_amt)
            d_label = f"{disc['value']}%" if disc["discount_type"] == "percent" else fmt_price(disc["value"])
            disc_line = (
                f"🎟 کد تخفیف فعال: <code>{esc(disc['code'])}</code> ({d_label})\n"
                f"✨ قیمت با تخفیف (۱ عدد): <b>{fmt_price(after_price)}</b>\n"
            )
        else:
            context.user_data.pop("active_discount", None)
            active_code = None

    stock = p["stock_count"]
    desc = p["description"].strip() or "بدون توضیحات اضافه"
    text = (
        f"📦 <b>{esc(p['name'])}</b>\n"
        f"📁 دسته‌بندی: {esc(p['category_name'])}\n"
        f"💵 قیمت هر عدد: <b>{fmt_price(p['price'])}</b>\n"
        f"{bulk_line}"
        f"{disc_line}"
        f"📊 موجودی فعلی: <b>{stock} عدد</b>\n"
        f"💰 موجودی کیف پول شما: <b>{fmt_price(balance)}</b>\n\n"
        f"📝 توضیحات:\n{esc(desc)}"
    )

    buttons = []
    if stock > 0:
        qty_row = [InlineKeyboardButton("🛒 خرید ۱ عدد", callback_data=f"buy:{prod_id}:1")]
        if stock >= 2:
            qty_row.append(InlineKeyboardButton("خرید ۲ عدد", callback_data=f"buy:{prod_id}:2"))
        if stock >= bulk_min:
            qty_row.append(InlineKeyboardButton(f"خرید {bulk_min} عدد", callback_data=f"buy:{prod_id}:{bulk_min}"))
        elif stock >= 5:
            qty_row.append(InlineKeyboardButton("خرید ۵ عدد", callback_data=f"buy:{prod_id}:5"))
        buttons.append(qty_row)
    else:
        if await is_feature_enabled("feat_stock_notify"):
            buttons.append([InlineKeyboardButton("🔔 موجود شد خبرم کن", callback_data=f"notify_stock:{prod_id}")])
        else:
            buttons.append([InlineKeyboardButton("❌ این محصول فعلاً ناموجود است", callback_data="noop")])

    if active_code:
        buttons.append([InlineKeyboardButton("🗑 حذف کد تخفیف فعال", callback_data=f"clear_disc:{prod_id}")])
    else:
        buttons.append([InlineKeyboardButton("🎟 اعمال کد تخفیف", callback_data=f"apply_disc:{prod_id}")])

    buttons.append([InlineKeyboardButton("🔙 بازگشت به محصولات", callback_data=f"shop_cat:{p['category_id']}")])
    return text, InlineKeyboardMarkup(buttons)


async def show_product_detail(query, prod_id: int, user_id: int, context: ContextTypes.DEFAULT_TYPE) -> None:
    text, kb = await build_product_detail_payload(prod_id, user_id, context)
    if not text:
        await query.edit_message_text("این محصول در حال حاضر فعال نیست.")
        return
    await query.edit_message_text(text, parse_mode=ParseMode.HTML, reply_markup=kb)


async def execute_purchase(query, context: ContextTypes.DEFAULT_TYPE, prod_id: int, qty: int) -> None:
    assert db_pool is not None
    user_id = query.from_user.id
    active_code = context.user_data.get("active_discount")

    bulk_enabled = await is_feature_enabled("feat_bulk_discount")
    bulk_min = await get_int_setting("bulk_min_qty", 5)
    bulk_pct = await get_int_setting("bulk_discount_percent", 10)
    ref_enabled = await is_feature_enabled("feat_referral")
    ref_pct = await get_int_setting("referral_percent", 5)
    low_stock_enabled = await is_feature_enabled("feat_low_stock_alert")
    low_stock_thresh = await get_int_setting("low_stock_threshold", 3)

    referrer_id: Optional[int] = None
    ref_commission = 0

    async with db_pool.acquire() as conn:
        async with conn.transaction():
            user = await conn.fetchrow(
                "SELECT balance, full_name, username, referred_by FROM users WHERE user_id = $1 FOR UPDATE",
                user_id,
            )
            if not user:
                await query.answer("لطفاً ابتدا /start را بزنید.", show_alert=True)
                return

            product = await conn.fetchrow(
                """
                SELECT p.id, p.name, p.price, p.is_active, c.is_active AS cat_active
                FROM products p
                JOIN categories c ON c.id = p.category_id
                WHERE p.id = $1
                """,
                prod_id,
            )
            if not product or not product["is_active"] or not product["cat_active"]:
                await query.answer("این محصول در حال حاضر فعال نیست.", show_alert=True)
                return

            base_total = product["price"] * qty
            bulk_discount_amt = 0
            if bulk_enabled and qty >= bulk_min and bulk_pct > 0:
                bulk_discount_amt = (base_total * bulk_pct) // 100

            subtotal_after_bulk = max(0, base_total - bulk_discount_amt)
            coupon_discount_amt = 0
            applied_code: Optional[str] = None
            disc_row = None

            if active_code:
                disc_row = await conn.fetchrow(
                    "SELECT * FROM discount_codes WHERE UPPER(code) = $1 AND is_active = TRUE FOR UPDATE",
                    active_code.strip().upper(),
                )
                if not disc_row:
                    context.user_data.pop("active_discount", None)
                    await query.answer("کد تخفیف فعال دیگر معتبر نیست.", show_alert=True)
                    return
                if disc_row["max_uses"] is not None and disc_row["used_count"] >= disc_row["max_uses"]:
                    context.user_data.pop("active_discount", None)
                    await query.answer("ظرفیت کد تخفیف تکمیل شده است.", show_alert=True)
                    return
                used_before = await conn.fetchval(
                    "SELECT 1 FROM discount_usages WHERE discount_id = $1 AND user_id = $2",
                    disc_row["id"],
                    user_id,
                )
                if used_before:
                    context.user_data.pop("active_discount", None)
                    await query.answer("شما قبلاً از این کد تخفیف استفاده کرده‌اید.", show_alert=True)
                    return

                coupon_discount_amt = calc_discount(subtotal_after_bulk, disc_row["discount_type"], disc_row["value"])
                applied_code = disc_row["code"]

            total_discount_amt = bulk_discount_amt + coupon_discount_amt
            final_price = max(0, base_total - total_discount_amt)

            if user["balance"] < final_price:
                shortfall = final_price - user["balance"]
                await query.answer(
                    f"موجودی کافی نیست! کمبود موجودی: {fmt_price(shortfall)}",
                    show_alert=True,
                )
                return

            stock_rows = await conn.fetch(
                """
                SELECT id, content
                FROM stock_items
                WHERE product_id = $1 AND is_sold = FALSE
                ORDER BY id ASC
                LIMIT $2
                FOR UPDATE SKIP LOCKED
                """,
                prod_id,
                qty,
            )
            if len(stock_rows) < qty:
                await query.answer(
                    f"موجودی کافی نیست! فقط {len(stock_rows)} عدد باقی مانده است.",
                    show_alert=True,
                )
                return

            delivered_list = [r["content"] for r in stock_rows]
            delivered_text = "\n".join(delivered_list)
            item_ids = [r["id"] for r in stock_rows]

            new_balance = user["balance"] - final_price
            await conn.execute("UPDATE users SET balance = $1 WHERE user_id = $2", new_balance, user_id)

            order_id = await conn.fetchval(
                """
                INSERT INTO orders (
                    user_id, product_id, product_name, quantity,
                    total_price, discount_code, discount_amount, delivered_items
                )
                VALUES ($1, $2, $3, $4, $5, $6, $7, $8)
                RETURNING id
                """,
                user_id,
                prod_id,
                product["name"],
                qty,
                final_price,
                applied_code,
                total_discount_amt,
                delivered_text,
            )

            await conn.execute(
                """
                UPDATE stock_items
                SET is_sold = TRUE, sold_to = $1, order_id = $2, sold_at = NOW()
                WHERE id = ANY($3::int[])
                """,
                user_id,
                order_id,
                item_ids,
            )

            if disc_row is not None:
                await conn.execute(
                    "UPDATE discount_codes SET used_count = used_count + 1 WHERE id = $1",
                    disc_row["id"],
                )
                await conn.execute(
                    "INSERT INTO discount_usages (discount_id, user_id, order_id) VALUES ($1, $2, $3)",
                    disc_row["id"],
                    user_id,
                    order_id,
                )

            if ref_enabled and user["referred_by"] and final_price > 0 and ref_pct > 0:
                ref_commission = (final_price * ref_pct) // 100
                if ref_commission > 0:
                    referrer_id = user["referred_by"]
                    await conn.execute(
                        """
                        UPDATE users
                        SET balance = balance + $1,
                            referral_earnings = referral_earnings + $1
                        WHERE user_id = $2
                        """,
                        ref_commission,
                        referrer_id,
                    )

            remaining_stock = await conn.fetchval(
                "SELECT COUNT(*) FROM stock_items WHERE product_id = $1 AND is_sold = FALSE",
                prod_id,
            )

    context.user_data.pop("active_discount", None)

    items_formatted = "\n".join(f"<code>{esc(item)}</code>" for item in delivered_list)
    disc_lines = ""
    if bulk_discount_amt > 0:
        disc_lines += f"🔥 تخفیف خرید عمده ({bulk_pct}٪): <b>-{fmt_price(bulk_discount_amt)}</b>\n"
    if applied_code:
        disc_lines += f"🎟 کد تخفیف ({esc(applied_code)}): <b>-{fmt_price(coupon_discount_amt)}</b>\n"

    receipt_msg = (
        f"✅ <b>خرید شما با موفقیت انجام شد!</b>\n\n"
        f"🧾 شماره سفارش: <code>#{order_id}</code>\n"
        f"📦 محصول: <b>{esc(product['name'])}</b> (تعداد: {qty})\n"
        f"{disc_lines}"
        f"💵 مبلغ کسر شده: <b>{fmt_price(final_price)}</b>\n"
        f"💰 موجودی باقی‌مانده: <b>{fmt_price(new_balance)}</b>\n\n"
        f"🎁 <b>تحویل خودکار محصول:</b>\n{items_formatted}"
    )
    await query.edit_message_text(receipt_msg, parse_mode=ParseMode.HTML)

    if referrer_id and ref_commission > 0:
        try:
            await context.bot.send_message(
                referrer_id,
                f"🤝 پورسانت زیرمجموعه‌گیری: مبلغ <b>{fmt_price(ref_commission)}</b> "
                "بابت خرید زیرمجموعه شما به کیف پولتان اضافه شد!",
                parse_mode=ParseMode.HTML,
            )
        except TelegramError:
            pass

    username_str = f"@{user['username']}" if user["username"] else "ندارد"
    admin_notice = (
        f"🛍 <b>سفارش جدید ثبت و تحویل داده شد</b>\n"
        f"🧾 سفارش: <code>#{order_id}</code>\n"
        f"👤 خریدار: {esc(user['full_name'])} ({username_str} | <code>{user_id}</code>)\n"
        f"📦 محصول: <b>{esc(product['name'])}</b> × {qty}\n"
        f"{disc_lines}"
        f"💵 مبلغ نهایی: <b>{fmt_price(final_price)}</b>\n"
        f"📊 موجودی باقی‌مانده انبار: <b>{remaining_stock}</b>"
    )
    for admin_id in ADMIN_IDS:
        try:
            await context.bot.send_message(admin_id, admin_notice, parse_mode=ParseMode.HTML)
        except TelegramError:
            pass
    await send_log(context.bot, admin_notice)

    if low_stock_enabled and remaining_stock <= low_stock_thresh:
        alert_text = (
            f"⚠️ <b>هشدار کمبود موجودی!</b>\n"
            f"📦 محصول: <b>{esc(product['name'])}</b>\n"
            f"📊 موجودی باقی‌مانده: <b>{remaining_stock} عدد</b>"
        )
        for admin_id in ADMIN_IDS:
            try:
                await context.bot.send_message(admin_id, alert_text, parse_mode=ParseMode.HTML)
            except TelegramError:
                pass
        await send_log(context.bot, alert_text)


# ==============================================================================
# User Profile, Balance Transfer, Referral, Support & Order History
# ==============================================================================
async def show_profile(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    assert db_pool is not None
    user, _ = await upsert_user(update.effective_user)
    async with db_pool.acquire() as conn:
        order_count = await conn.fetchval("SELECT COUNT(*) FROM orders WHERE user_id = $1", user["user_id"])
        total_spent = await conn.fetchval(
            "SELECT COALESCE(SUM(total_price), 0) FROM orders WHERE user_id = $1", user["user_id"]
        )

    phone_line = f"📱 شماره تاییدشده: <code>{esc(user['phone'])}</code>\n" if user["phone"] else ""
    text = (
        f"👤 <b>حساب کاربری شما</b>\n\n"
        f"🆔 آیدی عددی: <code>{user['user_id']}</code>\n"
        f"{phone_line}"
        f"💰 موجودی کیف پول: <b>{fmt_price(user['balance'])}</b>\n"
        f"📦 تعداد سفارش‌ها: <b>{order_count}</b>\n"
        f"💳 مجموع خریدها: <b>{fmt_price(total_spent)}</b>"
    )
    buttons = [[InlineKeyboardButton("📜 مشاهده ۱۰ سفارش اخیر", callback_data="my_orders")]]
    if await is_feature_enabled("feat_gift_card"):
        buttons.append([InlineKeyboardButton("🎁 استفاده از کد شارژ / هدیه", callback_data="redeem_gift")])
    if await is_feature_enabled("feat_transfer"):
        buttons.append([InlineKeyboardButton("💸 انتقال موجودی به کاربر دیگر", callback_data="transfer_start")])

    await update.effective_message.reply_text(
        text,
        parse_mode=ParseMode.HTML,
        reply_markup=InlineKeyboardMarkup(buttons),
    )


async def execute_transfer_atomic(
    from_uid: int, to_uid: int, amount: int
) -> tuple[Optional[dict[str, Any]], Optional[str]]:
    assert db_pool is not None
    if from_uid == to_uid:
        return None, "امکان انتقال موجودی به حساب خودتان وجود ندارد."

    first_id, second_id = sorted([from_uid, to_uid])
    async with db_pool.acquire() as conn:
        async with conn.transaction():
            rows = await conn.fetch(
                "SELECT user_id, balance, full_name, is_banned FROM users WHERE user_id IN ($1, $2) ORDER BY user_id ASC FOR UPDATE",
                first_id,
                second_id,
            )
            by_id = {r["user_id"]: r for r in rows}
            sender = by_id.get(from_uid)
            receiver = by_id.get(to_uid)
            if not sender or not receiver:
                return None, "کاربر گیرنده در ربات ثبت نشده است (ابتدا باید /start بزند)."
            if receiver["is_banned"]:
                return None, "حساب کاربر گیرنده مسدود است و امکان انتقال وجود ندارد."
            if sender["balance"] < amount:
                return None, f"موجودی شما کافی نیست! موجودی فعلی: {fmt_price(sender['balance'])}"

            new_sender_bal = sender["balance"] - amount
            new_receiver_bal = receiver["balance"] + amount
            await conn.execute("UPDATE users SET balance = $1 WHERE user_id = $2", new_sender_bal, from_uid)
            await conn.execute("UPDATE users SET balance = $1 WHERE user_id = $2", new_receiver_bal, to_uid)
            transfer_id = await conn.fetchval(
                "INSERT INTO transfers (from_user_id, to_user_id, amount) VALUES ($1, $2, $3) RETURNING id",
                from_uid,
                to_uid,
                amount,
            )
            return {
                "transfer_id": transfer_id,
                "sender_name": sender["full_name"],
                "receiver_name": receiver["full_name"],
                "new_sender_bal": new_sender_bal,
                "new_receiver_bal": new_receiver_bal,
            }, None


async def show_referral(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    if not await is_feature_enabled("feat_referral"):
        await update.effective_message.reply_text("بخش زیرمجموعه‌گیری در حال حاضر غیرفعال است.")
        return

    assert db_pool is not None
    user, _ = await upsert_user(update.effective_user)
    bot_me = await context.bot.get_me()
    ref_link = f"https://t.me/{bot_me.username}?start=ref_{user['user_id']}"
    ref_pct = await get_int_setting("referral_percent", 5)

    async with db_pool.acquire() as conn:
        ref_count = await conn.fetchval(
            "SELECT COUNT(*) FROM users WHERE referred_by = $1", user["user_id"]
        )

    text = (
        "🤝 <b>سیستم زیرمجموعه‌گیری و کسب درآمد</b>\n\n"
        f"با دعوت دوستان خود از طریق لینک زیر، از هر خرید آن‌ها <b>{ref_pct}٪ پورسانت</b> "
        "به صورت خودکار به موجودی کیف پول شما اضافه می‌شود!\n\n"
        f"🔗 لینک اختصاصی شما:\n<code>{ref_link}</code>\n\n"
        f"👥 تعداد زیرمجموعه‌ها: <b>{ref_count} نفر</b>\n"
        f"💰 کل درآمد کسب‌شده: <b>{fmt_price(user['referral_earnings'])}</b>"
    )
    await update.effective_message.reply_text(text, parse_mode=ParseMode.HTML)


async def start_support(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    if not await is_feature_enabled("feat_support"):
        await update.effective_message.reply_text("سیستم پشتیبانی در حال حاضر غیرفعال است.")
        return
    clear_state(context)
    context.user_data["state"] = "user_support_ticket"
    await update.effective_message.reply_text(
        "💬 <b>ارسال تیکت پشتیبانی</b>\n\n"
        "پیام یا شماره سفارش خود را بنویسید تا مستقیم برای مدیریت ارسال شود:",
        parse_mode=ParseMode.HTML,
        reply_markup=cancel_kb(),
    )


async def show_my_orders(query) -> None:
    assert db_pool is not None
    async with db_pool.acquire() as conn:
        orders = await conn.fetch(
            """
            SELECT id, product_name, quantity, total_price, discount_code, delivered_items, created_at
            FROM orders
            WHERE user_id = $1
            ORDER BY id DESC
            LIMIT 10
            """,
            query.from_user.id,
        )

    if not orders:
        await query.edit_message_text("شما هنوز هیچ سفارشی ثبت نکرده‌اید.")
        return

    lines = ["📜 <b>۱۰ سفارش اخیر شما:</b>\n"]
    for o in orders:
        date_str = o["created_at"].strftime("%Y-%m-%d %H:%M")
        disc_tag = f" (کد: {o['discount_code']})" if o["discount_code"] else ""
        lines.append(
            f"🔹 <b>سفارش #{o['id']}</b> ({date_str})\n"
            f"📦 {esc(o['product_name'])} × {o['quantity']} — {fmt_price(o['total_price'])}{esc(disc_tag)}\n"
            f"🎁 <code>{esc(o['delivered_items'])}</code>\n"
        )
    text = "\n".join(lines)
    if len(text) > 4000:
        text = text[:3950] + "\n..."
    await query.edit_message_text(text, parse_mode=ParseMode.HTML)


# ==============================================================================
# Card-to-Card Deposit Flow
# ==============================================================================
async def start_deposit(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    assert db_pool is not None
    clear_state(context)
    user, _ = await upsert_user(update.effective_user)

    if await is_feature_enabled("feat_phone_verify") and not user["phone"] and not is_admin(user["user_id"]):
        context.user_data["state"] = "verify_phone_for_deposit"
        kb = ReplyKeyboardMarkup(
            [
                [KeyboardButton("📱 اشتراک‌گذاری شماره موبایل", request_contact=True)],
                [KeyboardButton(BTN_CANCEL)],
            ],
            resize_keyboard=True,
        )
        await update.effective_message.reply_text(
            "📱 <b>احراز هویت شماره موبایل</b>\n\n"
            "برای جلوگیری از تراکنش‌های جعلی، لطفاً یک بار شماره موبایل خود را با زدن دکمه زیر تایید کنید:",
            parse_mode=ParseMode.HTML,
            reply_markup=kb,
        )
        return

    if await is_feature_enabled("feat_pending_limit") and not is_admin(user["user_id"]):
        max_pending = await get_int_setting("max_pending_deposits", 2)
        async with db_pool.acquire() as conn:
            pending_cnt = await conn.fetchval(
                "SELECT COUNT(*) FROM deposits WHERE user_id = $1 AND status = 'pending'",
                user["user_id"],
            )
        if pending_cnt >= max_pending:
            await update.effective_message.reply_text(
                f"⏳ شما در حال حاضر <b>{pending_cnt}</b> فیش در انتظار تایید دارید.\n"
                "لطفاً تا بررسی فیش‌های قبلی توسط مدیریت صبر کنید.",
                parse_mode=ParseMode.HTML,
                reply_markup=await build_main_menu_kb(user["user_id"]),
            )
            return

    card_number = await get_setting("card_number", DEFAULT_CARD_NUMBER)
    card_owner = await get_setting("card_owner", DEFAULT_CARD_OWNER)
    min_deposit = await get_int_setting("min_deposit", int(DEFAULT_MIN_DEPOSIT))

    context.user_data["state"] = "deposit_amount"
    text = (
        f"💳 <b>شارژ کیف پول (کارت به کارت)</b>\n\n"
        f"شماره کارت جهت واریز (برای کپی لمس کنید):\n"
        f"<code>{esc(card_number)}</code>\n"
        f"به نام: <b>{esc(card_owner)}</b>\n\n"
        f"حداقل مبلغ شارژ: <b>{fmt_price(min_deposit)}</b>\n\n"
        "لطفاً ابتدا <b>مبلغ واریزی را به تومان</b> وارد کنید یا از گزینه‌های زیر انتخاب نمایید:"
    )
    quick_kb = InlineKeyboardMarkup(
        [
            [
                InlineKeyboardButton("۵۰,۰۰۰ تومان", callback_data="dep_quick:50000"),
                InlineKeyboardButton("۱۰۰,۰۰۰ تومان", callback_data="dep_quick:100000"),
            ],
            [
                InlineKeyboardButton("۲۰۰,۰۰۰ تومان", callback_data="dep_quick:200000"),
                InlineKeyboardButton("۵۰۰,۰۰۰ تومان", callback_data="dep_quick:500000"),
            ],
        ]
    )
    await update.effective_message.reply_text(text, parse_mode=ParseMode.HTML, reply_markup=cancel_kb())
    await update.effective_message.reply_text("انتخاب سریع مبلغ:", reply_markup=quick_kb)


async def send_deposit_to_admins(
    context: ContextTypes.DEFAULT_TYPE,
    deposit_id: int,
    user: asyncpg.Record,
    amount: int,
    receipt_file_id: Optional[str],
    receipt_type: Optional[str],
    receipt_text: Optional[str],
) -> None:
    username_str = f"@{user['username']}" if user["username"] else "ندارد"
    phone_str = f"\n📱 موبایل: <code>{esc(user['phone'])}</code>" if user["phone"] else ""
    caption = (
        f"🧾 <b>درخواست شارژ کیف پول #{deposit_id}</b>\n\n"
        f"👤 کاربر: <b>{esc(user['full_name'])}</b>\n"
        f"🆔 آیدی: <code>{user['user_id']}</code> | {username_str}{phone_str}\n"
        f"💵 مبلغ اعلامی: <b>{fmt_price(amount)}</b>\n"
    )
    if receipt_text:
        caption += f"📝 توضیح/رسید کاربر:\n<code>{esc(receipt_text)}</code>\n"

    kb = InlineKeyboardMarkup(
        [
            [
                InlineKeyboardButton("✅ تایید و شارژ موجودی", callback_data=f"dep_ok:{deposit_id}"),
                InlineKeyboardButton("❌ رد تراکنش", callback_data=f"dep_rej:{deposit_id}"),
            ],
            [
                InlineKeyboardButton("✏️ ویرایش مبلغ و تایید", callback_data=f"dep_edit:{deposit_id}"),
            ],
        ]
    )

    for admin_id in ADMIN_IDS:
        try:
            if receipt_file_id and receipt_type == "photo":
                await context.bot.send_photo(
                    chat_id=admin_id,
                    photo=receipt_file_id,
                    caption=caption,
                    parse_mode=ParseMode.HTML,
                    reply_markup=kb,
                )
            elif receipt_file_id and receipt_type == "document":
                await context.bot.send_document(
                    chat_id=admin_id,
                    document=receipt_file_id,
                    caption=caption,
                    parse_mode=ParseMode.HTML,
                    reply_markup=kb,
                )
            else:
                await context.bot.send_message(
                    chat_id=admin_id,
                    text=caption,
                    parse_mode=ParseMode.HTML,
                    reply_markup=kb,
                )
        except TelegramError as e:
            logger.warning("Failed sending deposit #%s to admin %s: %s", deposit_id, admin_id, e)


async def approve_deposit_atomic(
    deposit_id: int, admin_id: int, override_amount: Optional[int] = None
) -> Optional[dict[str, Any]]:
    assert db_pool is not None
    async with db_pool.acquire() as conn:
        async with conn.transaction():
            dep = await conn.fetchrow("SELECT * FROM deposits WHERE id = $1 FOR UPDATE", deposit_id)
            if not dep or dep["status"] != "pending":
                return None

            final_amount = override_amount if override_amount is not None else dep["amount"]
            await conn.execute(
                """
                UPDATE deposits
                SET status = 'approved',
                    approved_amount = $1,
                    reviewed_by = $2,
                    reviewed_at = NOW()
                WHERE id = $3
                """,
                final_amount,
                admin_id,
                deposit_id,
            )
            new_balance = await conn.fetchval(
                "UPDATE users SET balance = balance + $1 WHERE user_id = $2 RETURNING balance",
                final_amount,
                dep["user_id"],
            )
            return {
                "user_id": dep["user_id"],
                "amount": final_amount,
                "new_balance": new_balance,
            }


async def reject_deposit_atomic(deposit_id: int, admin_id: int) -> Optional[int]:
    assert db_pool is not None
    async with db_pool.acquire() as conn:
        row = await conn.fetchrow(
            """
            UPDATE deposits
            SET status = 'rejected', reviewed_by = $1, reviewed_at = NOW()
            WHERE id = $2 AND status = 'pending'
            RETURNING user_id
            """,
            admin_id,
            deposit_id,
        )
    return row["user_id"] if row else None


# ==============================================================================
# Excel Report (.xlsx) & Full JSON Backup Generators
# ==============================================================================
async def generate_excel_report() -> io.BytesIO:
    assert db_pool is not None
    async with db_pool.acquire() as conn:
        orders = await conn.fetch(
            "SELECT id, user_id, product_name, quantity, discount_code, discount_amount, total_price, created_at "
            "FROM orders ORDER BY id DESC"
        )
        deposits = await conn.fetch(
            "SELECT id, user_id, amount, approved_amount, status, created_at "
            "FROM deposits ORDER BY id DESC"
        )
        transfers = await conn.fetch(
            "SELECT id, from_user_id, to_user_id, amount, created_at FROM transfers ORDER BY id DESC"
        )
        users = await conn.fetch(
            "SELECT user_id, username, full_name, phone, balance, is_banned, referral_earnings, created_at "
            "FROM users ORDER BY created_at DESC"
        )
        products = await conn.fetch(
            """
            SELECT p.id, c.name AS cat_name, p.name, p.price, p.is_active,
                   COUNT(s.id) FILTER (WHERE s.is_sold = FALSE) AS avail,
                   COUNT(s.id) FILTER (WHERE s.is_sold = TRUE) AS sold
            FROM products p
            JOIN categories c ON c.id = p.category_id
            LEFT JOIN stock_items s ON s.product_id = p.id
            GROUP BY p.id, c.name
            ORDER BY p.id ASC
            """
        )

    wb = Workbook()
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF")

    def style_sheet(ws, headers: list[str], rows_data: list[list[Any]]) -> None:
        ws.sheet_view.rightToLeft = True
        ws.append(headers)
        for col_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=1, column=col_idx)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center")
        for r in rows_data:
            ws.append(r)
        for col in ws.columns:
            max_len = max((len(str(c.value or "")) for c in col), default=10)
            ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 36)

    ws_orders = wb.active
    ws_orders.title = "سفارش‌ها"
    style_sheet(
        ws_orders,
        ["شماره سفارش", "آیدی کاربر", "محصول", "تعداد", "کد تخفیف", "مبلغ تخفیف", "مبلغ نهایی", "تاریخ"],
        [
            [
                o["id"],
                o["user_id"],
                o["product_name"],
                o["quantity"],
                o["discount_code"] or "-",
                o["discount_amount"],
                o["total_price"],
                o["created_at"].strftime("%Y-%m-%d %H:%M"),
            ]
            for o in orders
        ],
    )

    ws_deps = wb.create_sheet("واریزی‌ها")
    style_sheet(
        ws_deps,
        ["شماره", "آیدی کاربر", "مبلغ اعلامی", "مبلغ تاییدشده", "وضعیت", "تاریخ"],
        [
            [
                d["id"],
                d["user_id"],
                d["amount"],
                d["approved_amount"] if d["approved_amount"] is not None else "-",
                d["status"],
                d["created_at"].strftime("%Y-%m-%d %H:%M"),
            ]
            for d in deposits
        ],
    )

    ws_trans = wb.create_sheet("انتقال موجودی")
    style_sheet(
        ws_trans,
        ["شماره", "فرستنده", "گیرنده", "مبلغ", "تاریخ"],
        [[t["id"], t["from_user_id"], t["to_user_id"], t["amount"], t["created_at"].strftime("%Y-%m-%d %H:%M")] for t in transfers],
    )

    ws_users = wb.create_sheet("کاربران")
    style_sheet(
        ws_users,
        ["آیدی کاربر", "یوزرنیم", "نام", "موبایل", "موجودی", "مسدود", "درآمد زیرمجموعه", "تاریخ عضویت"],
        [
            [
                u["user_id"],
                f"@{u['username']}" if u["username"] else "-",
                u["full_name"],
                u["phone"] or "-",
                u["balance"],
                "بله" if u["is_banned"] else "خیر",
                u["referral_earnings"],
                u["created_at"].strftime("%Y-%m-%d %H:%M"),
            ]
            for u in users
        ],
    )

    ws_prods = wb.create_sheet("موجودی انبار")
    style_sheet(
        ws_prods,
        ["شناسه", "دسته‌بندی", "نام محصول", "وضعیت", "قیمت", "موجودی آماده", "فروخته‌شده"],
        [
            [p["id"], p["cat_name"], p["name"], "فعال" if p["is_active"] else "مخفی", p["price"], p["avail"], p["sold"]]
            for p in products
        ],
    )

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


async def generate_json_backup() -> io.BytesIO:
    assert db_pool is not None
    tables = [
        "settings",
        "users",
        "categories",
        "products",
        "stock_items",
        "orders",
        "deposits",
        "transfers",
        "discount_codes",
        "discount_usages",
        "gift_cards",
        "stock_alerts",
        "tickets",
    ]
    payload: dict[str, Any] = {
        "exported_at": datetime.datetime.now(datetime.timezone.utc).isoformat(),
        "tables": {},
    }
    async with db_pool.acquire() as conn:
        for tbl in tables:
            rows = await conn.fetch(f"SELECT * FROM {tbl}")
            payload["tables"][tbl] = [dict(r) for r in rows]

    raw = json.dumps(payload, ensure_ascii=False, indent=2, default=json_default).encode("utf-8")
    buf = io.BytesIO(raw)
    buf.seek(0)
    return buf


# ==============================================================================
# Admin Panel Views
# ==============================================================================
def admin_panel_kb() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        [
            [
                InlineKeyboardButton("📂 مدیریت دسته‌بندی‌ها", callback_data="adm_cats"),
                InlineKeyboardButton("📦 مدیریت محصولات و موجودی", callback_data="adm_prods"),
            ],
            [
                InlineKeyboardButton("🧾 فیش‌های در انتظار تایید", callback_data="adm_pending"),
                InlineKeyboardButton("📬 صندوق تیکت‌های باز", callback_data="adm_tickets"),
            ],
            [
                InlineKeyboardButton("🎟 مدیریت کدهای تخفیف", callback_data="adm_discs"),
                InlineKeyboardButton("🎁 کد شارژ / کارت هدیه", callback_data="adm_gifts"),
            ],
            [
                InlineKeyboardButton("👤 مدیریت و بن کاربران", callback_data="adm_user_bal"),
                InlineKeyboardButton("🔒 عضویت اجباری کانال", callback_data="adm_fjoin"),
            ],
            [
                InlineKeyboardButton("⚙️ تنظیمات و فعال/غیرفعال‌سازی قابلیت‌ها", callback_data="adm_toggles"),
            ],
            [
                InlineKeyboardButton("💳 تنظیمات کارت به کارت", callback_data="adm_card"),
                InlineKeyboardButton("📊 آمار فروشگاه", callback_data="adm_stats"),
            ],
            [
                InlineKeyboardButton("📥 خروجی اکسل (.xlsx)", callback_data="adm_export_xlsx"),
                InlineKeyboardButton("💾 بک‌آپ کامل (JSON)", callback_data="adm_backup_json"),
            ],
            [
                InlineKeyboardButton("📢 ارسال پیام همگانی", callback_data="adm_broadcast"),
            ],
        ]
    )


async def show_admin_panel(update: Update, context: ContextTypes.DEFAULT_TYPE, edit: bool = False) -> None:
    if not is_admin(update.effective_user.id):
        return
    clear_state(context)
    maint_note = "\n\n🚧 <i>توجه: حالت تعمیر و نگهداری هم‌اکنون فعال است.</i>" if await is_feature_enabled("feat_maintenance") else ""
    text = f"🛠 <b>پنل مدیریت فروشگاه</b>\nبخش مورد نظر را انتخاب کنید:{maint_note}"
    if edit and update.callback_query:
        await update.callback_query.edit_message_text(text, parse_mode=ParseMode.HTML, reply_markup=admin_panel_kb())
    else:
        await update.effective_message.reply_text(text, parse_mode=ParseMode.HTML, reply_markup=admin_panel_kb())


async def show_admin_toggles(query) -> None:
    buttons = []
    for key, (label, _) in FEATURE_TOGGLES.items():
        enabled = await is_feature_enabled(key)
        badge = "🟢 فعال" if enabled else "🔴 غیرفعال"
        buttons.append([InlineKeyboardButton(f"{badge} | {label}", callback_data=f"adm_tog:{key}")])

    log_ch = (await get_setting("log_channel", "")).strip()
    log_badge = f"🟢 {log_ch}" if log_ch else "🔴 غیرفعال"
    buttons.append([InlineKeyboardButton(f"📋 کانال لاگ: {log_badge}", callback_data="adm_log_ch")])

    ref_pct = await get_int_setting("referral_percent", 5)
    bulk_min = await get_int_setting("bulk_min_qty", 5)
    bulk_pct = await get_int_setting("bulk_discount_percent", 10)
    low_th = await get_int_setting("low_stock_threshold", 3)
    max_pend = await get_int_setting("max_pending_deposits", 2)
    min_tr = await get_int_setting("min_transfer", 10000)

    buttons.append(
        [
            InlineKeyboardButton(f"پورسانت زیرمجموعه ({ref_pct}٪)", callback_data="adm_num:referral_percent"),
            InlineKeyboardButton(f"تخفیف عمده ({bulk_min}+ / {bulk_pct}٪)", callback_data="adm_bulk_cfg"),
        ]
    )
    buttons.append(
        [
            InlineKeyboardButton(f"حد هشدار موجودی ({low_th})", callback_data="adm_num:low_stock_threshold"),
            InlineKeyboardButton(f"سقف فیش هم‌زمان ({max_pend})", callback_data="adm_num:max_pending_deposits"),
        ]
    )
    buttons.append(
        [
            InlineKeyboardButton(f"حداقل انتقال ({min_tr:,})", callback_data="adm_num:min_transfer"),
            InlineKeyboardButton("✏️ متن تعمیر و نگهداری", callback_data="adm_maint_msg"),
        ]
    )
    buttons.append([InlineKeyboardButton("🔙 بازگشت به پنل مدیریت", callback_data="adm_home")])

    await query.edit_message_text(
        "⚙️ <b>مدیریت و فعال/غیرفعال‌سازی قابلیت‌ها</b>\n"
        "برای فعال یا غیرفعال کردن هر قابلیت، کافی است روی دکمه آن کلیک کنید:",
        parse_mode=ParseMode.HTML,
        reply_markup=InlineKeyboardMarkup(buttons),
    )


async def show_admin_log_channel(query) -> None:
    log_ch = (await get_setting("log_channel", "")).strip()
    status = f"🟢 فعال — <code>{esc(log_ch)}</code>" if log_ch else "🔴 غیرفعال"
    buttons = [[InlineKeyboardButton("✏️ تنظیم / تغییر کانال لاگ", callback_data="adm_log_ch_set")]]
    if log_ch:
        buttons.append([InlineKeyboardButton("🔴 غیرفعال کردن کانال لاگ", callback_data="adm_log_ch_off")])
    buttons.append([InlineKeyboardButton("🔙 بازگشت به تنظیمات قابلیت‌ها", callback_data="adm_toggles")])
    await query.edit_message_text(
        f"📋 <b>تنظیمات کانال لاگ اختصاصی</b>\n\n"
        f"وضعیت فعلی: {status}\n"
        "گزارش خریدها، تایید/رد واریزی‌ها، کدهای هدیه، انتقال موجودی و تغییرات دستی به این کانال ارسال می‌شود.",
        parse_mode=ParseMode.HTML,
        reply_markup=InlineKeyboardMarkup(buttons),
    )


async def show_admin_categories(query) -> None:
    assert db_pool is not None
    async with db_pool.acquire() as conn:
        cats = await conn.fetch("SELECT id, name, is_active FROM categories ORDER BY id ASC")

    buttons = [[InlineKeyboardButton("➕ افزودن دسته‌بندی جدید", callback_data="adm_cat_add")]]
    for c in cats:
        icon = "🟢" if c["is_active"] else "🔴 مخفی"
        buttons.append([InlineKeyboardButton(f"{icon} | 📁 {c['name']}", callback_data=f"adm_cat_view:{c['id']}")])
    buttons.append([InlineKeyboardButton("🔙 بازگشت به پنل مدیریت", callback_data="adm_home")])

    await query.edit_message_text(
        "📂 <b>مدیریت دسته‌بندی‌ها</b>\nبرای ویرایش نام، مخفی‌سازی موقت یا حذف روی هر دسته‌بندی کلیک کنید:",
        parse_mode=ParseMode.HTML,
        reply_markup=InlineKeyboardMarkup(buttons),
    )


async def show_admin_category_detail(query, cat_id: int) -> None:
    assert db_pool is not None
    async with db_pool.acquire() as conn:
        c = await conn.fetchrow("SELECT * FROM categories WHERE id = $1", cat_id)
        if not c:
            await query.edit_message_text("دسته‌بندی یافت نشد.")
            return
        prod_cnt = await conn.fetchval("SELECT COUNT(*) FROM products WHERE category_id = $1", cat_id)

    status_fa = "🟢 فعال (نمایش در فروشگاه)" if c["is_active"] else "🔴 مخفی (موقتاً غیرفعال)"
    toggle_label = "👁 مخفی کردن موقت" if c["is_active"] else "✅ فعال کردن و نمایش"
    text = (
        f"📁 <b>دسته‌بندی: {esc(c['name'])}</b>\n"
        f"وضعیت: {status_fa}\n"
        f"📦 تعداد محصولات داخل آن: <b>{prod_cnt}</b>"
    )
    kb = InlineKeyboardMarkup(
        [
            [
                InlineKeyboardButton("✏️ ویرایش نام", callback_data=f"adm_cat_rename:{cat_id}"),
                InlineKeyboardButton(toggle_label, callback_data=f"adm_cat_toggle:{cat_id}"),
            ],
            [InlineKeyboardButton("🗑 حذف کامل دسته‌بندی", callback_data=f"adm_cat_del:{cat_id}")],
            [InlineKeyboardButton("🔙 بازگشت به دسته‌بندی‌ها", callback_data="adm_cats")],
        ]
    )
    await query.edit_message_text(text, parse_mode=ParseMode.HTML, reply_markup=kb)


async def show_admin_products(query) -> None:
    assert db_pool is not None
    async with db_pool.acquire() as conn:
        prods = await conn.fetch(
            """
            SELECT p.id, p.name, p.price, p.is_active, c.name AS cat_name,
                   COUNT(s.id) FILTER (WHERE s.is_sold = FALSE) AS stock_count
            FROM products p
            JOIN categories c ON c.id = p.category_id
            LEFT JOIN stock_items s ON s.product_id = p.id
            GROUP BY p.id, c.name
            ORDER BY p.id ASC
            """
        )

    buttons = [[InlineKeyboardButton("➕ افزودن محصول جدید", callback_data="adm_prod_add")]]
    for p in prods:
        icon = "🟢" if p["is_active"] else "🔴"
        label = f"{icon} {p['name']} ({p['cat_name']}) | موجودی: {p['stock_count']}"
        buttons.append([InlineKeyboardButton(label, callback_data=f"adm_prod_view:{p['id']}")])
    buttons.append([InlineKeyboardButton("🔙 بازگشت به پنل مدیریت", callback_data="adm_home")])

    await query.edit_message_text(
        "📦 <b>مدیریت محصولات و موجودی</b>\nبرای ویرایش، مخفی‌سازی موقت یا مدیریت انبار روی محصول کلیک کنید:",
        parse_mode=ParseMode.HTML,
        reply_markup=InlineKeyboardMarkup(buttons),
    )


async def show_admin_product_detail(query, prod_id: int) -> None:
    assert db_pool is not None
    async with db_pool.acquire() as conn:
        p = await conn.fetchrow(
            """
            SELECT p.*, c.name AS cat_name,
                   COUNT(s.id) FILTER (WHERE s.is_sold = FALSE) AS stock_avail,
                   COUNT(s.id) FILTER (WHERE s.is_sold = TRUE) AS stock_sold
            FROM products p
            JOIN categories c ON c.id = p.category_id
            LEFT JOIN stock_items s ON s.product_id = p.id
            WHERE p.id = $1
            GROUP BY p.id, c.name
            """,
            prod_id,
        )

    if not p:
        await query.edit_message_text("محصول یافت نشد.")
        return

    status_fa = "🟢 فعال (نمایش در فروشگاه)" if p["is_active"] else "🔴 مخفی (موقتاً غیرفعال)"
    toggle_label = "👁 مخفی کردن موقت" if p["is_active"] else "✅ فعال کردن و نمایش"
    text = (
        f"📦 <b>{esc(p['name'])}</b>\n"
        f"📁 دسته‌بندی: {esc(p['cat_name'])}\n"
        f"وضعیت: {status_fa}\n"
        f"💵 قیمت: <b>{fmt_price(p['price'])}</b>\n"
        f"📊 موجودی آماده فروش: <b>{p['stock_avail']}</b> | فروخته‌شده: <b>{p['stock_sold']}</b>\n"
        f"📝 توضیحات: {esc(p['description']) or 'ندارد'}"
    )
    kb = InlineKeyboardMarkup(
        [
            [
                InlineKeyboardButton("➕ افزودن موجودی (متن یا .txt)", callback_data=f"adm_stock_add:{prod_id}"),
                InlineKeyboardButton("➖ کاهش موجودی", callback_data=f"adm_stock_rem:{prod_id}"),
            ],
            [
                InlineKeyboardButton("✏️ ویرایش نام", callback_data=f"adm_prod_rename:{prod_id}"),
                InlineKeyboardButton("📝 ویرایش توضیحات", callback_data=f"adm_prod_desc_edit:{prod_id}"),
            ],
            [
                InlineKeyboardButton("💰 تغییر قیمت", callback_data=f"adm_prod_price:{prod_id}"),
                InlineKeyboardButton(toggle_label, callback_data=f"adm_prod_toggle:{prod_id}"),
            ],
            [InlineKeyboardButton("🗑 حذف کامل محصول", callback_data=f"adm_prod_del:{prod_id}")],
            [InlineKeyboardButton("🔙 بازگشت به محصولات", callback_data="adm_prods")],
        ]
    )
    await query.edit_message_text(text, parse_mode=ParseMode.HTML, reply_markup=kb)


async def show_admin_tickets(query) -> None:
    assert db_pool is not None
    async with db_pool.acquire() as conn:
        rows = await conn.fetch(
            """
            SELECT t.id, t.user_id, t.message, t.created_at, u.full_name
            FROM tickets t
            JOIN users u ON u.user_id = t.user_id
            WHERE t.status = 'open'
            ORDER BY t.id ASC
            LIMIT 15
            """
        )

    if not rows:
        kb = InlineKeyboardMarkup([[InlineKeyboardButton("🔙 بازگشت به پنل مدیریت", callback_data="adm_home")]])
        await query.edit_message_text("✅ هیچ تیکت باز و پاسخ‌داده‌نشده‌ای وجود ندارد.", reply_markup=kb)
        return

    buttons = []
    for r in rows:
        snippet = r["message"].replace("\n", " ")[:24]
        buttons.append([InlineKeyboardButton(f"#{r['id']} | {r['full_name']}: {snippet}", callback_data=f"adm_ticket_view:{r['id']}")])
    buttons.append([InlineKeyboardButton("🔙 بازگشت به پنل مدیریت", callback_data="adm_home")])

    await query.edit_message_text(
        f"📬 <b>صندوق تیکت‌های باز ({len(rows)})</b>\nبرای مشاهده متن کامل و پاسخ‌دهی روی تیکت کلیک کنید:",
        parse_mode=ParseMode.HTML,
        reply_markup=InlineKeyboardMarkup(buttons),
    )


async def show_admin_ticket_detail(query, ticket_id: int) -> None:
    assert db_pool is not None
    async with db_pool.acquire() as conn:
        t = await conn.fetchrow(
            """
            SELECT t.*, u.full_name, u.username
            FROM tickets t
            JOIN users u ON u.user_id = t.user_id
            WHERE t.id = $1
            """,
            ticket_id,
        )
    if not t:
        await query.edit_message_text("تیکت یافت نشد.")
        return

    username_str = f"@{t['username']}" if t["username"] else "ندارد"
    date_str = t["created_at"].strftime("%Y-%m-%d %H:%M")
    text = (
        f"💬 <b>تیکت #{t['id']}</b> ({date_str})\n"
        f"👤 کاربر: <b>{esc(t['full_name'])}</b> ({username_str} | <code>{t['user_id']}</code>)\n"
        f"وضعیت: <b>{esc(t['status'])}</b>\n\n"
        f"📝 متن پیام:\n{esc(t['message'])}"
    )
    kb = InlineKeyboardMarkup(
        [
            [
                InlineKeyboardButton("↩️ پاسخ به کاربر", callback_data=f"adm_ticket_reply:{t['id']}:{t['user_id']}"),
                InlineKeyboardButton("✅ بستن تیکت", callback_data=f"adm_ticket_close:{t['id']}"),
            ],
            [InlineKeyboardButton("🔙 بازگشت به صندوق تیکت‌ها", callback_data="adm_tickets")],
        ]
    )
    await query.edit_message_text(text, parse_mode=ParseMode.HTML, reply_markup=kb)


async def show_admin_gifts(query) -> None:
    assert db_pool is not None
    async with db_pool.acquire() as conn:
        rows = await conn.fetch(
            "SELECT id, code, amount FROM gift_cards WHERE is_redeemed = FALSE ORDER BY id DESC LIMIT 15"
        )
        total_unused = await conn.fetchval("SELECT COUNT(*) FROM gift_cards WHERE is_redeemed = FALSE")
        total_used = await conn.fetchval("SELECT COUNT(*) FROM gift_cards WHERE is_redeemed = TRUE")

    buttons = [[InlineKeyboardButton("➕ تولید کد شارژ / هدیه جدید", callback_data="adm_gift_create")]]
    for g in rows:
        buttons.append(
            [
                InlineKeyboardButton(f"🎁 {g['code']} ({fmt_price(g['amount'])})", callback_data="noop"),
                InlineKeyboardButton("🗑 حذف", callback_data=f"adm_gift_del:{g['id']}"),
            ]
        )
    buttons.append([InlineKeyboardButton("🔙 بازگشت به پنل مدیریت", callback_data="adm_home")])

    await query.edit_message_text(
        f"🎁 <b>مدیریت کدهای شارژ / کارت هدیه</b>\n"
        f"استفاده‌نشده: <b>{total_unused}</b> | استفاده‌شده: <b>{total_used}</b>\n"
        "(حداکثر ۱۵ کد فعال اخیر نمایش داده شده است)",
        parse_mode=ParseMode.HTML,
        reply_markup=InlineKeyboardMarkup(buttons),
    )


async def show_admin_discounts(query) -> None:
    assert db_pool is not None
    async with db_pool.acquire() as conn:
        rows = await conn.fetch("SELECT * FROM discount_codes ORDER BY id DESC")

    buttons = [[InlineKeyboardButton("➕ ساخت کد تخفیف جدید", callback_data="adm_disc_add")]]
    for d in rows:
        val_str = f"{d['value']}%" if d["discount_type"] == "percent" else fmt_price(d["value"])
        cap_str = f"{d['used_count']}/{d['max_uses']}" if d["max_uses"] is not None else f"{d['used_count']}/∞"
        buttons.append(
            [
                InlineKeyboardButton(f"🎟 {d['code']} ({val_str} | {cap_str})", callback_data="noop"),
                InlineKeyboardButton("🗑 حذف", callback_data=f"adm_disc_del:{d['id']}"),
            ]
        )
    buttons.append([InlineKeyboardButton("🔙 بازگشت به پنل مدیریت", callback_data="adm_home")])

    await query.edit_message_text(
        "🎟 <b>مدیریت کدهای تخفیف</b>\nهر کاربر از هر کد تخفیف حداکثر یک بار می‌تواند استفاده کند:",
        parse_mode=ParseMode.HTML,
        reply_markup=InlineKeyboardMarkup(buttons),
    )


async def show_admin_force_join(query) -> None:
    channel = (await get_setting("force_channel", "")).strip()
    link = (await get_setting("force_channel_link", "")).strip()
    status = f"🟢 فعال — <code>{esc(channel)}</code>" if channel else "🔴 غیرفعال"
    link_line = f"\n🔗 لینک عضویت: {esc(link)}" if link else ""

    text = (
        f"🔒 <b>تنظیمات عضویت اجباری کانال</b>\n\n"
        f"وضعیت فعلی: {status}{link_line}\n\n"
        "📌 نکته: برای کارکرد صحیح، ربات حتماً باید در کانال مورد نظر <b>ادمین</b> باشد."
    )
    buttons = [[InlineKeyboardButton("✏️ تنظیم / تغییر کانال", callback_data="adm_fjoin_set")]]
    if channel:
        buttons.append([InlineKeyboardButton("🔴 غیرفعال کردن عضویت اجباری", callback_data="adm_fjoin_off")])
    buttons.append([InlineKeyboardButton("🔙 بازگشت به پنل مدیریت", callback_data="adm_home")])

    await query.edit_message_text(text, parse_mode=ParseMode.HTML, reply_markup=InlineKeyboardMarkup(buttons))


async def show_admin_card_settings(query) -> None:
    card_number = await get_setting("card_number", DEFAULT_CARD_NUMBER)
    card_owner = await get_setting("card_owner", DEFAULT_CARD_OWNER)
    min_deposit = await get_int_setting("min_deposit", int(DEFAULT_MIN_DEPOSIT))

    text = (
        f"💳 <b>تنظیمات کارت به کارت</b>\n\n"
        f"شماره کارت فعلی: <code>{esc(card_number)}</code>\n"
        f"صاحب کارت: <b>{esc(card_owner)}</b>\n"
        f"حداقل مبلغ شارژ: <b>{fmt_price(min_deposit)}</b>"
    )
    kb = InlineKeyboardMarkup(
        [
            [InlineKeyboardButton("✏️ تغییر شماره کارت", callback_data="adm_set_card_num")],
            [InlineKeyboardButton("✏️ تغییر نام صاحب کارت", callback_data="adm_set_card_owner")],
            [InlineKeyboardButton("✏️ تغییر حداقل مبلغ شارژ", callback_data="adm_set_min_dep")],
            [InlineKeyboardButton("🔙 بازگشت به پنل مدیریت", callback_data="adm_home")],
        ]
    )
    await query.edit_message_text(text, parse_mode=ParseMode.HTML, reply_markup=kb)


async def show_admin_stats(query) -> None:
    assert db_pool is not None
    async with db_pool.acquire() as conn:
        total_users = await conn.fetchval("SELECT COUNT(*) FROM users")
        banned_users = await conn.fetchval("SELECT COUNT(*) FROM users WHERE is_banned = TRUE")
        total_orders = await conn.fetchval("SELECT COUNT(*) FROM orders")
        total_revenue = await conn.fetchval("SELECT COALESCE(SUM(total_price), 0) FROM orders")
        revenue_24h = await conn.fetchval(
            "SELECT COALESCE(SUM(total_price), 0) FROM orders WHERE created_at >= NOW() - INTERVAL '24 hours'"
        )
        orders_24h = await conn.fetchval(
            "SELECT COUNT(*) FROM orders WHERE created_at >= NOW() - INTERVAL '24 hours'"
        )
        total_deposits = await conn.fetchval(
            "SELECT COALESCE(SUM(COALESCE(approved_amount, amount)), 0) FROM deposits WHERE status = 'approved'"
        )
        pending_deposits = await conn.fetchval("SELECT COUNT(*) FROM deposits WHERE status = 'pending'")
        open_tickets = await conn.fetchval("SELECT COUNT(*) FROM tickets WHERE status = 'open'")
        total_transfers = await conn.fetchval("SELECT COUNT(*) FROM transfers")
        cat_count = await conn.fetchval("SELECT COUNT(*) FROM categories")
        prod_count = await conn.fetchval("SELECT COUNT(*) FROM products")
        avail_stock = await conn.fetchval("SELECT COUNT(*) FROM stock_items WHERE is_sold = FALSE")
        active_discs = await conn.fetchval("SELECT COUNT(*) FROM discount_codes WHERE is_active = TRUE")
        unused_gifts = await conn.fetchval("SELECT COUNT(*) FROM gift_cards WHERE is_redeemed = FALSE")

    text = (
        "📊 <b>آمار کلی فروشگاه</b>\n\n"
        f"👥 کل کاربران: <b>{total_users:,}</b> (مسدود: {banned_users})\n"
        f"🛍 کل سفارش‌ها: <b>{total_orders:,}</b>\n"
        f"💰 مجموع فروش کل: <b>{fmt_price(total_revenue)}</b>\n"
        f"⚡ فروش ۲۴ ساعت اخیر: <b>{fmt_price(revenue_24h)}</b> ({orders_24h} سفارش)\n\n"
        f"💳 مجموع شارژهای تاییدشده: <b>{fmt_price(total_deposits)}</b>\n"
        f"⏳ فیش‌های در انتظار: <b>{pending_deposits}</b> | 📬 تیکت‌های باز: <b>{open_tickets}</b>\n"
        f"💸 انتقال‌های موجودی: <b>{total_transfers}</b>\n\n"
        f"📁 دسته‌بندی‌ها: <b>{cat_count}</b> | 📦 محصولات: <b>{prod_count}</b>\n"
        f"🔑 موجودی آماده تحویل: <b>{avail_stock:,} عدد</b>\n"
        f"🎟 کد تخفیف فعال: <b>{active_discs}</b> | 🎁 کد هدیه فعال: <b>{unused_gifts}</b>"
    )
    kb = InlineKeyboardMarkup(
        [
            [InlineKeyboardButton("🔄 بروزرسانی آمار", callback_data="adm_stats")],
            [InlineKeyboardButton("🔙 بازگشت به پنل مدیریت", callback_data="adm_home")],
        ]
    )
    await query.edit_message_text(text, parse_mode=ParseMode.HTML, reply_markup=kb)


async def show_pending_deposits(query, context: ContextTypes.DEFAULT_TYPE) -> None:
    assert db_pool is not None
    async with db_pool.acquire() as conn:
        rows = await conn.fetch(
            """
            SELECT d.*, u.full_name, u.username
            FROM deposits d
            JOIN users u ON u.user_id = d.user_id
            WHERE d.status = 'pending'
            ORDER BY d.id ASC
            LIMIT 10
            """
        )

    if not rows:
        kb = InlineKeyboardMarkup([[InlineKeyboardButton("🔙 بازگشت به پنل مدیریت", callback_data="adm_home")]])
        await query.edit_message_text("✅ هیچ فیش در انتظار تاییدی وجود ندارد.", reply_markup=kb)
        return

    buttons = []
    for r in rows:
        label = f"#{r['id']} | {r['full_name']} | {fmt_price(r['amount'])}"
        buttons.append([InlineKeyboardButton(label, callback_data=f"adm_dep_show:{r['id']}")])
    buttons.append([InlineKeyboardButton("🔙 بازگشت به پنل مدیریت", callback_data="adm_home")])

    await query.edit_message_text(
        "🧾 <b>فیش‌های در انتظار تایید</b>\nبرای مشاهده فیش و تایید/رد روی آن کلیک کنید:",
        parse_mode=ParseMode.HTML,
        reply_markup=InlineKeyboardMarkup(buttons),
    )


async def render_admin_user_card(target_id: int) -> tuple[Optional[str], Optional[InlineKeyboardMarkup]]:
    assert db_pool is not None
    async with db_pool.acquire() as conn:
        target = await conn.fetchrow("SELECT * FROM users WHERE user_id = $1", target_id)
        if not target:
            return None, None
        order_cnt = await conn.fetchval("SELECT COUNT(*) FROM orders WHERE user_id = $1", target_id)
        dep_sum = await conn.fetchval(
            "SELECT COALESCE(SUM(COALESCE(approved_amount, amount)), 0) FROM deposits WHERE user_id = $1 AND status = 'approved'",
            target_id,
        )
        ref_cnt = await conn.fetchval("SELECT COUNT(*) FROM users WHERE referred_by = $1", target_id)

    status_fa = "⛔ مسدود" if target["is_banned"] else "🟢 فعال"
    ban_btn_label = "✅ رفع مسدودی" if target["is_banned"] else "⛔ مسدود کردن کاربر"
    username_str = f"@{target['username']}" if target["username"] else "ندارد"
    text = (
        f"👤 <b>اطلاعات کاربر</b>\n\n"
        f"نام: <b>{esc(target['full_name'])}</b> ({username_str})\n"
        f"🆔 آیدی: <code>{target_id}</code> | وضعیت: {status_fa}\n"
        f"📱 موبایل: <code>{esc(target['phone']) or 'ثبت نشده'}</code>\n"
        f"💰 موجودی فعلی: <b>{fmt_price(target['balance'])}</b>\n"
        f"🛍 تعداد سفارش‌ها: <b>{order_cnt}</b> | 💳 کل واریزی: <b>{fmt_price(dep_sum)}</b>\n"
        f"🤝 زیرمجموعه‌ها: <b>{ref_cnt}</b> (درآمد: {fmt_price(target['referral_earnings'])})"
    )
    kb = InlineKeyboardMarkup(
        [
            [
                InlineKeyboardButton("➕ افزایش موجودی", callback_data=f"adm_bal_add:{target_id}"),
                InlineKeyboardButton("➖ کسر موجودی", callback_data=f"adm_bal_sub:{target_id}"),
            ],
            [
                InlineKeyboardButton("📜 تاریخچه خرید و واریز", callback_data=f"adm_user_hist:{target_id}"),
                InlineKeyboardButton(ban_btn_label, callback_data=f"adm_user_ban:{target_id}"),
            ],
        ]
    )
    return text, kb


# ==============================================================================
# Callback Query Router
# ==============================================================================
async def on_callback(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    query = update.callback_query
    await query.answer()
    data = query.data or ""
    user_id = query.from_user.id

    if data == "noop":
        return

    user_row, _ = await upsert_user(query.from_user)
    if not await check_user_access(update, user_row):
        return

    if data == "check_join":
        allowed, _, _ = await is_user_joined(context.bot, user_id)
        if not allowed:
            await query.answer("هنوز عضو کانال نشده‌اید! لطفاً ابتدا عضو شوید.", show_alert=True)
            return
        await query.edit_message_text("✅ عضویت شما تایید شد! اکنون می‌توانید از فروشگاه استفاده کنید.")
        await query.message.reply_text(
            f"خوش آمدید <b>{esc(user_row['full_name'])}</b> 👋\n💰 موجودی فعلی: <b>{fmt_price(user_row['balance'])}</b>",
            parse_mode=ParseMode.HTML,
            reply_markup=await build_main_menu_kb(user_id),
        )
        return

    if not is_admin(user_id):
        if not await ensure_joined(update, context):
            return

    # --- User Shop & Wallet Callbacks ---
    if data == "shop_cats":
        await show_categories_for_user(update, context, edit=True)
        return

    if data.startswith("shop_cat:"):
        await show_products_in_category(query, int(data.split(":")[1]))
        return

    if data.startswith("shop_prod:"):
        await show_product_detail(query, int(data.split(":")[1]), user_id, context)
        return

    if data.startswith("notify_stock:"):
        if not await is_feature_enabled("feat_stock_notify"):
            await query.answer("اطلاع‌رسانی موجودی در حال حاضر غیرفعال است.", show_alert=True)
            return
        prod_id = int(data.split(":")[1])
        assert db_pool is not None
        async with db_pool.acquire() as conn:
            await conn.execute(
                "INSERT INTO stock_alerts (product_id, user_id) VALUES ($1, $2) ON CONFLICT DO NOTHING",
                prod_id,
                user_id,
            )
        await query.answer("🔔 ثبت شد! به محض شارژ شدن موجودی این محصول به شما پیام می‌دهیم.", show_alert=True)
        return

    if data.startswith("apply_disc:"):
        prod_id = int(data.split(":")[1])
        context.user_data["state"] = "user_enter_discount"
        context.user_data["draft"] = {"product_id": prod_id}
        await query.message.reply_text("🎟 لطفاً کد تخفیف خود را وارد کنید:", reply_markup=cancel_kb())
        return

    if data.startswith("clear_disc:"):
        prod_id = int(data.split(":")[1])
        context.user_data.pop("active_discount", None)
        await show_product_detail(query, prod_id, user_id, context)
        return

    if data.startswith("buy:"):
        _, prod_id_s, qty_s = data.split(":")
        await execute_purchase(query, context, int(prod_id_s), int(qty_s))
        return

    if data == "my_orders":
        await show_my_orders(query)
        return

    if data == "redeem_gift":
        if not await is_feature_enabled("feat_gift_card"):
            await query.answer("بخش کد شارژ / هدیه در حال حاضر غیرفعال است.", show_alert=True)
            return
        context.user_data["state"] = "user_redeem_gift"
        await query.message.reply_text(
            "🎁 لطفاً کد شارژ (کارت هدیه) خود را وارد کنید:",
            reply_markup=cancel_kb(),
        )
        return

    if data == "transfer_start":
        if not await is_feature_enabled("feat_transfer"):
            await query.answer("انتقال موجودی در حال حاضر غیرفعال است.", show_alert=True)
            return
        min_tr = await get_int_setting("min_transfer", 10000)
        context.user_data["state"] = "user_transfer_target"
        context.user_data["draft"] = {}
        await query.message.reply_text(
            f"💸 <b>انتقال موجودی به کاربر دیگر</b>\n\n"
            f"موجودی فعلی شما: <b>{fmt_price(user_row['balance'])}</b>\n"
            f"حداقل مبلغ انتقال: <b>{fmt_price(min_tr)}</b>\n\n"
            "لطفاً آیدی عددی یا <code>@username</code> کاربر گیرنده را وارد کنید:",
            parse_mode=ParseMode.HTML,
            reply_markup=cancel_kb(),
        )
        return

    if data.startswith("dep_quick:"):
        amount = int(data.split(":")[1])
        context.user_data["state"] = "deposit_receipt"
        context.user_data["draft"] = {"amount": amount}
        await query.edit_message_text(
            f"✅ مبلغ <b>{fmt_price(amount)}</b> انتخاب شد.\n\n"
            "حالا لطفاً <b>عکس فیش واریزی</b> یا <b>متن رسید / کد پیگیری</b> را ارسال کنید:",
            parse_mode=ParseMode.HTML,
        )
        return

    # --- Admin-Only Callbacks ---
    if not is_admin(user_id):
        await query.answer("شما دسترسی ادمین ندارید.", show_alert=True)
        return

    if data == "adm_home":
        await show_admin_panel(update, context, edit=True)
        return

    if data == "adm_toggles":
        await show_admin_toggles(query)
        return

    if data.startswith("adm_tog:"):
        key = data.split(":", 1)[1]
        if key in FEATURE_TOGGLES:
            cur = await is_feature_enabled(key)
            await set_setting(key, "0" if cur else "1")
        await show_admin_toggles(query)
        return

    if data == "adm_maint_msg":
        context.user_data["state"] = "adm_maint_msg"
        await query.message.reply_text("متن پیام حالت تعمیر و نگهداری را ارسال کنید:", reply_markup=cancel_kb())
        return

    if data == "adm_log_ch":
        await show_admin_log_channel(query)
        return

    if data == "adm_log_ch_set":
        context.user_data["state"] = "adm_log_ch_set"
        await query.message.reply_text(
            "یوزرنیم (@channel) یا آیدی عددی (-100...) کانال لاگ را وارد کنید:",
            reply_markup=cancel_kb(),
        )
        return

    if data == "adm_log_ch_off":
        await set_setting("log_channel", "")
        await show_admin_log_channel(query)
        return

    if data.startswith("adm_num:"):
        key = data.split(":", 1)[1]
        prompts = {
            "referral_percent": "درصد پورسانت زیرمجموعه‌گیری را وارد کنید (مثلاً 5):",
            "low_stock_threshold": "حد هشدار کمبود موجودی را وارد کنید (مثلاً 3):",
            "max_pending_deposits": "حداکثر تعداد فیش‌های هم‌زمان در انتظار برای هر کاربر (مثلاً 2):",
            "min_transfer": "حداقل مبلغ انتقال موجودی بین کاربران را به تومان وارد کنید (مثلاً 10000):",
        }
        if key in prompts:
            context.user_data["state"] = "adm_set_num_setting"
            context.user_data["draft"] = {"key": key}
            await query.message.reply_text(prompts[key], reply_markup=cancel_kb())
        return

    if data == "adm_bulk_cfg":
        context.user_data["state"] = "adm_bulk_min"
        context.user_data["draft"] = {}
        await query.message.reply_text(
            "حداقل تعداد خرید برای اعمال تخفیف عمده را وارد کنید (مثلاً 5):",
            reply_markup=cancel_kb(),
        )
        return

    if data == "adm_export_xlsx":
        await query.message.reply_text("⏳ در حال ساخت فایل گزارش اکسل...")
        buf = await generate_excel_report()
        today_str = datetime.datetime.now().strftime("%Y-%m-%d")
        await query.message.reply_document(
            document=buf,
            filename=f"shop_report_{today_str}.xlsx",
            caption="📊 گزارش کامل فروشگاه (سفارش‌ها، واریزی‌ها، انتقال‌ها، کاربران و موجودی انبار)",
        )
        return

    if data == "adm_backup_json":
        await query.message.reply_text("⏳ در حال تهیه فایل بک‌آپ کامل دیتابیس...")
        buf = await generate_json_backup()
        stamp = datetime.datetime.now().strftime("%Y-%m-%d_%H-%M")
        await query.message.reply_document(
            document=buf,
            filename=f"shop_backup_{stamp}.json",
            caption="💾 فایل بک‌آپ کامل دیتابیس (تمامی جداول فروشگاه)",
        )
        return

    # --- Categories Management (Full Edit + Hide) ---
    if data == "adm_cats":
        await show_admin_categories(query)
        return

    if data == "adm_cat_add":
        context.user_data["state"] = "adm_cat_add"
        await query.message.reply_text("نام دسته‌بندی جدید را وارد کنید:", reply_markup=cancel_kb())
        return

    if data.startswith("adm_cat_view:"):
        await show_admin_category_detail(query, int(data.split(":")[1]))
        return

    if data.startswith("adm_cat_rename:"):
        cat_id = int(data.split(":")[1])
        context.user_data["state"] = "adm_cat_rename"
        context.user_data["draft"] = {"category_id": cat_id}
        await query.message.reply_text("نام جدید دسته‌بندی را وارد کنید:", reply_markup=cancel_kb())
        return

    if data.startswith("adm_cat_toggle:"):
        cat_id = int(data.split(":")[1])
        assert db_pool is not None
        async with db_pool.acquire() as conn:
            await conn.execute("UPDATE categories SET is_active = NOT is_active WHERE id = $1", cat_id)
        await show_admin_category_detail(query, cat_id)
        return

    if data.startswith("adm_cat_del:"):
        cat_id = int(data.split(":")[1])
        assert db_pool is not None
        async with db_pool.acquire() as conn:
            await conn.execute("DELETE FROM categories WHERE id = $1", cat_id)
        await show_admin_categories(query)
        return

    # --- Products Management (Full Edit + Hide) ---
    if data == "adm_prods":
        await show_admin_products(query)
        return

    if data == "adm_prod_add":
        assert db_pool is not None
        async with db_pool.acquire() as conn:
            cats = await conn.fetch("SELECT id, name FROM categories ORDER BY id ASC")
        if not cats:
            await query.answer("ابتدا حداقل یک دسته‌بندی ایجاد کنید!", show_alert=True)
            return
        buttons = [
            [InlineKeyboardButton(f"📁 {c['name']}", callback_data=f"adm_prod_add_cat:{c['id']}")]
            for c in cats
        ]
        buttons.append([InlineKeyboardButton("🔙 بازگشت", callback_data="adm_prods")])
        await query.edit_message_text("دسته‌بندی محصول جدید را انتخاب کنید:", reply_markup=InlineKeyboardMarkup(buttons))
        return

    if data.startswith("adm_prod_add_cat:"):
        cat_id = int(data.split(":")[1])
        context.user_data["state"] = "adm_prod_name"
        context.user_data["draft"] = {"category_id": cat_id}
        await query.message.reply_text("نام محصول جدید را وارد کنید:", reply_markup=cancel_kb())
        return

    if data.startswith("adm_prod_view:"):
        await show_admin_product_detail(query, int(data.split(":")[1]))
        return

    if data.startswith("adm_prod_rename:"):
        prod_id = int(data.split(":")[1])
        context.user_data["state"] = "adm_prod_rename"
        context.user_data["draft"] = {"product_id": prod_id}
        await query.message.reply_text("نام جدید محصول را وارد کنید:", reply_markup=cancel_kb())
        return

    if data.startswith("adm_prod_desc_edit:"):
        prod_id = int(data.split(":")[1])
        context.user_data["state"] = "adm_prod_desc_edit"
        context.user_data["draft"] = {"product_id": prod_id}
        await query.message.reply_text(
            "توضیحات جدید محصول را وارد کنید (یا برای پاک کردن توضیحات `-` بفرستید):",
            reply_markup=cancel_kb(),
        )
        return

    if data.startswith("adm_prod_toggle:"):
        prod_id = int(data.split(":")[1])
        assert db_pool is not None
        async with db_pool.acquire() as conn:
            await conn.execute("UPDATE products SET is_active = NOT is_active WHERE id = $1", prod_id)
        await show_admin_product_detail(query, prod_id)
        return

    if data.startswith("adm_stock_add:"):
        prod_id = int(data.split(":")[1])
        context.user_data["state"] = "adm_stock_add"
        context.user_data["draft"] = {"product_id": prod_id}
        await query.message.reply_text(
            "کدها یا اکانت‌های محصول را به یکی از دو روش زیر ارسال کنید:\n\n"
            "1️⃣ به صورت <b>پیام متنی چندخطی</b>\n"
            "2️⃣ به صورت <b>فایل متنی (.txt)</b> برای لیست‌های طولانی\n\n"
            "📌 هر خط به عنوان یک عدد موجودی مجزا ذخیره می‌شود.",
            parse_mode=ParseMode.HTML,
            reply_markup=cancel_kb(),
        )
        return

    if data.startswith("adm_stock_rem:"):
        prod_id = int(data.split(":")[1])
        context.user_data["state"] = "adm_stock_rem"
        context.user_data["draft"] = {"product_id": prod_id}
        await query.message.reply_text(
            "چه تعداد از موجودی فروش‌نرفته این محصول کم شود؟\n"
            "عدد مورد نظر را وارد کنید (یا عبارت <code>all</code> را بفرستید تا کل موجودی پاک شود):",
            parse_mode=ParseMode.HTML,
            reply_markup=cancel_kb(),
        )
        return

    if data.startswith("adm_prod_price:"):
        prod_id = int(data.split(":")[1])
        context.user_data["state"] = "adm_prod_price"
        context.user_data["draft"] = {"product_id": prod_id}
        await query.message.reply_text("قیمت جدید محصول را به تومان وارد کنید:", reply_markup=cancel_kb())
        return

    if data.startswith("adm_prod_del:"):
        prod_id = int(data.split(":")[1])
        assert db_pool is not None
        async with db_pool.acquire() as conn:
            await conn.execute("DELETE FROM products WHERE id = $1", prod_id)
        await show_admin_products(query)
        return

    # --- Open Tickets Inbox ---
    if data == "adm_tickets":
        await show_admin_tickets(query)
        return

    if data.startswith("adm_ticket_view:"):
        await show_admin_ticket_detail(query, int(data.split(":")[1]))
        return

    if data.startswith("adm_ticket_close:"):
        ticket_id = int(data.split(":")[1])
        assert db_pool is not None
        async with db_pool.acquire() as conn:
            await conn.execute("UPDATE tickets SET status = 'closed' WHERE id = $1", ticket_id)
        await show_admin_tickets(query)
        return

    if data.startswith("adm_ticket_reply:"):
        _, ticket_id_s, target_uid_s = data.split(":")
        context.user_data["state"] = "adm_ticket_reply"
        context.user_data["draft"] = {"ticket_id": int(ticket_id_s), "target_user_id": int(target_uid_s)}
        await query.message.reply_text(
            f"پاسخ خود را برای تیکت <code>#{ticket_id_s}</code> بنویسید:",
            parse_mode=ParseMode.HTML,
            reply_markup=cancel_kb(),
        )
        return

    # --- Gift Cards Management ---
    if data == "adm_gifts":
        await show_admin_gifts(query)
        return

    if data == "adm_gift_create":
        context.user_data["state"] = "adm_gift_amount"
        context.user_data["draft"] = {}
        await query.message.reply_text("مبلغ هر کد شارژ (کارت هدیه) را به تومان وارد کنید:", reply_markup=cancel_kb())
        return

    if data.startswith("adm_gift_del:"):
        gift_id = int(data.split(":")[1])
        assert db_pool is not None
        async with db_pool.acquire() as conn:
            await conn.execute("DELETE FROM gift_cards WHERE id = $1 AND is_redeemed = FALSE", gift_id)
        await show_admin_gifts(query)
        return

    # --- Discount Codes ---
    if data == "adm_discs":
        await show_admin_discounts(query)
        return

    if data == "adm_disc_add":
        context.user_data["state"] = "adm_disc_code"
        context.user_data["draft"] = {}
        await query.message.reply_text(
            "متن کد تخفیف جدید را وارد کنید (مثلاً <code>OFF20</code>):",
            parse_mode=ParseMode.HTML,
            reply_markup=cancel_kb(),
        )
        return

    if data in ("adm_disc_type:percent", "adm_disc_type:fixed"):
        dtype = data.split(":")[1]
        draft = context.user_data.get("draft", {})
        draft["discount_type"] = dtype
        context.user_data["draft"] = draft
        context.user_data["state"] = "adm_disc_value"
        prompt = (
            "درصد تخفیف را وارد کنید (عددی بین ۱ تا ۱۰۰):"
            if dtype == "percent"
            else "مبلغ تخفیف را به تومان وارد کنید:"
        )
        await query.edit_message_text(prompt)
        return

    if data.startswith("adm_disc_del:"):
        disc_id = int(data.split(":")[1])
        assert db_pool is not None
        async with db_pool.acquire() as conn:
            await conn.execute("DELETE FROM discount_codes WHERE id = $1", disc_id)
        await show_admin_discounts(query)
        return

    if data == "adm_fjoin":
        await show_admin_force_join(query)
        return

    if data == "adm_fjoin_set":
        context.user_data["state"] = "adm_fjoin_channel"
        await query.message.reply_text(
            "یوزرنیم کانال (مثل <code>@mychannel</code>) یا آیدی عددی کانال خصوصی (مثل <code>-1001234567890</code>) را ارسال کنید:\n"
            "📌 مطمئن شوید ربات در کانال ادمین است.",
            parse_mode=ParseMode.HTML,
            reply_markup=cancel_kb(),
        )
        return

    if data == "adm_fjoin_off":
        await set_setting("force_channel", "")
        await set_setting("force_channel_link", "")
        await show_admin_force_join(query)
        return

    if data == "adm_card":
        await show_admin_card_settings(query)
        return

    if data == "adm_set_card_num":
        context.user_data["state"] = "adm_set_card_num"
        await query.message.reply_text("شماره کارت جدید را ارسال کنید:", reply_markup=cancel_kb())
        return

    if data == "adm_set_card_owner":
        context.user_data["state"] = "adm_set_card_owner"
        await query.message.reply_text("نام صاحب کارت جدید را ارسال کنید:", reply_markup=cancel_kb())
        return

    if data == "adm_set_min_dep":
        context.user_data["state"] = "adm_set_min_dep"
        await query.message.reply_text("حداقل مبلغ شارژ جدید را به تومان ارسال کنید:", reply_markup=cancel_kb())
        return

    if data == "adm_stats":
        await show_admin_stats(query)
        return

    if data == "adm_pending":
        await show_pending_deposits(query, context)
        return

    if data.startswith("adm_dep_show:"):
        dep_id = int(data.split(":")[1])
        assert db_pool is not None
        async with db_pool.acquire() as conn:
            dep = await conn.fetchrow("SELECT * FROM deposits WHERE id = $1", dep_id)
            if not dep:
                await query.answer("تراکنش یافت نشد.", show_alert=True)
                return
            u = await conn.fetchrow("SELECT * FROM users WHERE user_id = $1", dep["user_id"])
        await send_deposit_to_admins(
            context,
            dep["id"],
            u,
            dep["amount"],
            dep["receipt_file_id"],
            dep["receipt_type"],
            dep["receipt_text"],
        )
        return

    if data == "adm_user_bal":
        context.user_data["state"] = "adm_user_bal_id"
        await query.message.reply_text(
            "آیدی عددی یا <code>@username</code> کاربر مورد نظر را وارد کنید:",
            parse_mode=ParseMode.HTML,
            reply_markup=cancel_kb(),
        )
        return

    if data.startswith("adm_bal_add:") or data.startswith("adm_bal_sub:"):
        action, target_id_s = data.split(":")
        context.user_data["state"] = "adm_user_bal_amount"
        context.user_data["draft"] = {
            "target_user_id": int(target_id_s),
            "op": "add" if action == "adm_bal_add" else "sub",
        }
        verb = "افزایش" if action == "adm_bal_add" else "کسر"
        await query.message.reply_text(f"مبلغ {verb} موجودی را به تومان وارد کنید:", reply_markup=cancel_kb())
        return

    if data.startswith("adm_user_ban:"):
        target_id = int(data.split(":")[1])
        if is_admin(target_id):
            await query.answer("امکان مسدود کردن ادمین وجود ندارد.", show_alert=True)
            return
        assert db_pool is not None
        async with db_pool.acquire() as conn:
            new_state = await conn.fetchval(
                "UPDATE users SET is_banned = NOT is_banned WHERE user_id = $1 RETURNING is_banned",
                target_id,
            )
        card_text, card_kb = await render_admin_user_card(target_id)
        if card_text:
            await query.edit_message_text(card_text, parse_mode=ParseMode.HTML, reply_markup=card_kb)
        action_fa = "مسدود شد ⛔" if new_state else "رفع مسدودی شد ✅"
        await send_log(context.bot, f"👤 کاربر <code>{target_id}</code> توسط ادمین <code>{user_id}</code> {action_fa}.")
        return

    if data.startswith("adm_user_hist:"):
        target_id = int(data.split(":")[1])
        assert db_pool is not None
        async with db_pool.acquire() as conn:
            orders = await conn.fetch(
                "SELECT id, product_name, quantity, total_price, created_at FROM orders WHERE user_id = $1 ORDER BY id DESC LIMIT 5",
                target_id,
            )
            deps = await conn.fetch(
                "SELECT id, amount, approved_amount, status, created_at FROM deposits WHERE user_id = $1 ORDER BY id DESC LIMIT 5",
                target_id,
            )
        lines = [f"📜 <b>تاریخچه کاربر <code>{target_id}</code></b>\n", "<b>۵ سفارش اخیر:</b>"]
        if orders:
            for o in orders:
                lines.append(
                    f"• #{o['id']} | {esc(o['product_name'])} ×{o['quantity']} — {fmt_price(o['total_price'])}"
                )
        else:
            lines.append("• بدون سفارش")
        lines.append("\n<b>۵ واریزی اخیر:</b>")
        if deps:
            for d in deps:
                amt = d["approved_amount"] if d["approved_amount"] is not None else d["amount"]
                lines.append(f"• #{d['id']} | {fmt_price(amt)} ({d['status']})")
        else:
            lines.append("• بدون واریزی")
        await query.message.reply_text("\n".join(lines), parse_mode=ParseMode.HTML)
        return

    if data == "adm_broadcast":
        context.user_data["state"] = "adm_broadcast"
        await query.message.reply_text(
            "پیام همگانی خود را (متن یا عکس با کپشن) ارسال کنید تا برای همه کاربران فرستاده شود:",
            reply_markup=cancel_kb(),
        )
        return

    # --- Deposit Approval Callbacks ---
    if data.startswith("dep_ok:"):
        dep_id = int(data.split(":")[1])
        res = await approve_deposit_atomic(dep_id, user_id)
        if not res:
            await query.answer("این تراکنش قبلاً بررسی شده است.", show_alert=True)
            return

        status_line = f"\n\n✅ <b>تایید شد</b> ({fmt_price(res['amount'])}) توسط ادمین <code>{user_id}</code>"
        if query.message.caption is not None:
            await query.edit_message_caption(query.message.caption_html + status_line, parse_mode=ParseMode.HTML)
        else:
            await query.edit_message_text(query.message.text_html + status_line, parse_mode=ParseMode.HTML)

        await send_log(
            context.bot,
            f"✅ <b>شارژ کیف پول تایید شد</b> (#{dep_id})\n"
            f"👤 کاربر: <code>{res['user_id']}</code>\n"
            f"💵 مبلغ: <b>{fmt_price(res['amount'])}</b>\n"
            f"🛠 ادمین: <code>{user_id}</code>",
        )
        try:
            await context.bot.send_message(
                res["user_id"],
                f"✅ <b>واریز شما تایید شد!</b>\n\n"
                f"💵 مبلغ افزوده‌شده: <b>{fmt_price(res['amount'])}</b>\n"
                f"💰 موجودی فعلی شما: <b>{fmt_price(res['new_balance'])}</b>",
                parse_mode=ParseMode.HTML,
            )
        except TelegramError:
            pass
        return

    if data.startswith("dep_rej:"):
        dep_id = int(data.split(":")[1])
        target_user_id = await reject_deposit_atomic(dep_id, user_id)
        if not target_user_id:
            await query.answer("این تراکنش قبلاً بررسی شده است.", show_alert=True)
            return

        status_line = f"\n\n❌ <b>رد شد</b> توسط ادمین <code>{user_id}</code>"
        if query.message.caption is not None:
            await query.edit_message_caption(query.message.caption_html + status_line, parse_mode=ParseMode.HTML)
        else:
            await query.edit_message_text(query.message.text_html + status_line, parse_mode=ParseMode.HTML)

        await send_log(
            context.bot,
            f"❌ <b>فیش واریزی رد شد</b> (#{dep_id})\n👤 کاربر: <code>{target_user_id}</code> | 🛠 ادمین: <code>{user_id}</code>",
        )
        try:
            await context.bot.send_message(
                target_user_id,
                f"❌ درخواست شارژ کیف پول شماره <code>#{dep_id}</code> توسط مدیریت رد شد.\n"
                "در صورت وجود خطا، از بخش پشتیبانی پیام دهید.",
                parse_mode=ParseMode.HTML,
            )
        except TelegramError:
            pass
        return

    if data.startswith("dep_edit:"):
        dep_id = int(data.split(":")[1])
        context.user_data["state"] = "adm_dep_edit_amount"
        context.user_data["draft"] = {"deposit_id": dep_id}
        await query.message.reply_text(
            f"مبلغ واقعی واریزی برای تراکنش <code>#{dep_id}</code> را به تومان وارد کنید تا تایید و به موجودی کاربر اضافه شود:",
            parse_mode=ParseMode.HTML,
            reply_markup=cancel_kb(),
        )
        return


# ==============================================================================
# Message & State Machine Handler
# ==============================================================================
async def on_message(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    msg = update.effective_message
    if not msg:
        return

    user, _ = await upsert_user(update.effective_user)
    user_id = user["user_id"]
    if not await check_user_access(update, user):
        return

    if not is_admin(user_id):
        if not await ensure_joined(update, context):
            return

    text = (msg.text or "").strip()

    if text == BTN_CANCEL:
        await cmd_cancel(update, context)
        return

    if text == BTN_SHOP:
        clear_state(context)
        await show_categories_for_user(update, context, edit=False)
        return
    if text == BTN_DEPOSIT:
        await start_deposit(update, context)
        return
    if text == BTN_PROFILE:
        clear_state(context)
        await show_profile(update, context)
        return
    if text == BTN_REFERRAL:
        clear_state(context)
        await show_referral(update, context)
        return
    if text == BTN_SUPPORT:
        await start_support(update, context)
        return
    if text == BTN_ADMIN and is_admin(user_id):
        await show_admin_panel(update, context, edit=False)
        return

    state = context.user_data.get("state")
    draft = context.user_data.get("draft", {})

    if not state:
        await msg.reply_text(
            "از دکمه‌های منوی پایین استفاده کنید.",
            reply_markup=await build_main_menu_kb(user_id),
        )
        return

    assert db_pool is not None

    # --- User Gift Card Redeem ---
    if state == "user_redeem_gift":
        if not await is_feature_enabled("feat_gift_card"):
            clear_state(context)
            await msg.reply_text("بخش کد شارژ در حال حاضر غیرفعال است.", reply_markup=await build_main_menu_kb(user_id))
            return
        if not text:
            await msg.reply_text("لطفاً کد شارژ را وارد کنید:")
            return
        res, err = await redeem_gift_card_atomic(text, user_id)
        if err or not res:
            await msg.reply_text(f"❌ {err}\nکد دیگری وارد کنید یا انصراف بزنید:")
            return
        clear_state(context)
        await msg.reply_text(
            f"🎁 <b>کد شارژ با موفقیت اعمال شد!</b>\n\n"
            f"کد: <code>{esc(res['code'])}</code>\n"
            f"💵 مبلغ افزوده‌شده: <b>{fmt_price(res['amount'])}</b>\n"
            f"💰 موجودی فعلی شما: <b>{fmt_price(res['new_balance'])}</b>",
            parse_mode=ParseMode.HTML,
            reply_markup=await build_main_menu_kb(user_id),
        )
        await send_log(
            context.bot,
            f"🎁 <b>کد شارژ استفاده شد</b>\n"
            f"کد: <code>{esc(res['code'])}</code> | مبلغ: <b>{fmt_price(res['amount'])}</b>\n"
            f"👤 کاربر: <code>{user_id}</code>",
        )
        return

    # --- User-to-User Transfer States ---
    if state == "user_transfer_target":
        if not await is_feature_enabled("feat_transfer"):
            clear_state(context)
            await msg.reply_text("انتقال موجودی در حال حاضر غیرفعال است.", reply_markup=await build_main_menu_kb(user_id))
            return
        target_id: Optional[int] = None
        if text.startswith("@"):
            uname = text.lstrip("@").strip()
            async with db_pool.acquire() as conn:
                target_id = await conn.fetchval(
                    "SELECT user_id FROM users WHERE LOWER(username) = LOWER($1)", uname
                )
        else:
            target_id = parse_positive_int(text)

        if not target_id:
            await msg.reply_text("کاربر گیرنده یافت نشد! آیدی عددی یا @username معتبر وارد کنید:")
            return
        if target_id == user_id:
            await msg.reply_text("نمی‌توانید به حساب خودتان انتقال دهید. آیدی کاربر دیگری وارد کنید:")
            return
        async with db_pool.acquire() as conn:
            target = await conn.fetchrow("SELECT user_id, full_name FROM users WHERE user_id = $1", target_id)
        if not target:
            await msg.reply_text("این کاربر هنوز در ربات عضو نشده است (باید ابتدا /start بزند).")
            return
        draft["to_user_id"] = target_id
        draft["to_name"] = target["full_name"]
        context.user_data["draft"] = draft
        context.user_data["state"] = "user_transfer_amount"
        min_tr = await get_int_setting("min_transfer", 10000)
        await msg.reply_text(
            f"گیرنده: <b>{esc(target['full_name'])}</b> (<code>{target_id}</code>)\n"
            f"مبلغ مورد نظر برای انتقال را به تومان وارد کنید (حداقل {fmt_price(min_tr)}):",
            parse_mode=ParseMode.HTML,
        )
        return

    if state == "user_transfer_amount":
        amount = parse_positive_int(text)
        min_tr = await get_int_setting("min_transfer", 10000)
        if not amount or amount < min_tr:
            await msg.reply_text(f"لطفاً مبلغ معتبر و حداقل {fmt_price(min_tr)} وارد کنید:")
            return
        to_uid = draft["to_user_id"]
        res, err = await execute_transfer_atomic(user_id, to_uid, amount)
        clear_state(context)
        if err or not res:
            await msg.reply_text(f"❌ {err}", reply_markup=await build_main_menu_kb(user_id))
            return

        await msg.reply_text(
            f"✅ <b>انتقال موجودی با موفقیت انجام شد!</b>\n\n"
            f"🧾 شماره پیگیری: <code>#{res['transfer_id']}</code>\n"
            f"👤 گیرنده: <b>{esc(res['receiver_name'])}</b> (<code>{to_uid}</code>)\n"
            f"💵 مبلغ: <b>{fmt_price(amount)}</b>\n"
            f"💰 موجودی باقی‌مانده شما: <b>{fmt_price(res['new_sender_bal'])}</b>",
            parse_mode=ParseMode.HTML,
            reply_markup=await build_main_menu_kb(user_id),
        )
        await send_log(
            context.bot,
            f"💸 <b>انتقال موجودی بین کاربران (#{res['transfer_id']})</b>\n"
            f"از: <code>{user_id}</code> به: <code>{to_uid}</code>\n"
            f"💵 مبلغ: <b>{fmt_price(amount)}</b>",
        )
        try:
            await context.bot.send_message(
                to_uid,
                f"💸 <b>موجودی شما شارژ شد!</b>\n\n"
                f"کاربر <b>{esc(res['sender_name'])}</b> (<code>{user_id}</code>) مبلغ "
                f"<b>{fmt_price(amount)}</b> به کیف پول شما منتقل کرد.\n"
                f"💰 موجودی فعلی شما: <b>{fmt_price(res['new_receiver_bal'])}</b>",
                parse_mode=ParseMode.HTML,
            )
        except TelegramError:
            pass
        return

    # --- Phone Verification for Deposit ---
    if state == "verify_phone_for_deposit":
        if not msg.contact or msg.contact.user_id != user_id:
            await msg.reply_text("لطفاً فقط از طریق دکمه «اشتراک‌گذاری شماره موبایل» شماره خودتان را ارسال کنید.")
            return
        async with db_pool.acquire() as conn:
            await conn.execute(
                "UPDATE users SET phone = $1 WHERE user_id = $2",
                msg.contact.phone_number,
                user_id,
            )
        clear_state(context)
        await msg.reply_text("✅ شماره موبایل شما با موفقیت تایید شد!")
        await start_deposit(update, context)
        return

    # --- User Support Ticket ---
    if state == "user_support_ticket":
        content = msg.text or msg.caption or ""
        if not content:
            await msg.reply_text("لطفاً متن پیام پشتیبانی خود را ارسال کنید:")
            return
        async with db_pool.acquire() as conn:
            ticket_id = await conn.fetchval(
                "INSERT INTO tickets (user_id, message) VALUES ($1, $2) RETURNING id",
                user_id,
                content,
            )
        clear_state(context)
        await msg.reply_text(
            f"✅ تیکت شما با شماره <code>#{ticket_id}</code> ثبت و برای مدیریت ارسال شد.",
            parse_mode=ParseMode.HTML,
            reply_markup=await build_main_menu_kb(user_id),
        )
        username_str = f"@{user['username']}" if user["username"] else "ندارد"
        adm_text = (
            f"💬 <b>تیکت پشتیبانی جدید #{ticket_id}</b>\n\n"
            f"👤 کاربر: <b>{esc(user['full_name'])}</b> ({username_str} | <code>{user_id}</code>)\n"
            f"📝 پیام:\n{esc(content)}"
        )
        kb = InlineKeyboardMarkup(
            [[InlineKeyboardButton("↩️ پاسخ به کاربر", callback_data=f"adm_ticket_reply:{ticket_id}:{user_id}")]]
        )
        for admin_id in ADMIN_IDS:
            try:
                await context.bot.send_message(admin_id, adm_text, parse_mode=ParseMode.HTML, reply_markup=kb)
            except TelegramError:
                pass
        return

    # --- User Discount Code Entry ---
    if state == "user_enter_discount":
        if not text:
            await msg.reply_text("کد تخفیف را وارد کنید:")
            return
        disc, err = await validate_discount_for_user(text, user_id)
        if err or not disc:
            await msg.reply_text(f"❌ {err}\nکد دیگری وارد کنید یا انصراف بزنید:")
            return
        prod_id = draft.get("product_id")
        context.user_data["active_discount"] = disc["code"]
        clear_state(context)
        await msg.reply_text(
            f"✅ کد تخفیف <code>{esc(disc['code'])}</code> اعمال شد!",
            parse_mode=ParseMode.HTML,
            reply_markup=await build_main_menu_kb(user_id),
        )
        if prod_id:
            p_text, p_kb = await build_product_detail_payload(prod_id, user_id, context)
            if p_text:
                await msg.reply_text(p_text, parse_mode=ParseMode.HTML, reply_markup=p_kb)
        return

    # --- User Deposit States ---
    if state == "deposit_amount":
        amount = parse_positive_int(text)
        min_deposit = await get_int_setting("min_deposit", int(DEFAULT_MIN_DEPOSIT))
        if not amount or amount < min_deposit:
            await msg.reply_text(f"لطفاً مبلغ معتبر و حداقل {fmt_price(min_deposit)} را به عدد وارد کنید:")
            return
        context.user_data["state"] = "deposit_receipt"
        context.user_data["draft"] = {"amount": amount}
        await msg.reply_text(
            f"✅ مبلغ <b>{fmt_price(amount)}</b> ثبت شد.\n\n"
            "حالا لطفاً <b>عکس فیش واریزی</b> یا <b>متن رسید / کد پیگیری</b> را ارسال کنید:",
            parse_mode=ParseMode.HTML,
        )
        return

    if state == "deposit_receipt":
        amount = draft.get("amount")
        receipt_file_id = None
        receipt_type = None
        receipt_text = msg.caption or msg.text

        if msg.photo:
            receipt_file_id = msg.photo[-1].file_id
            receipt_type = "photo"
        elif msg.document:
            receipt_file_id = msg.document.file_id
            receipt_type = "document"
        elif not receipt_text:
            await msg.reply_text("لطفاً عکس فیش یا متن رسید واریز را ارسال کنید.")
            return

        async with db_pool.acquire() as conn:
            dep_id = await conn.fetchval(
                """
                INSERT INTO deposits (user_id, amount, receipt_file_id, receipt_type, receipt_text)
                VALUES ($1, $2, $3, $4, $5)
                RETURNING id
                """,
                user_id,
                amount,
                receipt_file_id,
                receipt_type,
                receipt_text,
            )

        clear_state(context)
        await msg.reply_text(
            f"✅ رسید شما با شماره پیگیری <code>#{dep_id}</code> ثبت شد و برای مدیریت ارسال گردید.\n"
            "به محض تایید واقعی بودن تراکنش، مبلغ به موجودی کیف پول شما اضافه و به شما اطلاع داده می‌شود.",
            parse_mode=ParseMode.HTML,
            reply_markup=await build_main_menu_kb(user_id),
        )
        await send_deposit_to_admins(
            context, dep_id, user, amount, receipt_file_id, receipt_type, receipt_text
        )
        return

    # --- Admin States ---
    if not is_admin(user_id):
        clear_state(context)
        return

    if state == "adm_gift_amount":
        amt = parse_positive_int(text)
        if not amt:
            await msg.reply_text("مبلغ معتبر به تومان وارد کنید:")
            return
        draft["amount"] = amt
        context.user_data["draft"] = draft
        context.user_data["state"] = "adm_gift_qty"
        await msg.reply_text("چه تعداد کد شارژ با این مبلغ تولید شود؟ (عددی بین ۱ تا ۵۰ وارد کنید):")
        return

    if state == "adm_gift_qty":
        qty = parse_positive_int(text)
        if not qty or qty > 50:
            await msg.reply_text("لطفاً عددی بین ۱ تا ۵۰ وارد کنید:")
            return
        amt = draft["amount"]
        codes: list[str] = []
        async with db_pool.acquire() as conn:
            for _ in range(qty):
                for _attempt in range(5):
                    code = generate_gift_code()
                    try:
                        await conn.execute(
                            "INSERT INTO gift_cards (code, amount, created_by) VALUES ($1, $2, $3)",
                            code,
                            amt,
                            user_id,
                        )
                        codes.append(code)
                        break
                    except asyncpg.UniqueViolationError:
                        continue
        clear_state(context)
        codes_str = "\n".join(f"<code>{c}</code>" for c in codes)
        await msg.reply_text(
            f"🎁 <b>{len(codes)} کد شارژ با مبلغ {fmt_price(amt)} ساخته شد:</b>\n\n{codes_str}",
            parse_mode=ParseMode.HTML,
            reply_markup=await build_main_menu_kb(user_id),
        )
        return

    if state == "adm_cat_rename":
        if not text:
            await msg.reply_text("نام جدید دسته‌بندی نمی‌تواند خالی باشد:")
            return
        cat_id = draft["category_id"]
        async with db_pool.acquire() as conn:
            try:
                await conn.execute("UPDATE categories SET name = $1 WHERE id = $2", text, cat_id)
            except asyncpg.UniqueViolationError:
                await msg.reply_text("دسته‌بندی دیگری با این نام وجود دارد. نام دیگری وارد کنید:")
                return
        clear_state(context)
        await msg.reply_text(
            f"✅ نام دسته‌بندی به <b>{esc(text)}</b> تغییر یافت.",
            parse_mode=ParseMode.HTML,
            reply_markup=await build_main_menu_kb(user_id),
        )
        return

    if state == "adm_prod_rename":
        if not text:
            await msg.reply_text("نام جدید محصول را وارد کنید:")
            return
        prod_id = draft["product_id"]
        async with db_pool.acquire() as conn:
            await conn.execute("UPDATE products SET name = $1 WHERE id = $2", text, prod_id)
        clear_state(context)
        await msg.reply_text(
            f"✅ نام محصول به <b>{esc(text)}</b> تغییر یافت.",
            parse_mode=ParseMode.HTML,
            reply_markup=await build_main_menu_kb(user_id),
        )
        return

    if state == "adm_prod_desc_edit":
        new_desc = "" if text == "-" else text
        prod_id = draft["product_id"]
        async with db_pool.acquire() as conn:
            await conn.execute("UPDATE products SET description = $1 WHERE id = $2", new_desc, prod_id)
        clear_state(context)
        await msg.reply_text(
            "✅ توضیحات محصول با موفقیت به‌روزرسانی شد.",
            reply_markup=await build_main_menu_kb(user_id),
        )
        return

    if state == "adm_maint_msg":
        if not text:
            await msg.reply_text("متن پیام نمی‌تواند خالی باشد:")
            return
        await set_setting("maintenance_msg", text)
        clear_state(context)
        await msg.reply_text(
            "✅ متن پیام حالت تعمیر و نگهداری ذخیره شد.",
            reply_markup=await build_main_menu_kb(user_id),
        )
        return

    if state == "adm_log_ch_set":
        ch = text.strip()
        if not (ch.startswith("@") or ch.lstrip("-").isdigit()):
            await msg.reply_text("فرمت نامعتبر است! یوزرنیم (@channel) یا آیدی عددی (-100...) وارد کنید:")
            return
        await set_setting("log_channel", ch)
        clear_state(context)
        await msg.reply_text(
            f"✅ کانال لاگ روی <code>{esc(ch)}</code> تنظیم شد.",
            parse_mode=ParseMode.HTML,
            reply_markup=await build_main_menu_kb(user_id),
        )
        return

    if state == "adm_set_num_setting":
        val = parse_positive_int(text)
        key = draft.get("key", "")
        if not val or (key == "referral_percent" and val > 100):
            await msg.reply_text("عدد معتبر وارد کنید:")
            return
        await set_setting(key, str(val))
        clear_state(context)
        await msg.reply_text(
            f"✅ مقدار جدید (<b>{val:,}</b>) با موفقیت ذخیره شد.",
            parse_mode=ParseMode.HTML,
            reply_markup=await build_main_menu_kb(user_id),
        )
        return

    if state == "adm_bulk_min":
        val = parse_positive_int(text)
        if not val or val < 2:
            await msg.reply_text("عدد حداقل ۲ وارد کنید:")
            return
        draft["bulk_min_qty"] = val
        context.user_data["draft"] = draft
        context.user_data["state"] = "adm_bulk_pct"
        await msg.reply_text("درصد تخفیف خرید عمده را وارد کنید (بین ۱ تا ۹۰):")
        return

    if state == "adm_bulk_pct":
        pct = parse_positive_int(text)
        if not pct or pct > 90:
            await msg.reply_text("عددی بین ۱ تا ۹۰ وارد کنید:")
            return
        await set_setting("bulk_min_qty", str(draft["bulk_min_qty"]))
        await set_setting("bulk_discount_percent", str(pct))
        clear_state(context)
        await msg.reply_text(
            f"✅ تخفیف عمده تنظیم شد: خرید <b>{draft['bulk_min_qty']} عدد به بالا</b> = <b>{pct}٪ تخفیف</b>.",
            parse_mode=ParseMode.HTML,
            reply_markup=await build_main_menu_kb(user_id),
        )
        return

    if state == "adm_ticket_reply":
        if not text:
            await msg.reply_text("متن پاسخ را وارد کنید:")
            return
        ticket_id = draft["ticket_id"]
        target_uid = draft["target_user_id"]
        async with db_pool.acquire() as conn:
            await conn.execute("UPDATE tickets SET status = 'answered' WHERE id = $1", ticket_id)
        clear_state(context)
        try:
            await context.bot.send_message(
                target_uid,
                f"📩 <b>پاسخ پشتیبانی به تیکت #{ticket_id}:</b>\n\n{esc(text)}",
                parse_mode=ParseMode.HTML,
            )
            await msg.reply_text(
                f"✅ پاسخ تیکت <code>#{ticket_id}</code> برای کاربر ارسال شد.",
                parse_mode=ParseMode.HTML,
                reply_markup=await build_main_menu_kb(user_id),
            )
        except TelegramError:
            await msg.reply_text(
                "❌ ارسال پاسخ ناموفق بود (ممکن است کاربر ربات را بلاک کرده باشد).",
                reply_markup=await build_main_menu_kb(user_id),
            )
        return

    if state == "adm_cat_add":
        if not text:
            await msg.reply_text("نام دسته‌بندی نمی‌تواند خالی باشد.")
            return
        async with db_pool.acquire() as conn:
            try:
                await conn.execute("INSERT INTO categories (name) VALUES ($1)", text)
            except asyncpg.UniqueViolationError:
                await msg.reply_text("این دسته‌بندی از قبل وجود دارد. نام دیگری وارد کنید:")
                return
        clear_state(context)
        await msg.reply_text(
            f"✅ دسته‌بندی <b>{esc(text)}</b> با موفقیت اضافه شد.",
            parse_mode=ParseMode.HTML,
            reply_markup=await build_main_menu_kb(user_id),
        )
        return

    if state == "adm_prod_name":
        if not text:
            await msg.reply_text("نام محصول را وارد کنید:")
            return
        draft["name"] = text
        context.user_data["draft"] = draft
        context.user_data["state"] = "adm_prod_desc"
        await msg.reply_text("توضیحات محصول را وارد کنید (یا برای بدون توضیح، یک خط تیره `-` بفرستید):")
        return

    if state == "adm_prod_desc":
        draft["description"] = "" if text == "-" else text
        context.user_data["draft"] = draft
        context.user_data["state"] = "adm_prod_price_new"
        await msg.reply_text("قیمت هر عدد از محصول را به تومان وارد کنید:")
        return

    if state == "adm_prod_price_new":
        price = parse_positive_int(text)
        if price is None:
            await msg.reply_text("لطفاً یک عدد معتبر برای قیمت (تومان) وارد کنید:")
            return
        async with db_pool.acquire() as conn:
            prod_id = await conn.fetchval(
                """
                INSERT INTO products (category_id, name, description, price)
                VALUES ($1, $2, $3, $4)
                RETURNING id
                """,
                draft["category_id"],
                draft["name"],
                draft["description"],
                price,
            )
        clear_state(context)
        kb = InlineKeyboardMarkup(
            [[InlineKeyboardButton("➕ افزودن موجودی (متن یا .txt)", callback_data=f"adm_stock_add:{prod_id}")]]
        )
        await msg.reply_text(
            f"✅ محصول <b>{esc(draft['name'])}</b> با قیمت <b>{fmt_price(price)}</b> ثبت شد.",
            parse_mode=ParseMode.HTML,
            reply_markup=await build_main_menu_kb(user_id),
        )
        await msg.reply_text("می‌توانید همین الان موجودی (کد/اکانت) برای آن اضافه کنید:", reply_markup=kb)
        return

    if state == "adm_stock_add":
        raw_content = ""
        if msg.document:
            fname = (msg.document.file_name or "").lower()
            if not (fname.endswith(".txt") or fname.endswith(".csv") or (msg.document.mime_type or "").startswith("text/")):
                await msg.reply_text("لطفاً فقط فایل متنی با پسوند `.txt` ارسال کنید:")
                return
            tg_file = await msg.document.get_file()
            data_bytes = await tg_file.download_as_bytearray()
            try:
                raw_content = data_bytes.decode("utf-8-sig")
            except UnicodeDecodeError:
                raw_content = data_bytes.decode("utf-8", errors="replace")
        elif msg.text:
            raw_content = msg.text
        else:
            await msg.reply_text("لطفاً لیست کدها را به صورت متن یا فایل `.txt` ارسال کنید:")
            return

        lines = [line.strip() for line in raw_content.splitlines() if line.strip()]
        if not lines:
            await msg.reply_text("هیچ خط معتبری در متن یا فایل یافت نشد. دوباره ارسال کنید:")
            return

        prod_id = draft["product_id"]
        dedup_enabled = await is_feature_enabled("feat_dedup_stock")
        skipped_dups = 0

        if dedup_enabled:
            seen_batch: set[str] = set()
            unique_batch: list[str] = []
            for item in lines:
                if item in seen_batch:
                    skipped_dups += 1
                else:
                    seen_batch.add(item)
                    unique_batch.append(item)
        else:
            unique_batch = lines

        async with db_pool.acquire() as conn:
            if dedup_enabled and unique_batch:
                existing_rows = await conn.fetch(
                    "SELECT content FROM stock_items WHERE product_id = $1 AND content = ANY($2::text[])",
                    prod_id,
                    unique_batch,
                )
                existing_set = {r["content"] for r in existing_rows}
                to_insert = [item for item in unique_batch if item not in existing_set]
                skipped_dups += len(unique_batch) - len(to_insert)
            else:
                to_insert = unique_batch

            if not to_insert:
                clear_state(context)
                await msg.reply_text(
                    f"⚠️ تمام <b>{len(lines):,}</b> کد ارسال‌شده تکراری بودند (قبلاً در انبار ثبت یا فروخته شده‌اند) و مورد جدیدی اضافه نشد.",
                    parse_mode=ParseMode.HTML,
                    reply_markup=await build_main_menu_kb(user_id),
                )
                return

            await conn.executemany(
                "INSERT INTO stock_items (product_id, content) VALUES ($1, $2)",
                [(prod_id, item) for item in to_insert],
            )
            total_avail = await conn.fetchval(
                "SELECT COUNT(*) FROM stock_items WHERE product_id = $1 AND is_sold = FALSE",
                prod_id,
            )
            prod_name = await conn.fetchval("SELECT name FROM products WHERE id = $1", prod_id)
            waiting_users = []
            if await is_feature_enabled("feat_stock_notify"):
                waiting_users = [
                    r["user_id"]
                    for r in await conn.fetch(
                        "DELETE FROM stock_alerts WHERE product_id = $1 RETURNING user_id",
                        prod_id,
                    )
                ]

        clear_state(context)
        dup_note = f"\n⚠️ تعداد <b>{skipped_dups:,}</b> کد تکراری (ثبت‌شده یا فروخته‌شده) حذف شد." if skipped_dups else ""
        notify_note = f"\n🔔 به <b>{len(waiting_users)}</b> کاربر منتظر اطلاع داده شد." if waiting_users else ""
        await msg.reply_text(
            f"✅ تعداد <b>{len(to_insert):,}</b> عدد موجودی جدید اضافه شد.{dup_note}\n"
            f"📊 موجودی فعلی محصول: <b>{total_avail:,} عدد</b>{notify_note}",
            parse_mode=ParseMode.HTML,
            reply_markup=await build_main_menu_kb(user_id),
        )

        if waiting_users:
            kb = InlineKeyboardMarkup(
                [[InlineKeyboardButton("🛒 مشاهده و خرید محصول", callback_data=f"shop_prod:{prod_id}")]]
            )
            for uid in waiting_users:
                try:
                    await context.bot.send_message(
                        uid,
                        f"🔔 <b>خبر خوب!</b>\nمحصول <b>{esc(prod_name)}</b> دوباره موجود شد.",
                        parse_mode=ParseMode.HTML,
                        reply_markup=kb,
                    )
                except TelegramError:
                    pass
                await asyncio.sleep(0.03)
        return

    if state == "adm_stock_rem":
        prod_id = draft["product_id"]
        async with db_pool.acquire() as conn:
            if text.lower() == "all":
                res = await conn.execute(
                    "DELETE FROM stock_items WHERE product_id = $1 AND is_sold = FALSE",
                    prod_id,
                )
            else:
                count = parse_positive_int(text)
                if not count:
                    await msg.reply_text("لطفاً یک عدد مثبت یا عبارت all وارد کنید:")
                    return
                res = await conn.execute(
                    """
                    DELETE FROM stock_items
                    WHERE id IN (
                        SELECT id FROM stock_items
                        WHERE product_id = $1 AND is_sold = FALSE
                        ORDER BY id DESC
                        LIMIT $2
                    )
                    """,
                    prod_id,
                    count,
                )
            total_avail = await conn.fetchval(
                "SELECT COUNT(*) FROM stock_items WHERE product_id = $1 AND is_sold = FALSE",
                prod_id,
            )
        deleted_count = int(res.split()[-1])
        clear_state(context)
        await msg.reply_text(
            f"✅ تعداد <b>{deleted_count}</b> عدد از موجودی کم شد.\n"
            f"📊 موجودی باقی‌مانده محصول: <b>{total_avail} عدد</b>",
            parse_mode=ParseMode.HTML,
            reply_markup=await build_main_menu_kb(user_id),
        )
        return

    if state == "adm_prod_price":
        price = parse_positive_int(text)
        if price is None:
            await msg.reply_text("لطفاً قیمت معتبر به تومان وارد کنید:")
            return
        prod_id = draft["product_id"]
        async with db_pool.acquire() as conn:
            await conn.execute("UPDATE products SET price = $1 WHERE id = $2", price, prod_id)
        clear_state(context)
        await msg.reply_text(
            f"✅ قیمت محصول به <b>{fmt_price(price)}</b> تغییر یافت.",
            parse_mode=ParseMode.HTML,
            reply_markup=await build_main_menu_kb(user_id),
        )
        return

    if state == "adm_disc_code":
        code = text.strip().upper().replace(" ", "")
        if not code:
            await msg.reply_text("کد تخفیف معتبر وارد کنید:")
            return
        draft["code"] = code
        context.user_data["draft"] = draft
        context.user_data["state"] = "adm_disc_type_wait"
        kb = InlineKeyboardMarkup(
            [
                [
                    InlineKeyboardButton("درصدی (%)", callback_data="adm_disc_type:percent"),
                    InlineKeyboardButton("مبلغ ثابت (تومان)", callback_data="adm_disc_type:fixed"),
                ]
            ]
        )
        await msg.reply_text(
            f"نوع کد تخفیف <code>{esc(code)}</code> را انتخاب کنید:",
            parse_mode=ParseMode.HTML,
            reply_markup=kb,
        )
        return

    if state == "adm_disc_value":
        val = parse_positive_int(text)
        dtype = draft.get("discount_type")
        if not val or (dtype == "percent" and val > 100):
            await msg.reply_text("لطفاً مقدار معتبر وارد کنید (برای درصدی بین ۱ تا ۱۰۰):")
            return
        draft["value"] = val
        context.user_data["draft"] = draft
        context.user_data["state"] = "adm_disc_max_uses"
        await msg.reply_text("حداکثر تعداد کل استفاده‌کنندگان را وارد کنید (برای نامحدود عدد 0 بفرستید):")
        return

    if state == "adm_disc_max_uses":
        max_u = parse_non_negative_int(text)
        if max_u is None:
            await msg.reply_text("یک عدد معتبر وارد کنید (0 برای نامحدود):")
            return
        max_uses_db = None if max_u == 0 else max_u
        async with db_pool.acquire() as conn:
            try:
                await conn.execute(
                    """
                    INSERT INTO discount_codes (code, discount_type, value, max_uses)
                    VALUES ($1, $2, $3, $4)
                    """,
                    draft["code"],
                    draft["discount_type"],
                    draft["value"],
                    max_uses_db,
                )
            except asyncpg.UniqueViolationError:
                clear_state(context)
                await msg.reply_text("این کد تخفیف از قبل وجود دارد.", reply_markup=await build_main_menu_kb(user_id))
                return
        clear_state(context)
        val_str = f"{draft['value']}%" if draft["discount_type"] == "percent" else fmt_price(draft["value"])
        cap_str = "نامحدود" if max_uses_db is None else f"{max_uses_db} نفر"
        await msg.reply_text(
            f"✅ کد تخفیف <code>{esc(draft['code'])}</code> ({val_str} | ظرفیت: {cap_str}) ساخته شد.",
            parse_mode=ParseMode.HTML,
            reply_markup=await build_main_menu_kb(user_id),
        )
        return

    if state == "adm_fjoin_channel":
        ch = text.strip()
        if not (ch.startswith("@") or ch.lstrip("-").isdigit()):
            await msg.reply_text("فرمت نامعتبر است! یوزرنیم با @ (مثل @mychannel) یا آیدی عددی (-100...) وارد کنید:")
            return
        if ch.startswith("@"):
            await set_setting("force_channel", ch)
            await set_setting("force_channel_link", f"https://t.me/{ch.lstrip('@')}")
            clear_state(context)
            await msg.reply_text(
                f"✅ عضویت اجباری برای کانال <code>{esc(ch)}</code> فعال شد.",
                parse_mode=ParseMode.HTML,
                reply_markup=await build_main_menu_kb(user_id),
            )
            return
        draft["channel_id"] = ch
        context.user_data["draft"] = draft
        context.user_data["state"] = "adm_fjoin_link"
        await msg.reply_text("لینک دعوت کانال خصوصی (https://t.me/...) را ارسال کنید:")
        return

    if state == "adm_fjoin_link":
        if not text.startswith("http"):
            await msg.reply_text("لطفاً یک لینک معتبر (شروع با https://) ارسال کنید:")
            return
        await set_setting("force_channel", draft["channel_id"])
        await set_setting("force_channel_link", text)
        clear_state(context)
        await msg.reply_text(
            f"✅ عضویت اجباری برای کانال <code>{esc(draft['channel_id'])}</code> با لینک دعوت فعال شد.",
            parse_mode=ParseMode.HTML,
            reply_markup=await build_main_menu_kb(user_id),
        )
        return

    if state == "adm_set_card_num":
        if not text:
            await msg.reply_text("شماره کارت معتبر وارد کنید:")
            return
        await set_setting("card_number", text)
        clear_state(context)
        await msg.reply_text(
            f"✅ شماره کارت به <code>{esc(text)}</code> تغییر یافت.",
            parse_mode=ParseMode.HTML,
            reply_markup=await build_main_menu_kb(user_id),
        )
        return

    if state == "adm_set_card_owner":
        if not text:
            await msg.reply_text("نام صاحب کارت را وارد کنید:")
            return
        await set_setting("card_owner", text)
        clear_state(context)
        await msg.reply_text(
            f"✅ نام صاحب کارت به <b>{esc(text)}</b> تغییر یافت.",
            parse_mode=ParseMode.HTML,
            reply_markup=await build_main_menu_kb(user_id),
        )
        return

    if state == "adm_set_min_dep":
        val = parse_positive_int(text)
        if not val:
            await msg.reply_text("عدد معتبر به تومان وارد کنید:")
            return
        await set_setting("min_deposit", str(val))
        clear_state(context)
        await msg.reply_text(
            f"✅ حداقل مبلغ شارژ به <b>{fmt_price(val)}</b> تغییر یافت.",
            parse_mode=ParseMode.HTML,
            reply_markup=await build_main_menu_kb(user_id),
        )
        return

    if state == "adm_dep_edit_amount":
        new_amount = parse_positive_int(text)
        if not new_amount:
            await msg.reply_text("لطفاً مبلغ معتبر به تومان وارد کنید:")
            return
        dep_id = draft["deposit_id"]
        res = await approve_deposit_atomic(dep_id, user_id, override_amount=new_amount)
        clear_state(context)
        if not res:
            await msg.reply_text("این تراکنش قبلاً بررسی شده است.", reply_markup=await build_main_menu_kb(user_id))
            return
        await msg.reply_text(
            f"✅ تراکنش <code>#{dep_id}</code> با مبلغ ویرایش‌شده <b>{fmt_price(res['amount'])}</b> تایید شد.\n"
            f"موجودی جدید کاربر: <b>{fmt_price(res['new_balance'])}</b>",
            parse_mode=ParseMode.HTML,
            reply_markup=await build_main_menu_kb(user_id),
        )
        await send_log(
            context.bot,
            f"✅ <b>شارژ کیف پول با ویرایش مبلغ تایید شد</b> (#{dep_id})\n"
            f"👤 کاربر: <code>{res['user_id']}</code> | 💵 مبلغ: <b>{fmt_price(res['amount'])}</b>",
        )
        try:
            await context.bot.send_message(
                res["user_id"],
                f"✅ <b>واریز شما با مبلغ {fmt_price(res['amount'])} تایید شد!</b>\n"
                f"💰 موجودی فعلی شما: <b>{fmt_price(res['new_balance'])}</b>",
                parse_mode=ParseMode.HTML,
            )
        except TelegramError:
            pass
        return

    if state == "adm_user_bal_id":
        target_id: Optional[int] = None
        if text.startswith("@"):
            uname = text.lstrip("@").strip()
            async with db_pool.acquire() as conn:
                target_id = await conn.fetchval(
                    "SELECT user_id FROM users WHERE LOWER(username) = LOWER($1)", uname
                )
        else:
            target_id = parse_positive_int(text)

        if not target_id:
            await msg.reply_text("کاربری با این آیدی یا یوزرنیم یافت نشد. دوباره وارد کنید:")
            return
        card_text, card_kb = await render_admin_user_card(target_id)
        if not card_text:
            await msg.reply_text("این کاربر در دیتابیس ثبت نشده است (باید ابتدا /start زده باشد).")
            return
        clear_state(context)
        await msg.reply_text("کاربر یافت شد:", reply_markup=await build_main_menu_kb(user_id))
        await msg.reply_text(card_text, parse_mode=ParseMode.HTML, reply_markup=card_kb)
        return

    if state == "adm_user_bal_amount":
        amount = parse_positive_int(text)
        if not amount:
            await msg.reply_text("مبلغ معتبر به تومان وارد کنید:")
            return
        target_id = draft["target_user_id"]
        op = draft["op"]
        delta = amount if op == "add" else -amount
        async with db_pool.acquire() as conn:
            new_bal = await conn.fetchval(
                """
                UPDATE users
                SET balance = GREATEST(0, balance + $1)
                WHERE user_id = $2
                RETURNING balance
                """,
                delta,
                target_id,
            )
        clear_state(context)
        action_fa = "افزایش یافت" if op == "add" else "کسر شد"
        await msg.reply_text(
            f"✅ مبلغ <b>{fmt_price(amount)}</b> برای کاربر <code>{target_id}</code> {action_fa}.\n"
            f"💰 موجودی جدید: <b>{fmt_price(new_bal)}</b>",
            parse_mode=ParseMode.HTML,
            reply_markup=await build_main_menu_kb(user_id),
        )
        await send_log(
            context.bot,
            f"💳 <b>تغییر دستی موجودی</b>\n👤 کاربر: <code>{target_id}</code>\n"
            f"مبلغ: <b>{'+' if op == 'add' else '-'}{fmt_price(amount)}</b> | موجودی جدید: <b>{fmt_price(new_bal)}</b>\n"
            f"🛠 ادمین: <code>{user_id}</code>",
        )
        try:
            await context.bot.send_message(
                target_id,
                f"💳 موجودی کیف پول شما توسط مدیریت به میزان <b>{fmt_price(amount)}</b> {action_fa}.\n"
                f"💰 موجودی فعلی: <b>{fmt_price(new_bal)}</b>",
                parse_mode=ParseMode.HTML,
            )
        except TelegramError:
            pass
        return

    if state == "adm_broadcast":
        clear_state(context)
        async with db_pool.acquire() as conn:
            user_ids = [r["user_id"] for r in await conn.fetch("SELECT user_id FROM users WHERE is_banned = FALSE")]

        status_msg = await msg.reply_text(
            f"⏳ در حال ارسال پیام همگانی به {len(user_ids)} کاربر...",
            reply_markup=await build_main_menu_kb(user_id),
        )
        sent = 0
        failed = 0
        for uid in user_ids:
            try:
                await context.bot.copy_message(
                    chat_id=uid,
                    from_chat_id=msg.chat_id,
                    message_id=msg.message_id,
                )
                sent += 1
            except (Forbidden, TelegramError):
                failed += 1
            await asyncio.sleep(0.05)

        await status_msg.edit_text(
            f"📢 <b>ارسال همگانی به پایان رسید</b>\n\n"
            f"✅ موفق: <b>{sent}</b>\n"
            f"❌ ناموفق (بلاک یا خطا): <b>{failed}</b>",
            parse_mode=ParseMode.HTML,
        )
        return


# ==============================================================================
# FastAPI Lifespan & Railway Startup
# ==============================================================================
def build_ptb_app() -> Application:
    if not BOT_TOKEN:
        raise RuntimeError("Neither TELEGRAM_BOT_TOKEN nor BOT_TOKEN is set.")
    application = Application.builder().token(BOT_TOKEN).build()
    application.add_handler(CommandHandler("start", cmd_start))
    application.add_handler(CommandHandler("cancel", cmd_cancel))
    application.add_handler(CallbackQueryHandler(on_callback))
    application.add_handler(MessageHandler(filters.ALL & ~filters.COMMAND, on_message))
    return application


@asynccontextmanager
async def lifespan(_: FastAPI):
    global db_pool, ptb_app
    db_pool = await init_db()
    ptb_app = build_ptb_app()
    await ptb_app.initialize()
    await ptb_app.bot.delete_webhook(drop_pending_updates=True)
    await ptb_app.start()
    await ptb_app.updater.start_polling(drop_pending_updates=True)
    logger.info("Telegram shop bot polling started inside FastAPI lifespan.")
    try:
        yield
    finally:
        logger.info("Shutting down Telegram shop bot...")
        if ptb_app is not None:
            if ptb_app.updater and ptb_app.updater.running:
                await ptb_app.updater.stop()
            await ptb_app.stop()
            await ptb_app.shutdown()
        if db_pool is not None:
            await db_pool.close()


app = FastAPI(title="Telegram Shop Bot", lifespan=lifespan)


@app.get("/")
@app.get("/health")
async def healthcheck():
    return {"status": "ok", "service": "telegram-shop-bot"}


if __name__ == "__main__":
    import uvicorn

    port = int(os.getenv("PORT", "8000"))
    uvicorn.run("main:app", host="0.0.0.0", port=port)
