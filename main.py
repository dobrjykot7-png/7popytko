import asyncio
import io
import logging
import os
import sqlite3
import tempfile
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from pathlib import Path
from statistics import mean
from typing import Any, Optional
from zoneinfo import ZoneInfo

import aiosqlite
from aiogram import Bot, Dispatcher, F, Router
from aiogram.client.default import DefaultBotProperties
from aiogram.enums import ParseMode
from aiogram.exceptions import TelegramBadRequest, TelegramForbiddenError
from aiogram.filters import Command, CommandStart
from aiogram.types import (
    BufferedInputFile,
    CallbackQuery,
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    KeyboardButton,
    Message,
    ReplyKeyboardMarkup,
)
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from PIL import Image, ImageDraw, ImageFont

MSK = ZoneInfo("Europe/Moscow")
UTC = ZoneInfo("UTC")

BOT_TOKEN = os.getenv("BOT_TOKEN") or os.getenv("TELEGRAM_BOT_TOKEN") or os.getenv("API_TOKEN")
if not BOT_TOKEN:
    raise RuntimeError("BotHost не передал BOT_TOKEN. Укажите Bot Token в настройках Telegram-бота на BotHost.ru")

if Path("/app").exists():
    DATA_DIR = Path("/app/data")
else:
    DATA_DIR = Path(__file__).resolve().parent / "data"
DATA_DIR.mkdir(parents=True, exist_ok=True)
DB_PATH = Path(os.getenv("DATABASE_PATH", str(DATA_DIR / "wellness.db")))
DB_PATH.parent.mkdir(parents=True, exist_ok=True)

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(name)s | %(message)s",
)
log = logging.getLogger("wellness_bot")

router = Router()

QUESTIONS = [
    ("sleep_quality", "1/10. Качество сна", "1 — совсем не спал\n10 — идеальный сон", "scale"),
    ("previous_load", "2/10. Нагрузка предыдущего дня", "1 — не нагружался\n10 — невыносимо тяжело", "scale"),
    ("recovery", "3/10. Восстановление", "1 — не восстановился совсем\n10 — свеж и полон сил", "scale"),
    ("muscle_upper", "4/10. Мышечные боли — верх", "1 — никакой загруженности\n10 — не прикоснуться к мышце", "scale"),
    ("muscle_lower", "5/10. Мышечные боли — низ", "1 — никакой загруженности\n10 — не прикоснуться к мышце", "scale"),
    ("emotional", "6/10. Эмоциональное состояние", "1 — апатия, раздражение\n10 — всё отлично", "scale"),
    ("readiness", "7/10. Готовность к тренировке", "1 — совсем не готов\n10 — полная готовность", "scale"),
    ("illness", "8/10. Симптомы заболевания", "Выберите «Да» или «Нет»", "yesno"),
    ("injury", "9/10. Травмы", "Выберите «Да» или «Нет»", "yesno"),
    ("weight", "10/10. Вес", "Введите число в кг, например: 96.8", "weight"),
]

SCORE_FIELDS = ["sleep_quality", "previous_load", "recovery", "muscle_upper", "muscle_lower", "emotional", "readiness"]
POSITIVE_FIELDS = ["sleep_quality", "recovery", "emotional", "readiness"]
NEGATIVE_FIELDS = ["previous_load", "muscle_upper", "muscle_lower"]

MAIN_KB = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="📝 Пройти опрос"), KeyboardButton(text="📊 Моя статистика")],
        [KeyboardButton(text="🪪 Моя карточка"), KeyboardButton(text="📅 Календарь")],
        [KeyboardButton(text="ℹ️ Помощь")],
    ],
    resize_keyboard=True,
)

COACH_KB = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="📋 Сегодня"), KeyboardButton(text="🚨 Риски")],
        [KeyboardButton(text="📈 Команда"), KeyboardButton(text="👤 Спортсмены")],
        [KeyboardButton(text="📥 Excel за сегодня"), KeyboardButton(text="📦 Все данные")],
        [KeyboardButton(text="🧑‍🏫 Тренеры"), KeyboardButton(text="⬅️ Обычное меню")],
    ],
    resize_keyboard=True,
)


def now_msk() -> datetime:
    return datetime.now(MSK)


def today_str() -> str:
    return now_msk().date().isoformat()


def scale_keyboard(q_index: int) -> InlineKeyboardMarkup:
    rows = []
    for start in (1, 6):
        rows.append([
            InlineKeyboardButton(text=str(v), callback_data=f"ans:{q_index}:{v}")
            for v in range(start, start + 5)
        ])
    return InlineKeyboardMarkup(inline_keyboard=rows)


def yesno_keyboard(q_index: int) -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(inline_keyboard=[[
        InlineKeyboardButton(text="✅ Да", callback_data=f"ans:{q_index}:1"),
        InlineKeyboardButton(text="❌ Нет", callback_data=f"ans:{q_index}:0"),
    ]])


def compact_date(d: str) -> str:
    try:
        return datetime.strptime(d, "%Y-%m-%d").strftime("%d.%m.%Y")
    except ValueError:
        return d


async def db_execute(query: str, params: tuple = ()) -> None:
    async with aiosqlite.connect(DB_PATH, timeout=10) as db:
        await db.execute("PRAGMA foreign_keys=ON")
        await db.execute("PRAGMA busy_timeout=10000")
        await db.execute(query, params)
        await db.commit()


async def db_fetchone(query: str, params: tuple = ()) -> Optional[dict]:
    async with aiosqlite.connect(DB_PATH, timeout=10) as db:
        db.row_factory = aiosqlite.Row
        await db.execute("PRAGMA foreign_keys=ON")
        async with db.execute(query, params) as cur:
            row = await cur.fetchone()
            return dict(row) if row else None


async def db_fetchall(query: str, params: tuple = ()) -> list[dict]:
    async with aiosqlite.connect(DB_PATH, timeout=10) as db:
        db.row_factory = aiosqlite.Row
        await db.execute("PRAGMA foreign_keys=ON")
        async with db.execute(query, params) as cur:
            rows = await cur.fetchall()
            return [dict(r) for r in rows]


async def init_db() -> None:
    async with aiosqlite.connect(DB_PATH, timeout=10) as db:
        await db.executescript("""
        PRAGMA journal_mode=WAL;
        PRAGMA foreign_keys=ON;
        CREATE TABLE IF NOT EXISTS users (
            telegram_id INTEGER PRIMARY KEY,
            full_name TEXT NOT NULL,
            username TEXT,
            is_coach INTEGER NOT NULL DEFAULT 0,
            active INTEGER NOT NULL DEFAULT 1,
            registered_at TEXT NOT NULL,
            last_seen_at TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS surveys (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            telegram_id INTEGER NOT NULL,
            survey_date TEXT NOT NULL,
            sleep_quality INTEGER NOT NULL,
            previous_load INTEGER NOT NULL,
            recovery INTEGER NOT NULL,
            muscle_upper INTEGER NOT NULL,
            muscle_lower INTEGER NOT NULL,
            emotional INTEGER NOT NULL,
            readiness INTEGER NOT NULL,
            illness INTEGER NOT NULL,
            injury INTEGER NOT NULL,
            weight REAL NOT NULL,
            wellness_score REAL NOT NULL,
            risk_score INTEGER NOT NULL,
            risk_level TEXT NOT NULL,
            completed_at TEXT NOT NULL,
            UNIQUE(telegram_id, survey_date),
            FOREIGN KEY (telegram_id) REFERENCES users(telegram_id)
        );
        CREATE TABLE IF NOT EXISTS survey_sessions (
            telegram_id INTEGER PRIMARY KEY,
            survey_date TEXT NOT NULL,
            question_index INTEGER NOT NULL DEFAULT 0,
            sleep_quality INTEGER,
            previous_load INTEGER,
            recovery INTEGER,
            muscle_upper INTEGER,
            muscle_lower INTEGER,
            emotional INTEGER,
            readiness INTEGER,
            illness INTEGER,
            injury INTEGER,
            weight REAL,
            updated_at TEXT NOT NULL,
            FOREIGN KEY (telegram_id) REFERENCES users(telegram_id)
        );
        CREATE TABLE IF NOT EXISTS settings (
            key TEXT PRIMARY KEY,
            value TEXT NOT NULL
        );
        CREATE INDEX IF NOT EXISTS idx_surveys_date ON surveys(survey_date);
        CREATE INDEX IF NOT EXISTS idx_surveys_user_date ON surveys(telegram_id, survey_date);
        """)
        await db.commit()
    log.info("Database ready at %s", DB_PATH)


async def get_user(tg_id: int) -> Optional[dict]:
    return await db_fetchone("SELECT * FROM users WHERE telegram_id=?", (tg_id,))


async def touch_user(message: Message) -> None:
    await db_execute(
        "UPDATE users SET username=?, last_seen_at=? WHERE telegram_id=?",
        (message.from_user.username if message.from_user else None, now_msk().isoformat(), message.from_user.id),
    )


async def is_coach(tg_id: int) -> bool:
    row = await db_fetchone("SELECT is_coach FROM users WHERE telegram_id=?", (tg_id,))
    return bool(row and row["is_coach"])


async def coach_count() -> int:
    row = await db_fetchone("SELECT COUNT(*) AS c FROM users WHERE is_coach=1 AND active=1")
    return int(row["c"] if row else 0)


async def ensure_registered(message: Message) -> Optional[dict]:
    if not message.from_user:
        return None
    user = await get_user(message.from_user.id)
    if not user:
        await message.answer("Имя и фамилия")
        return None
    await touch_user(message)
    return user


def validate_full_name(text: str) -> bool:
    parts = [p for p in text.strip().split() if p]
    return 2 <= len(parts) <= 5 and 3 <= len(text.strip()) <= 100 and all(p and all(ch.isalpha() or ch in "-'’" for ch in p) for p in parts)


async def register_user(message: Message, full_name: str) -> None:
    assert message.from_user
    ts = now_msk().isoformat()
    await db_execute(
        "INSERT INTO users(telegram_id, full_name, username, registered_at, last_seen_at) VALUES(?,?,?,?,?)",
        (message.from_user.id, full_name.strip(), message.from_user.username, ts, ts),
    )
    await message.answer(
        f"Готово, {full_name.strip()}! Я запомнил вас.\n\nКаждый день в 08:30 по Москве я буду напоминать пройти опрос самочувствия.",
        reply_markup=MAIN_KB,
    )


async def get_recent_surveys(tg_id: int, days: int = 30) -> list[dict]:
    since = (now_msk().date() - timedelta(days=days - 1)).isoformat()
    return await db_fetchall(
        "SELECT * FROM surveys WHERE telegram_id=? AND survey_date>=? ORDER BY survey_date",
        (tg_id, since),
    )


def compute_wellness(values: dict[str, Any]) -> float:
    positive = mean(float(values[k]) for k in POSITIVE_FIELDS)
    negative_good = mean(11 - float(values[k]) for k in NEGATIVE_FIELDS)
    score = ((positive * 4 + negative_good * 3) / 7) * 10
    if int(values.get("illness", 0)):
        score -= 15
    if int(values.get("injury", 0)):
        score -= 12
    return round(max(0, min(100, score)), 1)


def baseline_from_rows(rows: list[dict]) -> dict[str, float]:
    if not rows:
        return {}
    out = {}
    for field in SCORE_FIELDS + ["weight", "wellness_score"]:
        vals = [float(r[field]) for r in rows if r.get(field) is not None]
        if vals:
            out[field] = mean(vals)
    return out


def compute_risk(values: dict[str, Any], baseline: Optional[dict[str, float]] = None) -> tuple[int, str, list[str]]:
    risk = 0.0
    reasons: list[str] = []

    low_fields = {
        "sleep_quality": (values["sleep_quality"], "плохой сон"),
        "recovery": (values["recovery"], "низкое восстановление"),
        "emotional": (values["emotional"], "сниженное эмоциональное состояние"),
        "readiness": (values["readiness"], "низкая готовность"),
    }
    for _, (v, reason) in low_fields.items():
        v = float(v)
        if v <= 3:
            risk += 13
            reasons.append(reason)
        elif v <= 5:
            risk += 7

    for key, reason in (("previous_load", "высокая нагрузка"), ("muscle_upper", "выраженная боль в мышцах верха"), ("muscle_lower", "выраженная боль в мышцах низа")):
        v = float(values[key])
        if v >= 8:
            risk += 12
            reasons.append(reason)
        elif v >= 6:
            risk += 6

    if int(values.get("illness", 0)):
        risk += 28
        reasons.append("есть симптомы заболевания")
    if int(values.get("injury", 0)):
        risk += 25
        reasons.append("указана травма")

    if baseline:
        for key in ("sleep_quality", "recovery", "emotional", "readiness"):
            if key in baseline and float(values[key]) <= baseline[key] - 2:
                risk += 4
        if "wellness_score" in baseline:
            current_w = compute_wellness(values)
            if current_w <= baseline["wellness_score"] - 15:
                risk += 10
                reasons.append("заметное падение относительно личной нормы")

    risk_i = int(round(max(0, min(100, risk))))
    if risk_i >= 65:
        level = "🔴 Высокий"
    elif risk_i >= 35:
        level = "🟠 Повышенный"
    else:
        level = "🟢 Низкий"
    return risk_i, level, list(dict.fromkeys(reasons))


def recommendation(values: dict[str, Any], risk_score: int, baseline: Optional[dict[str, float]] = None) -> str:
    tips = []
    if values.get("illness"):
        tips.append("Есть симптомы заболевания: сообщите тренеру; интенсивную нагрузку лучше не повышать до оценки состояния.")
    if values.get("injury"):
        tips.append("Указана травма: сообщите тренеру и ориентируйтесь на рекомендации медицинского специалиста.")
    if float(values.get("sleep_quality", 10)) <= 5:
        tips.append("Сон ниже оптимального: уделите приоритет восстановлению и режиму сна.")
    if float(values.get("recovery", 10)) <= 5:
        tips.append("Восстановление снижено: обсудите с тренером объём и интенсивность сегодняшней работы.")
    if max(float(values.get("muscle_upper", 1)), float(values.get("muscle_lower", 1))) >= 7:
        tips.append("Выраженная мышечная болезненность: полезна коррекция нагрузки и акцент на восстановление.")
    if risk_score >= 65:
        tips.append("Сегодня система видит высокий суммарный риск перегрузки — нужна индивидуальная оценка тренером перед тяжёлой тренировкой.")
    elif risk_score >= 35:
        tips.append("Риск повышен: стоит внимательнее контролировать разминку, самочувствие и реакцию на нагрузку.")
    elif not tips:
        tips.append("Показатели стабильны. Продолжайте следить за самочувствием и сообщайте тренеру о резких изменениях.")
    return "\n".join(f"• {x}" for x in tips[:4])


async def start_survey(message: Message) -> None:
    user = await ensure_registered(message)
    if not user or not message.from_user:
        return
    existing = await db_fetchone("SELECT id FROM surveys WHERE telegram_id=? AND survey_date=?", (message.from_user.id, today_str()))
    if existing:
        await message.answer("Сегодняшний опрос уже пройден ✅\nПовторная запись в этот день не требуется.")
        return
    await db_execute("DELETE FROM survey_sessions WHERE telegram_id=?", (message.from_user.id,))
    await db_execute(
        "INSERT INTO survey_sessions(telegram_id, survey_date, question_index, updated_at) VALUES(?,?,0,?)",
        (message.from_user.id, today_str(), now_msk().isoformat()),
    )
    await send_question(message.bot, message.from_user.id, 0)


async def send_question(bot: Bot, tg_id: int, q_index: int) -> None:
    if q_index >= len(QUESTIONS):
        return
    _, title, note, qtype = QUESTIONS[q_index]
    text = f"<b>{title}</b>\n{note}"
    if qtype == "scale":
        await bot.send_message(tg_id, text, reply_markup=scale_keyboard(q_index))
    elif qtype == "yesno":
        await bot.send_message(tg_id, text, reply_markup=yesno_keyboard(q_index))
    else:
        await bot.send_message(tg_id, text)


async def save_answer_and_advance(bot: Bot, tg_id: int, q_index: int, value: Any) -> None:
    session = await db_fetchone("SELECT * FROM survey_sessions WHERE telegram_id=?", (tg_id,))
    if not session:
        await bot.send_message(tg_id, "Сессия опроса не найдена. Нажмите «📝 Пройти опрос», чтобы начать заново.", reply_markup=MAIN_KB)
        return
    if session["survey_date"] != today_str():
        await db_execute("DELETE FROM survey_sessions WHERE telegram_id=?", (tg_id,))
        await bot.send_message(tg_id, "Начался новый день. Запустите сегодняшний опрос заново.", reply_markup=MAIN_KB)
        return
    current = int(session["question_index"])
    if q_index != current:
        if q_index < current:
            return
        await bot.send_message(tg_id, "Пожалуйста, отвечайте на текущий вопрос по порядку.")
        return
    field = QUESTIONS[q_index][0]
    await db_execute(
        f"UPDATE survey_sessions SET {field}=?, question_index=?, updated_at=? WHERE telegram_id=?",
        (value, q_index + 1, now_msk().isoformat(), tg_id),
    )
    if q_index + 1 < len(QUESTIONS):
        await send_question(bot, tg_id, q_index + 1)
    else:
        await finalize_survey(bot, tg_id)


async def finalize_survey(bot: Bot, tg_id: int) -> None:
    session = await db_fetchone("SELECT * FROM survey_sessions WHERE telegram_id=?", (tg_id,))
    if not session:
        return
    historical = await db_fetchall(
        "SELECT * FROM surveys WHERE telegram_id=? AND survey_date<? ORDER BY survey_date DESC LIMIT 14",
        (tg_id, session["survey_date"]),
    )
    baseline = baseline_from_rows(historical)
    wellness = compute_wellness(session)
    risk_score, risk_level, reasons = compute_risk(session, baseline)
    try:
        await db_execute(
            """INSERT INTO surveys(
                telegram_id, survey_date, sleep_quality, previous_load, recovery,
                muscle_upper, muscle_lower, emotional, readiness, illness, injury,
                weight, wellness_score, risk_score, risk_level, completed_at
            ) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
            (
                tg_id, session["survey_date"], session["sleep_quality"], session["previous_load"], session["recovery"],
                session["muscle_upper"], session["muscle_lower"], session["emotional"], session["readiness"],
                session["illness"], session["injury"], session["weight"], wellness, risk_score, risk_level,
                now_msk().isoformat(),
            ),
        )
    except sqlite3.IntegrityError:
        pass
    await db_execute("DELETE FROM survey_sessions WHERE telegram_id=?", (tg_id,))
    rec = recommendation(session, risk_score, baseline)
    extra = f"\n\n<b>Оценка состояния:</b> {wellness:.0f}/100\n<b>Риск:</b> {risk_level} ({risk_score}/100)\n\n<b>Рекомендация:</b>\n{rec}"
    await bot.send_message(tg_id, f"Спасибо, хорошего дня!{extra}", reply_markup=MAIN_KB)


@router.message(CommandStart())
async def cmd_start(message: Message):
    if not message.from_user:
        return
    user = await get_user(message.from_user.id)
    if not user:
        await message.answer("Имя и фамилия")
    else:
        await touch_user(message)
        suffix = "\n\nДля панели тренера используйте /coach." if user["is_coach"] else ""
        await message.answer(f"Здравствуйте, {user['full_name']}!{suffix}", reply_markup=MAIN_KB)


@router.message(Command("cancel"))
async def cmd_cancel(message: Message):
    if not message.from_user:
        return
    await db_execute("DELETE FROM survey_sessions WHERE telegram_id=?", (message.from_user.id,))
    await message.answer("Текущий опрос отменён.", reply_markup=MAIN_KB)


@router.message(Command("survey"))
@router.message(F.text == "📝 Пройти опрос")
async def survey_handler(message: Message):
    await start_survey(message)


@router.callback_query(F.data.startswith("ans:"))
async def survey_callback(callback: CallbackQuery):
    if not callback.from_user or not callback.data:
        return
    parts = callback.data.split(":")
    if len(parts) != 3:
        return
    try:
        q_index = int(parts[1])
        value = int(parts[2])
    except ValueError:
        return
    if not 0 <= q_index < len(QUESTIONS):
        return
    qtype = QUESTIONS[q_index][3]
    if qtype == "scale" and not 1 <= value <= 10:
        return
    if qtype == "yesno" and value not in (0, 1):
        return
    await callback.answer()
    try:
        if callback.message:
            await callback.message.edit_reply_markup(reply_markup=None)
    except TelegramBadRequest:
        pass
    await save_answer_and_advance(callback.bot, callback.from_user.id, q_index, value)


@router.message(Command("claim_coach"))
async def claim_coach(message: Message):
    user = await ensure_registered(message)
    if not user or not message.from_user:
        return
    async with aiosqlite.connect(DB_PATH, timeout=10) as db:
        await db.execute("BEGIN IMMEDIATE")
        cur = await db.execute("SELECT COUNT(*) FROM users WHERE is_coach=1 AND active=1")
        count = (await cur.fetchone())[0]
        if count == 0:
            await db.execute("UPDATE users SET is_coach=1 WHERE telegram_id=?", (message.from_user.id,))
            await db.commit()
            success = True
        else:
            await db.rollback()
            success = False
    if success:
        await message.answer("Вы стали первым тренером ✅\nТеперь управление тренерами доступно через /coach → «🧑‍🏫 Тренеры».", reply_markup=COACH_KB)
    else:
        await message.answer("Роль первого тренера уже занята. Добавить вас может действующий тренер через меню.")


@router.message(Command("coach"))
async def coach_panel(message: Message):
    user = await ensure_registered(message)
    if not user or not message.from_user:
        return
    if not await is_coach(message.from_user.id):
        await message.answer("Эта команда доступна только тренерам.")
        return
    await message.answer("Панель тренера", reply_markup=COACH_KB)


@router.message(F.text == "⬅️ Обычное меню")
async def back_main(message: Message):
    await message.answer("Главное меню", reply_markup=MAIN_KB)


async def format_personal_stats(tg_id: int) -> str:
    rows = await get_recent_surveys(tg_id, 30)
    if not rows:
        return "Пока нет данных. Пройдите первый ежедневный опрос."
    last = rows[-1]
    last7 = rows[-7:]
    avg_w = mean(float(r["wellness_score"]) for r in last7)
    avg_r = mean(float(r["risk_score"]) for r in last7)
    hist = rows[:-1][-14:]
    baseline = baseline_from_rows(hist)
    comparison = "Недостаточно истории для личной нормы."
    if baseline:
        delta = float(last["wellness_score"]) - baseline.get("wellness_score", float(last["wellness_score"]))
        sign = "+" if delta >= 0 else ""
        comparison = f"Сегодня относительно личной нормы: <b>{sign}{delta:.1f}</b> балла."
    return (
        f"<b>Личная статистика</b>\n"
        f"Последняя дата: {compact_date(last['survey_date'])}\n"
        f"Состояние: <b>{last['wellness_score']:.0f}/100</b>\n"
        f"Риск: <b>{last['risk_level']} ({last['risk_score']}/100)</b>\n"
        f"Среднее состояние за {len(last7)} дн.: <b>{avg_w:.1f}/100</b>\n"
        f"Средний риск: <b>{avg_r:.1f}/100</b>\n"
        f"Вес: <b>{last['weight']:.1f} кг</b>\n\n{comparison}"
    )


@router.message(Command("stats"))
@router.message(F.text == "📊 Моя статистика")
async def personal_stats(message: Message):
    user = await ensure_registered(message)
    if not user or not message.from_user:
        return
    text = await format_personal_stats(message.from_user.id)
    kb = InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text="📈 График 30 дней", callback_data="me:chart")],
        [InlineKeyboardButton(text="📥 Мой Excel", callback_data="me:excel")],
    ])
    await message.answer(text, reply_markup=kb)


@router.message(F.text == "🪪 Моя карточка")
async def my_card(message: Message):
    user = await ensure_registered(message)
    if not user or not message.from_user:
        return
    rows = await get_recent_surveys(message.from_user.id, 60)
    if not rows:
        await message.answer(f"<b>Карточка спортсмена</b>\n{user['full_name']}\nПока нет опросов.")
        return
    last = rows[-1]
    baseline = baseline_from_rows(rows[:-1][-14:])
    comp_lines = []
    labels = {
        "sleep_quality": "Сон", "previous_load": "Нагрузка", "recovery": "Восстановление",
        "muscle_upper": "Боль верх", "muscle_lower": "Боль низ", "emotional": "Эмоции", "readiness": "Готовность",
    }
    for f in SCORE_FIELDS:
        if f in baseline:
            delta = float(last[f]) - baseline[f]
            comp_lines.append(f"{labels[f]}: {last[f]}/10 ({delta:+.1f} к норме)")
        else:
            comp_lines.append(f"{labels[f]}: {last[f]}/10")
    text = (
        f"<b>Карточка спортсмена</b>\n"
        f"Имя: <b>{user['full_name']}</b>\n"
        f"Опросов за 60 дней: {len(rows)}\n"
        f"Последний вес: {last['weight']:.1f} кг\n"
        f"Состояние: {last['wellness_score']:.0f}/100\n"
        f"Риск: {last['risk_level']} ({last['risk_score']}/100)\n\n"
        + "\n".join(comp_lines)
        + "\n\n<i>Личная норма считается по предыдущим 14 доступным опросам.</i>"
    )
    await message.answer(text)


@router.message(F.text == "📅 Календарь")
async def calendar_view(message: Message):
    user = await ensure_registered(message)
    if not user or not message.from_user:
        return
    start = now_msk().date() - timedelta(days=27)
    rows = await db_fetchall(
        "SELECT survey_date, risk_score FROM surveys WHERE telegram_id=? AND survey_date>=? ORDER BY survey_date",
        (message.from_user.id, start.isoformat()),
    )
    by_date = {r["survey_date"]: int(r["risk_score"]) for r in rows}
    lines = ["<b>Календарь последних 28 дней</b>", "🟢 низкий риск · 🟠 повышенный · 🔴 высокий · ⚪ нет данных", ""]
    for week in range(4):
        chunk = []
        for j in range(7):
            d = start + timedelta(days=week * 7 + j)
            risk = by_date.get(d.isoformat())
            icon = "⚪" if risk is None else ("🔴" if risk >= 65 else "🟠" if risk >= 35 else "🟢")
            chunk.append(f"{d.day:02d}{icon}")
        lines.append("  ".join(chunk))
    await message.answer("\n".join(lines))


@router.message(F.text == "ℹ️ Помощь")
async def help_text(message: Message):
    await message.answer(
        "<b>Что умеет бот</b>\n"
        "• ежедневный опрос и напоминание в 08:30 МСК\n"
        "• личная статистика, график, карточка и календарь\n"
        "• сравнение с личной нормой\n"
        "• оценка риска перегрузки и подсказки\n"
        "• тренерские отчёты и Excel\n\n"
        "Команды: /survey, /stats, /cancel, /claim_coach, /coach\n\n"
        "Оценка риска не является медицинским диагнозом."
    )


def make_chart_png(rows: list[dict], title: str) -> bytes:
    width, height = 1000, 560
    img = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(img)
    font = ImageFont.load_default()
    bold = ImageFont.load_default()
    margin = 70
    plot_w = width - 2 * margin
    plot_h = height - 2 * margin - 40
    draw.text((margin, 20), title, fill="black", font=bold)
    draw.rectangle((margin, margin, margin + plot_w, margin + plot_h), outline="black", width=1)
    for v in (0, 25, 50, 75, 100):
        y = margin + plot_h - int(plot_h * v / 100)
        draw.line((margin, y, margin + plot_w, y), fill=(220, 220, 220), width=1)
        draw.text((25, y - 6), str(v), fill="black", font=font)
    if len(rows) == 1:
        xs = [margin + plot_w // 2]
    else:
        xs = [margin + int(i * plot_w / (len(rows) - 1)) for i in range(len(rows))]
    wellness_pts = []
    risk_pts = []
    for x, row in zip(xs, rows):
        wy = margin + plot_h - int(plot_h * float(row["wellness_score"]) / 100)
        ry = margin + plot_h - int(plot_h * float(row["risk_score"]) / 100)
        wellness_pts.append((x, wy))
        risk_pts.append((x, ry))
    if len(wellness_pts) > 1:
        draw.line(wellness_pts, fill=(40, 100, 200), width=4)
        draw.line(risk_pts, fill=(210, 70, 60), width=4)
    for pt in wellness_pts:
        draw.ellipse((pt[0]-4, pt[1]-4, pt[0]+4, pt[1]+4), fill=(40, 100, 200))
    for pt in risk_pts:
        draw.ellipse((pt[0]-4, pt[1]-4, pt[0]+4, pt[1]+4), fill=(210, 70, 60))
    draw.text((margin, height - 40), "Состояние / wellness", fill=(40, 100, 200), font=font)
    draw.text((margin + 200, height - 40), "Риск", fill=(210, 70, 60), font=font)
    if rows:
        draw.text((width - 220, height - 40), f"{compact_date(rows[0]['survey_date'])} — {compact_date(rows[-1]['survey_date'])}", fill="black", font=font)
    buf = io.BytesIO()
    img.save(buf, format="PNG", optimize=True)
    return buf.getvalue()


@router.callback_query(F.data == "me:chart")
async def me_chart(callback: CallbackQuery):
    await callback.answer()
    rows = await get_recent_surveys(callback.from_user.id, 30)
    if not rows:
        if callback.message:
            await callback.message.answer("Пока недостаточно данных для графика.")
        return
    user = await get_user(callback.from_user.id)
    png = await asyncio.to_thread(make_chart_png, rows, f"Динамика — {user['full_name'] if user else ''}")
    await callback.bot.send_photo(callback.from_user.id, BufferedInputFile(png, filename="wellness_30d.png"), caption="Синяя линия — состояние, красная — риск.")


def build_excel_bytes(rows: list[dict], users: dict[int, dict], title_date: Optional[str] = None) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Данные"
    headers = [
        "Дата", "ФИО", "Telegram ID", "Сон", "Нагрузка", "Восстановление", "Боль верх", "Боль низ",
        "Эмоции", "Готовность", "Симптомы", "Травма", "Вес, кг", "Состояние /100", "Риск /100", "Уровень риска", "Время заполнения",
    ]
    ws.append(headers)
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="D9EAF7")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for r in rows:
        u = users.get(int(r["telegram_id"]), {})
        ws.append([
            r["survey_date"], u.get("full_name", ""), r["telegram_id"], r["sleep_quality"], r["previous_load"], r["recovery"],
            r["muscle_upper"], r["muscle_lower"], r["emotional"], r["readiness"], "Да" if r["illness"] else "Нет",
            "Да" if r["injury"] else "Нет", r["weight"], r["wellness_score"], r["risk_score"], r["risk_level"], r["completed_at"],
        ])
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    widths = [12, 28, 15, 9, 11, 15, 12, 12, 10, 12, 12, 10, 10, 16, 12, 20, 24]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    summary = wb.create_sheet("Сводка")
    summary.append(["Показатель", "Значение"])
    summary["A1"].font = summary["B1"].font = Font(bold=True)
    if rows:
        summary.append(["Записей", len(rows)])
        summary.append(["Уникальных спортсменов", len(set(int(r["telegram_id"]) for r in rows))])
        summary.append(["Среднее состояние", round(mean(float(r["wellness_score"]) for r in rows), 1)])
        summary.append(["Средний риск", round(mean(float(r["risk_score"]) for r in rows), 1)])
        summary.append(["Высокий риск", sum(1 for r in rows if int(r["risk_score"]) >= 65)])
        summary.append(["С симптомами", sum(1 for r in rows if r["illness"])])
        summary.append(["С травмой", sum(1 for r in rows if r["injury"])])
    if title_date:
        summary.append(["Период/дата", title_date])
    summary.column_dimensions["A"].width = 28
    summary.column_dimensions["B"].width = 20

    athletes = wb.create_sheet("Спортсмены")
    athletes.append(["ФИО", "Telegram ID", "Username", "Тренер", "Активен", "Регистрация"])
    for c in athletes[1]:
        c.font = Font(bold=True)
    for u in sorted(users.values(), key=lambda x: x.get("full_name", "")):
        athletes.append([u.get("full_name"), u.get("telegram_id"), u.get("username"), "Да" if u.get("is_coach") else "Нет", "Да" if u.get("active") else "Нет", u.get("registered_at")])
    for i, w in enumerate([30, 15, 22, 10, 10, 24], 1):
        athletes.column_dimensions[get_column_letter(i)].width = w

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


@router.callback_query(F.data == "me:excel")
async def me_excel(callback: CallbackQuery):
    await callback.answer()
    rows = await db_fetchall("SELECT * FROM surveys WHERE telegram_id=? ORDER BY survey_date", (callback.from_user.id,))
    user = await get_user(callback.from_user.id)
    if not rows or not user:
        if callback.message:
            await callback.message.answer("Пока нет данных для экспорта.")
        return
    data = await asyncio.to_thread(build_excel_bytes, rows, {callback.from_user.id: user}, "Все личные данные")
    await callback.bot.send_document(callback.from_user.id, BufferedInputFile(data, filename="my_wellness.xlsx"), caption="Ваши данные в Excel.")


async def coach_required(message: Message) -> bool:
    user = await ensure_registered(message)
    if not user or not message.from_user:
        return False
    if not await is_coach(message.from_user.id):
        await message.answer("Доступно только тренеру.")
        return False
    return True


async def today_summary_text() -> str:
    total_u = await db_fetchone("SELECT COUNT(*) AS c FROM users WHERE active=1")
    rows = await db_fetchall(
        """SELECT s.*, u.full_name FROM surveys s JOIN users u ON u.telegram_id=s.telegram_id
           WHERE s.survey_date=? ORDER BY s.risk_score DESC, u.full_name""",
        (today_str(),),
    )
    total = int(total_u["c"] if total_u else 0)
    if not rows:
        return f"<b>Сегодня {compact_date(today_str())}</b>\nОпрос пока никто не прошёл.\nЗарегистрировано: {total}."
    avg_w = mean(float(r["wellness_score"]) for r in rows)
    avg_r = mean(float(r["risk_score"]) for r in rows)
    lines = [
        f"<b>Сегодня {compact_date(today_str())}</b>",
        f"Заполнили: <b>{len(rows)}/{total}</b>",
        f"Среднее состояние: <b>{avg_w:.1f}/100</b>",
        f"Средний риск: <b>{avg_r:.1f}/100</b>",
        "",
    ]
    for r in rows[:20]:
        lines.append(f"{r['risk_level'].split()[0]} {r['full_name']} — {r['wellness_score']:.0f}/100, риск {r['risk_score']}")
    if len(rows) > 20:
        lines.append(f"…ещё {len(rows)-20}. Полный список — в Excel.")
    return "\n".join(lines)


@router.message(F.text == "📋 Сегодня")
async def coach_today(message: Message):
    if not await coach_required(message):
        return
    await message.answer(await today_summary_text())


@router.message(F.text == "🚨 Риски")
async def coach_risks(message: Message):
    if not await coach_required(message):
        return
    rows = await db_fetchall(
        """SELECT s.*, u.full_name FROM surveys s JOIN users u ON u.telegram_id=s.telegram_id
           WHERE s.survey_date=? AND (s.risk_score>=35 OR s.illness=1 OR s.injury=1)
           ORDER BY s.risk_score DESC""",
        (today_str(),),
    )
    if not rows:
        await message.answer("Сегодня спортсменов с повышенным/высоким риском по алгоритму нет ✅")
        return
    lines = ["<b>Риски сегодня</b>"]
    for r in rows:
        flags = []
        if r["illness"]: flags.append("симптомы")
        if r["injury"]: flags.append("травма")
        suffix = f" · {', '.join(flags)}" if flags else ""
        lines.append(f"{r['risk_level'].split()[0]} <b>{r['full_name']}</b>: {r['risk_score']}/100, состояние {r['wellness_score']:.0f}/100{suffix}")
    lines.append("\n<i>Алгоритм мониторинговый и не заменяет медицинскую оценку.</i>")
    await message.answer("\n".join(lines))


@router.message(F.text == "📈 Команда")
async def team_stats(message: Message):
    if not await coach_required(message):
        return
    since = (now_msk().date() - timedelta(days=29)).isoformat()
    rows = await db_fetchall("SELECT * FROM surveys WHERE survey_date>=? ORDER BY survey_date", (since,))
    if not rows:
        await message.answer("Пока нет данных для командной статистики.")
        return
    by_day: dict[str, list[dict]] = {}
    for r in rows:
        by_day.setdefault(r["survey_date"], []).append(r)
    chart_rows = []
    for d, group in sorted(by_day.items()):
        chart_rows.append({
            "survey_date": d,
            "wellness_score": mean(float(x["wellness_score"]) for x in group),
            "risk_score": mean(float(x["risk_score"]) for x in group),
        })
    png = await asyncio.to_thread(make_chart_png, chart_rows, "Командная динамика — 30 дней")
    await message.answer_photo(BufferedInputFile(png, filename="team_30d.png"), caption="Средние командные показатели по дням.")


@router.message(F.text == "📥 Excel за сегодня")
async def today_excel(message: Message):
    if not await coach_required(message):
        return
    rows = await db_fetchall("SELECT * FROM surveys WHERE survey_date=? ORDER BY risk_score DESC", (today_str(),))
    users_list = await db_fetchall("SELECT * FROM users ORDER BY full_name")
    users = {int(u["telegram_id"]): u for u in users_list}
    data = await asyncio.to_thread(build_excel_bytes, rows, users, compact_date(today_str()))
    await message.answer_document(BufferedInputFile(data, filename=f"wellness_{today_str()}.xlsx"), caption="Общая таблица за сегодня.")


@router.message(F.text == "📦 Все данные")
async def all_data_excel(message: Message):
    if not await coach_required(message):
        return
    rows = await db_fetchall("SELECT * FROM surveys ORDER BY survey_date, telegram_id")
    users_list = await db_fetchall("SELECT * FROM users ORDER BY full_name")
    users = {int(u["telegram_id"]): u for u in users_list}
    data = await asyncio.to_thread(build_excel_bytes, rows, users, "Полная история")
    await message.answer_document(BufferedInputFile(data, filename="wellness_all_data.xlsx"), caption="Полная история опросов и список спортсменов.")


def athlete_list_keyboard(users: list[dict], action: str = "ath") -> InlineKeyboardMarkup:
    rows = []
    for u in users[:80]:
        label = u["full_name"][:45]
        if u["is_coach"]:
            label = "🧑‍🏫 " + label
        rows.append([InlineKeyboardButton(text=label, callback_data=f"{action}:{u['telegram_id']}")])
    return InlineKeyboardMarkup(inline_keyboard=rows or [[InlineKeyboardButton(text="Нет пользователей", callback_data="noop")]])


@router.message(F.text == "👤 Спортсмены")
async def athletes_menu(message: Message):
    if not await coach_required(message):
        return
    users = await db_fetchall("SELECT * FROM users WHERE active=1 ORDER BY full_name")
    await message.answer("Выберите спортсмена:", reply_markup=athlete_list_keyboard(users, "ath"))


@router.callback_query(F.data.startswith("ath:"))
async def athlete_detail(callback: CallbackQuery):
    await callback.answer()
    if not await is_coach(callback.from_user.id):
        return
    try:
        tg_id = int(callback.data.split(":")[1])
    except Exception:
        return
    user = await get_user(tg_id)
    rows = await get_recent_surveys(tg_id, 60)
    if not user:
        return
    if not rows:
        text = f"<b>{user['full_name']}</b>\nОпросов пока нет."
    else:
        last = rows[-1]
        avg7 = mean(float(r["wellness_score"]) for r in rows[-7:])
        text = (
            f"<b>{user['full_name']}</b>\n"
            f"Последний опрос: {compact_date(last['survey_date'])}\n"
            f"Состояние: {last['wellness_score']:.0f}/100\n"
            f"Риск: {last['risk_level']} ({last['risk_score']}/100)\n"
            f"Среднее состояние (до 7 опросов): {avg7:.1f}/100\n"
            f"Вес: {last['weight']:.1f} кг"
        )
    kb = InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text="📈 График", callback_data=f"athchart:{tg_id}"), InlineKeyboardButton(text="📥 Excel", callback_data=f"athexcel:{tg_id}")]
    ])
    await callback.bot.send_message(callback.from_user.id, text, reply_markup=kb)


@router.callback_query(F.data.startswith("athchart:"))
async def athlete_chart(callback: CallbackQuery):
    await callback.answer()
    if not await is_coach(callback.from_user.id):
        return
    tg_id = int(callback.data.split(":")[1])
    rows = await get_recent_surveys(tg_id, 30)
    user = await get_user(tg_id)
    if not rows or not user:
        return
    png = await asyncio.to_thread(make_chart_png, rows, f"Динамика — {user['full_name']}")
    await callback.bot.send_photo(callback.from_user.id, BufferedInputFile(png, filename="athlete.png"), caption=f"{user['full_name']}: 30 дней")


@router.callback_query(F.data.startswith("athexcel:"))
async def athlete_excel(callback: CallbackQuery):
    await callback.answer()
    if not await is_coach(callback.from_user.id):
        return
    tg_id = int(callback.data.split(":")[1])
    rows = await db_fetchall("SELECT * FROM surveys WHERE telegram_id=? ORDER BY survey_date", (tg_id,))
    user = await get_user(tg_id)
    if not rows or not user:
        return
    data = await asyncio.to_thread(build_excel_bytes, rows, {tg_id: user}, f"История: {user['full_name']}")
    safe = "".join(ch if ch.isalnum() else "_" for ch in user["full_name"])[:40]
    await callback.bot.send_document(callback.from_user.id, BufferedInputFile(data, filename=f"{safe}.xlsx"))


@router.message(F.text == "🧑‍🏫 Тренеры")
async def coaches_menu(message: Message):
    if not await coach_required(message):
        return
    users = await db_fetchall("SELECT * FROM users WHERE active=1 ORDER BY is_coach DESC, full_name")
    rows = []
    for u in users:
        status = "✅ Тренер" if u["is_coach"] else "➕ Сделать тренером"
        rows.append([InlineKeyboardButton(text=f"{status}: {u['full_name'][:35]}", callback_data=f"coach_toggle:{u['telegram_id']}")])
    await message.answer("Управление тренерами. Нажмите на пользователя, чтобы изменить роль:", reply_markup=InlineKeyboardMarkup(inline_keyboard=rows))


@router.callback_query(F.data.startswith("coach_toggle:"))
async def coach_toggle(callback: CallbackQuery):
    await callback.answer()
    if not await is_coach(callback.from_user.id):
        return
    target_id = int(callback.data.split(":")[1])
    target = await get_user(target_id)
    if not target:
        return
    if target["is_coach"]:
        if await coach_count() <= 1:
            await callback.bot.send_message(callback.from_user.id, "Нельзя удалить последнего тренера. Сначала назначьте другого.")
            return
        await db_execute("UPDATE users SET is_coach=0 WHERE telegram_id=?", (target_id,))
        msg = f"Роль тренера снята: {target['full_name']}"
    else:
        await db_execute("UPDATE users SET is_coach=1 WHERE telegram_id=?", (target_id,))
        msg = f"Тренер добавлен: {target['full_name']}"
    await callback.bot.send_message(callback.from_user.id, msg)
    try:
        await callback.bot.send_message(target_id, "Ваша роль в боте изменена тренером. Используйте /coach, если вам предоставлена роль тренера.")
    except (TelegramForbiddenError, TelegramBadRequest):
        pass


@router.callback_query(F.data == "noop")
async def noop(callback: CallbackQuery):
    await callback.answer()


@router.message()
async def fallback(message: Message):
    if not message.from_user or not message.text:
        return
    user = await get_user(message.from_user.id)
    if not user:
        if validate_full_name(message.text):
            await register_user(message, message.text)
        else:
            await message.answer("Пожалуйста, введите имя и фамилию, например: Иван Иванов")
        return

    await touch_user(message)
    session = await db_fetchone("SELECT * FROM survey_sessions WHERE telegram_id=?", (message.from_user.id,))
    if session:
        q_index = int(session["question_index"])
        if q_index < len(QUESTIONS) and QUESTIONS[q_index][3] == "weight":
            normalized = message.text.strip().replace(",", ".")
            try:
                weight = float(normalized)
            except ValueError:
                await message.answer("Введите вес числом, например: 96.8")
                return
            if not 25 <= weight <= 300:
                await message.answer("Проверьте значение веса. Допустимый диапазон: 25–300 кг.")
                return
            await save_answer_and_advance(message.bot, message.from_user.id, q_index, round(weight, 2))
            return
        await message.answer("Пожалуйста, используйте кнопки ответа на текущий вопрос. Для отмены — /cancel")
        return

    await message.answer("Используйте кнопки меню или команду /survey.", reply_markup=MAIN_KB)


async def safe_send(bot: Bot, tg_id: int, text: str, **kwargs) -> bool:
    try:
        await bot.send_message(tg_id, text, **kwargs)
        return True
    except TelegramForbiddenError:
        await db_execute("UPDATE users SET active=0 WHERE telegram_id=?", (tg_id,))
        return False
    except TelegramBadRequest as exc:
        log.warning("TelegramBadRequest for %s: %s", tg_id, exc)
        return False


async def send_daily_reminders(bot: Bot) -> None:
    users = await db_fetchall(
        """SELECT u.* FROM users u
           LEFT JOIN surveys s ON s.telegram_id=u.telegram_id AND s.survey_date=?
           WHERE u.active=1 AND s.id IS NULL""",
        (today_str(),),
    )
    for u in users:
        await safe_send(
            bot,
            int(u["telegram_id"]),
            f"Доброе утро, {u['full_name']}! Пора пройти ежедневный опрос самочувствия.",
            reply_markup=InlineKeyboardMarkup(inline_keyboard=[[
                InlineKeyboardButton(text="📝 Пройти опрос", callback_data="reminder:start")
            ]]),
        )
        await asyncio.sleep(0.05)
    log.info("Daily reminders sent to %d users", len(users))


@router.callback_query(F.data == "reminder:start")
async def reminder_start(callback: CallbackQuery):
    await callback.answer()
    user = await get_user(callback.from_user.id)
    if not user:
        await callback.bot.send_message(callback.from_user.id, "Имя и фамилия")
        return
    existing = await db_fetchone("SELECT id FROM surveys WHERE telegram_id=? AND survey_date=?", (callback.from_user.id, today_str()))
    if existing:
        await callback.bot.send_message(callback.from_user.id, "Сегодняшний опрос уже пройден ✅")
        return
    await db_execute("DELETE FROM survey_sessions WHERE telegram_id=?", (callback.from_user.id,))
    await db_execute("INSERT INTO survey_sessions(telegram_id, survey_date, question_index, updated_at) VALUES(?,?,0,?)", (callback.from_user.id, today_str(), now_msk().isoformat()))
    await send_question(callback.bot, callback.from_user.id, 0)


async def weekly_report(bot: Bot) -> None:
    end = now_msk().date() - timedelta(days=1)
    start = end - timedelta(days=6)
    rows = await db_fetchall(
        """SELECT s.*, u.full_name FROM surveys s JOIN users u ON u.telegram_id=s.telegram_id
           WHERE s.survey_date BETWEEN ? AND ? ORDER BY u.full_name, s.survey_date""",
        (start.isoformat(), end.isoformat()),
    )
    coaches = await db_fetchall("SELECT * FROM users WHERE is_coach=1 AND active=1")
    users_list = await db_fetchall("SELECT * FROM users ORDER BY full_name")
    users = {int(u["telegram_id"]): u for u in users_list}
    if rows:
        avg_w = mean(float(r["wellness_score"]) for r in rows)
        avg_r = mean(float(r["risk_score"]) for r in rows)
        high = sum(1 for r in rows if int(r["risk_score"]) >= 65)
        symptoms = sum(1 for r in rows if r["illness"])
        injuries = sum(1 for r in rows if r["injury"])
        summary = (
            f"<b>Недельный отчёт {start.strftime('%d.%m')}–{end.strftime('%d.%m.%Y')}</b>\n"
            f"Записей: {len(rows)}\nСреднее состояние: {avg_w:.1f}/100\nСредний риск: {avg_r:.1f}/100\n"
            f"Высокий риск: {high}\nСимптомы заболевания: {symptoms}\nТравмы: {injuries}"
        )
        xlsx = await asyncio.to_thread(build_excel_bytes, rows, users, f"{start.isoformat()} — {end.isoformat()}")
    else:
        summary = f"<b>Недельный отчёт {start.strftime('%d.%m')}–{end.strftime('%d.%m.%Y')}</b>\nЗа неделю нет заполненных опросов."
        xlsx = None
    for c in coaches:
        if await safe_send(bot, int(c["telegram_id"]), summary):
            if xlsx:
                try:
                    await bot.send_document(int(c["telegram_id"]), BufferedInputFile(xlsx, filename=f"weekly_{start}_{end}.xlsx"))
                except (TelegramForbiddenError, TelegramBadRequest):
                    pass
        await asyncio.sleep(0.05)


async def scheduler_loop(bot: Bot) -> None:
    last_daily: Optional[str] = None
    last_weekly: Optional[str] = None
    while True:
        try:
            now = now_msk()
            day_key = now.date().isoformat()
            if now.hour == 8 and now.minute >= 30 and last_daily != day_key:
                await send_daily_reminders(bot)
                last_daily = day_key
            if now.weekday() == 0 and now.hour == 9 and last_weekly != day_key:
                await weekly_report(bot)
                last_weekly = day_key
            # Remove stale unfinished sessions older than 2 days.
            cutoff = (now - timedelta(days=2)).isoformat()
            await db_execute("DELETE FROM survey_sessions WHERE updated_at<?", (cutoff,))
        except Exception:
            log.exception("Scheduler iteration failed")
        await asyncio.sleep(20)


async def set_commands(bot: Bot) -> None:
    from aiogram.types import BotCommand
    await bot.set_my_commands([
        BotCommand(command="start", description="Главное меню / регистрация"),
        BotCommand(command="survey", description="Пройти ежедневный опрос"),
        BotCommand(command="stats", description="Личная статистика"),
        BotCommand(command="coach", description="Панель тренера"),
        BotCommand(command="claim_coach", description="Стать первым тренером"),
        BotCommand(command="cancel", description="Отменить текущий опрос"),
    ])


async def main() -> None:
    await init_db()
    bot = Bot(BOT_TOKEN, default=DefaultBotProperties(parse_mode=ParseMode.HTML))
    dp = Dispatcher()
    dp.include_router(router)
    await set_commands(bot)
    scheduler = asyncio.create_task(scheduler_loop(bot))
    try:
        me = await bot.get_me()
        log.info("Starting @%s", me.username)
        await dp.start_polling(bot, allowed_updates=dp.resolve_used_update_types())
    finally:
        scheduler.cancel()
        try:
            await scheduler
        except asyncio.CancelledError:
            pass
        await bot.session.close()


if __name__ == "__main__":
    asyncio.run(main())
