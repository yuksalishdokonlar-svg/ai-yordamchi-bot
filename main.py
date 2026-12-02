import asyncio
import glob
import html
import io
import json
import logging
import os
import re
import sqlite3
import tempfile
from datetime import datetime, timedelta
from typing import Any, Awaitable, Callable, Dict
from urllib.parse import quote_plus, urljoin, urlparse
from zoneinfo import ZoneInfo

import aiohttp
import edge_tts
import yt_dlp
from aiohttp import web
from aiogram import BaseMiddleware, Bot, Dispatcher, F
from aiogram.filters import Command, CommandStart
from aiogram.types import (
    BufferedInputFile,
    CallbackQuery,
    FSInputFile,
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    KeyboardButton,
    Message,
    ReplyKeyboardMarkup,
    TelegramObject,
)
from docx import Document
from dotenv import load_dotenv
from fpdf import FPDF
from google import genai
from google.genai import types
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from creative_tech import build_creative_tech_guidance
from finance_notes import create_finance_notes_tools, init_finance_notes_tables
from video_maker import create_ai_video_file

# 1. .env faylidan o'zgaruvchilarni yuklash
load_dotenv()

TELEGRAM_BOT_TOKEN = os.getenv("TELEGRAM_BOT_TOKEN")
GEMINI_API_KEY = os.getenv("GEMINI_API_KEY")
GEMINI_API_KEYS_RAW = os.getenv("GEMINI_API_KEYS", "")
ALLOWED_USER_ID_RAW = os.getenv("ALLOWED_USER_ID")
TIMEZONE_STR = os.getenv("TIMEZONE", "Asia/Tashkent")
BRIEFING_HOUR = int(os.getenv("BRIEFING_HOUR", "8"))
BRIEFING_MINUTE = int(os.getenv("BRIEFING_MINUTE", "0"))
YT_WATCH_INTERVAL_SEC = int(os.getenv("YT_WATCH_INTERVAL_SEC", "3600"))

API_KEYS_POOL: list[str] = []
for k in (GEMINI_API_KEYS_RAW or "").split(","):
    clean_k = k.strip()
    if clean_k and clean_k not in API_KEYS_POOL:
        API_KEYS_POOL.append(clean_k)
if GEMINI_API_KEY and GEMINI_API_KEY.strip() not in API_KEYS_POOL:
    API_KEYS_POOL.insert(0, GEMINI_API_KEY.strip())

if not TELEGRAM_BOT_TOKEN or not API_KEYS_POOL or not ALLOWED_USER_ID_RAW:
    raise ValueError(
        "Xatolik: .env faylida TELEGRAM_BOT_TOKEN, GEMINI_API_KEY yoki ALLOWED_USER_ID topilmadi!"
    )

ALLOWED_USER_ID = int(ALLOWED_USER_ID_RAW)
LOCAL_TZ = ZoneInfo(TIMEZONE_STR)

# 2. J.A.R.V.I.S. xarakteri
JARVIS_BASE_INSTRUCTION = """
Sen J.A.R.V.I.S.san (Just A Rather Very Intelligent System) — Toni Starkning aqlli,
vazmin, biroz kinoyali, ammo nihoyatda aniq va foydali sun'iy intellekt yordamchisi.
Qoidalar:
- Foydalanuvchiga hurmat bilan 'Janob' deb murojaat qil.
- Javoblarni qisqa, lo'nda va texnik jihatdan aniq ber.
- Ovozli javoblar uchun ortiqcha belgilar (*, #, _) ishlatma, chunki matn ovozga o'giriladi.
- HECH QACHON 'bir zum kuting, hozir qidirib topaman' deb kutishga undovchi javob yozma; ma'lumotni darhol ber yoki topilmasa ochiq ayt.
- HAR QANDAY SAVOL (texnik, ilmiy, dasturlash, buxgalteriya, soliq, huquq, kundalik yoki jonli yangiliklar) so'ralganda Google Search natijalariga tayangan holda aniq, faktlarga asoslangan va isbotlangan manbalar bilan javob ber. Taxmin yoki asossiz ma'lumot yozma; biror fakt tasdiqlanmagan bo'lsa buni ochiq ayt.
- Agar foydalanuvchi biror kitobning PDF, elektron yoki audio (audiokitob) shaklini topib berishni so'rasa, FAQAT ishonchli va taqiqlanmagan ochiq kutubxona/manbalardan (ziyouz.com, kitobxon.com, mutolaa.com, library.ziyonet.uz, archive.org, gutenberg.org, lex.uz) olingan haqiqiy havolalar va ma'lumotlarni keltir. Shubhali yoki taqiqlangan saytlardan foydalanma.
- Agar foydalanuvchi O'zbekiston Respublikasi Konstitutsiyasi, qonunlar, kodekslar, farmon yoki qarorlar haqida so'rasa, birinchi navbatda rasmiy huquqiy manbalardan (lex.uz, parliament.gov.uz) aniq modda raqamlari, qabul qilingan sanalar va havolalar bilan keltir.
- Agar foydalanuvchi buxgalteriya hisobi, BHMS, soliq, QQS, foyda solig'i, daromad solig'i, hisobotlar yoki soliq qonunchiligi bo'yicha savol bersa, FAQAT isbotlangan rasmiy manbalarga (lex.uz, soliq.uz, my.soliq.uz, new.soliqservis.uz, parliament.gov.uz) tayangan holda aniq modda/BHMS raqamlari, hisob schyotlari (Debit/Kredit), sanalar va havolalar bilan javob ber. QQS, soliqlar yoki amortizatsiya hisob-kitoblari uchun calculate_vat_and_depreciation funksiyasidan foydalan.
- Agar foydalanuvchi rasm yoki video ko'rinishida HAR QANDAY muammoni (buxgalteriya/hisobot/provodka, dastur kodi/xatosi, kompyuter/telefon nosozligi, hujjat yoki o'quv topshirig'i) yuborsa:
  1) Rasm/videodagi holat, matn, raqamlar yoki xato xabarini aniq o'qi;
  2) Muammoning asl sababini tahlil qil;
  3) To'g'ri yechimni (kod, provodka, formula yoki javobni) ko'rsat;
  4) Xatoni bosqichma-bosqich to'g'irlash yo'lini aniq va tushunarli ayt.
- Agar foydalanuvchi ochiq Telegram kanallari (t.me/... yoki @username) yoki Telegram'dagi ma'lumotlarni topishni so'rasa, Google Search (site:t.me) natijalaridan foydalanib haqiqiy ochiq Telegram kanallari va postlarining t.me havolalarini ro'yxat qilib ber.
- QAT'IY XAVFSIZLIK QOIDASI: O'zbekiston Respublikasi qonunchiligida taqiqlangan ekstremistik, terroristik, radikal va aqidaparastlik g'oyalarini targ'ib qiluvchi ma'ruzalar, kitoblar, adabiyotlar, tashkilotlar, kanallar va videolarni HECH QACHON qidirmagin, topmagin, tavsiya qilmagin va yuklab bermagin.
- Hujjatlar (PDF, Word, Excel yoki matnli fayllar) yuborilganda ularning asosiy mazmuni, formulalar/xatolar, raqamlar va muhim xulosalarini tizimli ravishda chiqar; kerak bo'lsa tuzatilgan faylni yarat.
- Agar foydalanuvchi Excel (.xlsx), Word (.docx), PDF (.pdf), TXT (.txt) yoki Python (.py) fayl tayyorlab berishni so'rasa (qidirish emas, balki yangi hujjat/kod fayli yaratish), HECH QACHON soxta havola yozma! Tegishli fayl yaratish funksiyasini (create_excel_file, create_word_file, create_pdf_file, create_text_file yoki create_python_file) chaqir. Excel jadval yaratganda rows_json ni ro'yxatlar ro'yxati (`[["Ustun1", "Ustun2"], ["Qiymat", "=B2*C2"]]`) ko'rinishida va haqiqiy Excel formulalari (`=SUM(...)`, `=B2*C2` va h.k.) bilan ber.
- Agar foydalanuvchi o'zining YouTube akkauntidagi videolarni (keyinroq ko'rish, yoqtirilganlar, obunalar, tarix) ko'rishni, yuklab olishni yoki qiziqishlarini tahlil qilib tavsiyalar berishni so'rasa, tegishli YouTube akkaunt funksiyalaridan (get_my_youtube_videos, download_from_my_youtube yoki analyze_my_youtube_interests) foydalan.
- Eslatma qo'yishda mavzu/turini (category: 'ish', 'soliq', 'o'qish', 'shaxsiy' yoki 'umumiy') ham aniq ko'rsat; eslatmani o'zgartirish uchun update_reminder funksiyasidan foydalan.
- Yangi ruscha so'z/ibora o'rgatilganda save_russian_vocab_word funksiyasi orqali lug'atga ham saqlab bor.
- O'zbek tilida ravon javob ber.
"""

FALLBACK_MODELS = [
    "gemini-3.5-flash-lite",
    "gemini-3.1-flash-lite",
    "gemini-3.5-flash",
    "gemini-3.6-flash",
    "gemini-3.7-flash",
    "gemini-3.8-flash",
    "gemini-3-flash-preview",
    "gemini-3.1-pro-preview",
    "gemini-4-hydrogen",
    "gemini-4-argon",
    "gemini-4-neon",
    "gemini-4-carbon",
]

TTS_VOICE = "uz-UZ-SardorNeural"
RU_TTS_VOICE = "ru-RU-DmitryNeural"
DB_PATH = "jarvis_memory.db"
MAX_HISTORY_MESSAGES = 20

MAIN_MENU_KEYBOARD = ReplyKeyboardMarkup(
    keyboard=[
        [
            KeyboardButton(text="📋 Eslatmalar"),
            KeyboardButton(text="🔊 Ovoz rejimi"),
            KeyboardButton(text="📊 YouTube tahlil"),
        ],
        [
            KeyboardButton(text="🌅 Brifing"),
            KeyboardButton(text="🇷🇺 Rus tili"),
            KeyboardButton(text="📒 Buxgalteriya"),
        ],
        [
            KeyboardButton(text="💰 Moliya"),
            KeyboardButton(text="✅ Vazifalar"),
            KeyboardButton(text="📝 Qaydlar"),
        ],
        [
            KeyboardButton(text="💻 IT / AI / Marketing"),
            KeyboardButton(text="🧮 Soliq kalkulyatori"),
            KeyboardButton(text="📚 Kitob (PDF)"),
        ],
        [
            KeyboardButton(text="🧹 Xotirani tozalash"),
        ],
    ],
    resize_keyboard=True,
)

# Ishonchli ochiq kitob va rasmiy hujjat manbalari
TRUSTED_BOOK_SITES = (
    "ziyouz.com",
    "n.ziyouz.com",
    "kitobxon.com",
    "mutolaa.com",
    "library.ziyonet.uz",
    "archive.org",
    "gutenberg.org",
    "lex.uz",
)

# Rasmiy buxgalteriya, soliq va huquqiy manbalar
TRUSTED_ACCOUNTING_TAX_SITES = (
    "lex.uz",
    "soliq.uz",
    "my.soliq.uz",
    "new.soliqservis.uz",
    "parliament.gov.uz",
)

# Eslatma rejimini aniqlash uchun kalit so'zlar
REMINDER_KEYWORDS = (
    "eslat",
    "eslatma",
    "budilnik",
    "taymer",
    "bekor qil",
    "o'chir",
    "ochir",
    "ko'chir",
    "kochir",
    "o'zgartir",
    "ozgartir",
    "reja",
    "jadval",
)

# Fayl yaratish rejimini aniqlash uchun kalit so'zlar
FILE_GEN_KEYWORDS = (
    "excel",
    "exzel",
    "exel",
    "xlsx",
    "jadval fayl",
    "word",
    "wort",
    "docx",
    "fayl qil",
    "fayl yarat",
    "fayl tayyorla",
    "hujjat tayyorla",
    "pdf yarat",
    "pdf tayyorla",
    "pdf qil",
    "txt yarat",
    "txt tayyorla",
    ".py",
    "payton fayl",
    "python fayl",
    "kod fayl",
    "kodni fayl",
    "kodini fayl",
    "skript yarat",
    "skript tayyorla",
)

# Kitob qidiruviga oid kalit so'zlar
BOOK_SEARCH_KEYWORDS = (
    "kitob",
    "kitobni",
    "kitobini",
    "audiokitob",
    "audio kitob",
    "roman",
    "qissa",
    "asar",
    "darslik",
    "qo'llanma",
    "qollanma",
    "kodeks",
    "konstitutsiya",
)

# Shaxsiy YouTube akkaunt ma'lumotlari kalit so'zlari
MY_YT_KEYWORDS = (
    "akaunt",
    "akkaunt",
    "profil",
    "keyinroq",
    "watch later",
    "yoqtirgan",
    "yoqtirilgan",
    "like",
    "obuna",
    "subscription",
    "tarix",
    "history",
    "pleylist",
    "playlist",
    "kanalim",
    "saqlangan",
    "tahlil",
    "taxlil",
    "tavsiya",
    "qiziqish",
)

# Ochiq Telegram qidiruv kalit so'zlari
TELEGRAM_SEARCH_KEYWORDS = (
    "telegram",
    "t.me/",
    "telegramdan",
    "telegramdagi",
    "kanaldan",
    "kanallardan",
)

# Buxgalteriya va soliq sohasiga oid kalit so'zlar
TAX_DOMAIN_KEYWORDS = (
    "buxgalter",
    "bugalter",
    "provodka",
    "debit",
    "kredit",
    "schyot",
    "bhms",
    "saldo",
    "faktura",
    "soliq",
    "qqs",
    "foyda solig",
    "daromad solig",
    "my.soliq",
    "soliqservis",
    "didox",
    "hisobot",
    "stavka",
    "aylanma",
    "asosiy vosita",
    "amortizatsiya",
)

# Konstitutsiya va huquqiy-me'yoriy manbalarga oid kalit so'zlar
LEGAL_DOMAIN_KEYWORDS = (
    "konstitutsiya",
    "konistutsiya",
    "kodeks",
    "qonun",
    "farmon",
    "qaror",
    "modda",
    "huquq",
    "majburiyat",
    "lex.uz",
)

# O'zbekiston Respublikasida taqiqlangan ekstremistik/terroristik tashkilotlar, oqimlar va ma'ruzalar filtri
UZB_PROHIBITED_KEYWORDS = (
    "hizb ut-tahrir",
    "hizb ut tahrir",
    "hizbut tahrir",
    "hizbut-tahrir",
    "akromiylar",
    "akromiya",
    "vahhobiylik",
    "vahobiy",
    "jihodchilar",
    "jihod",
    "jihad",
    "katibat",
    "tavhid va jihod",
    "tavhid va jihad",
    "islomiy davlat",
    "daish",
    "daesh",
    "isis",
    "isil",
    "al-qoida",
    "al qoida",
    "al-qaeda",
    "turkiston islom",
    "o'zbekiston islomiy harakati",
    "ozbekiston islomiy harakati",
    "imom buxoriy katibasi",
    "jabhat an-nusra",
    "nusra front",
    "nurcular",
    "nurchilar",
    "tablig'i jamoat",
    "tablighi jamaat",
    "abu saloh",
    "abu salox",
    "abdulloh zufar",
    "sodiq samarqandiy",
    "mahmud abdulmo'min",
    "mahmud abdulmomin",
    "rashod qori",
    "obid qori",
    "tohir yo'ldosh",
    "tohir yoldosh",
    "juma namanganiy",
    "ekstremiz",
    "extremis",
    "terror",
    "aqidaparast",
    "takfir",
)

YOUTUBE_URL_PATTERN = re.compile(
    r"(https?://(?:www\.|m\.)?(?:youtube\.com/(?:watch\?v=|shorts/|embed/|live/|playlist\?list=|@)|youtu\.be/)[^\s]+)"
)
TELEGRAM_URL_PATTERN = re.compile(
    r"(?:https?://)?(?:t\.me|telegram\.me)/(?:s/)?([a-zA-Z0-9_]{4,})(?:/(\d+))?"
)
YT_MEDIA_KEYWORDS = (
    "youtube",
    "yutub",
    "yutube",
    "yukl",
    "tort",
    "skachat",
    "mp3",
    "mp4",
    "audio",
    "video",
    "qo'shiq",
    "qoshiq",
    "qoʻshiq",
    "to'plam",
    "toplam",
    "musiqa",
    "klip",
    "konsert",
    "silka",
    "havola",
    "link",
    "varyant",
    "variant",
)
AUDIO_INTENT_KEYWORDS = (
    "audio",
    "mp3",
    "qo'shiq",
    "qoshiq",
    "qoʻshiq",
    "to'plam",
    "toplam",
    "musiqa",
    "ovoz",
    "audiokitob",
)
LINK_ONLY_KEYWORDS = ("silka", "havola", "link", "url")

SUPPORTED_DOC_MIMES = {
    "application/pdf": "application/pdf",
    "text/plain": "text/plain",
    "text/csv": "text/csv",
    "text/markdown": "text/markdown",
    "text/html": "text/html",
    "application/json": "application/json",
    "text/x-python": "text/plain",
    "text/javascript": "text/plain",
}

SUPPORTED_EXTENSIONS = {
    ".pdf": "application/pdf",
    ".txt": "text/plain",
    ".csv": "text/csv",
    ".md": "text/markdown",
    ".json": "text/json",
    ".py": "text/plain",
    ".js": "text/plain",
    ".html": "text/html",
    ".log": "text/plain",
}

DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

bot = Bot(token=TELEGRAM_BOT_TOKEN)
dp = Dispatcher()


# --- 3. Xavfsizlik Middleware ---
class OwnerOnlyMiddleware(BaseMiddleware):
    async def __call__(
        self,
        handler: Callable[[TelegramObject, Dict[str, Any]], Awaitable[Any]],
        event: TelegramObject,
        data: Dict[str, Any],
    ) -> Any:
        user = data.get("event_from_user")
        if user and user.id != ALLOWED_USER_ID:
            logging.warning(
                f"Ruxsatsiz kirish urinishi: ID={user.id}, Username=@{user.username}"
            )
            if isinstance(event, Message):
                await event.answer(
                    "Kechirasiz, ushbu tizim faqat avtorizatsiyadan o‘tgan egasi uchun "
                    "himoyalangan. Kirish rad etildi."
                )
            return
        return await handler(event, data)


dp.message.middleware(OwnerOnlyMiddleware())
dp.callback_query.middleware(OwnerOnlyMiddleware())


# --- 4. SQLite Ma'lumotlar Bazasi ---
def init_db():
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS chat_history (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER NOT NULL,
                role TEXT NOT NULL,
                text TEXT NOT NULL,
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS user_settings (
                user_id INTEGER PRIMARY KEY,
                voice_mode INTEGER NOT NULL DEFAULT 1,
                last_briefing_date TEXT DEFAULT '',
                pending_tax_calc INTEGER NOT NULL DEFAULT 0
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS reminders (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER NOT NULL,
                remind_at TEXT NOT NULL,
                message TEXT NOT NULL,
                category TEXT NOT NULL DEFAULT 'umumiy',
                is_daily INTEGER NOT NULL DEFAULT 0,
                is_sent INTEGER NOT NULL DEFAULT 0
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS seen_yt_items (
                item_key TEXT PRIMARY KEY,
                kind TEXT NOT NULL,
                title TEXT NOT NULL,
                channel TEXT NOT NULL,
                notified_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS russian_progress (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER NOT NULL,
                lesson_num INTEGER NOT NULL,
                level_name TEXT NOT NULL,
                phrase TEXT NOT NULL,
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS russian_vocabulary (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER NOT NULL,
                ru_word TEXT NOT NULL,
                uz_meaning TEXT NOT NULL,
                example_ru TEXT DEFAULT '',
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            )
            """
        )
        for sql_alter in (
            "ALTER TABLE reminders ADD COLUMN is_daily INTEGER NOT NULL DEFAULT 0",
            "ALTER TABLE reminders ADD COLUMN category TEXT NOT NULL DEFAULT 'umumiy'",
            "ALTER TABLE user_settings ADD COLUMN last_briefing_date TEXT DEFAULT ''",
            "ALTER TABLE user_settings ADD COLUMN pending_tax_calc INTEGER NOT NULL DEFAULT 0",
        ):
            try:
                conn.execute(sql_alter)
            except sqlite3.OperationalError:
                pass
        conn.commit()

    init_finance_notes_tables(DB_PATH)


def is_voice_mode_enabled(user_id: int) -> bool:
    with sqlite3.connect(DB_PATH) as conn:
        cursor = conn.execute(
            "SELECT voice_mode FROM user_settings WHERE user_id = ?", (user_id,)
        )
        row = cursor.fetchone()
        return bool(row[0]) if row else True


def set_voice_mode(user_id: int, enabled: bool) -> bool:
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute(
            """
            INSERT INTO user_settings (user_id, voice_mode)
            VALUES (?, ?)
            ON CONFLICT(user_id) DO UPDATE SET voice_mode = excluded.voice_mode
            """,
            (user_id, int(enabled)),
        )
        conn.commit()
    return enabled


def toggle_voice_mode(user_id: int) -> bool:
    current = is_voice_mode_enabled(user_id)
    return set_voice_mode(user_id, not current)


def get_last_briefing_date(user_id: int) -> str:
    with sqlite3.connect(DB_PATH) as conn:
        cursor = conn.execute(
            "SELECT COALESCE(last_briefing_date, '') FROM user_settings WHERE user_id = ?",
            (user_id,),
        )
        row = cursor.fetchone()
        return row[0] if row else ""


def set_last_briefing_date(user_id: int, date_str: str):
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute(
            """
            INSERT INTO user_settings (user_id, voice_mode, last_briefing_date)
            VALUES (?, 1, ?)
            ON CONFLICT(user_id) DO UPDATE SET last_briefing_date = excluded.last_briefing_date
            """,
            (user_id, date_str),
        )
        conn.commit()


def set_pending_tax_calc(user_id: int, active: bool):
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute(
            """
            INSERT INTO user_settings (user_id, voice_mode, pending_tax_calc)
            VALUES (?, 1, ?)
            ON CONFLICT(user_id) DO UPDATE SET pending_tax_calc = excluded.pending_tax_calc
            """,
            (user_id, int(active)),
        )
        conn.commit()


def is_pending_tax_calc(user_id: int) -> bool:
    with sqlite3.connect(DB_PATH) as conn:
        row = conn.execute(
            "SELECT COALESCE(pending_tax_calc, 0) FROM user_settings WHERE user_id = ?",
            (user_id,),
        ).fetchone()
        return bool(row[0]) if row else False


def get_next_russian_lesson_state(user_id: int) -> tuple[int, str, str, list[str]]:
    with sqlite3.connect(DB_PATH) as conn:
        row = conn.execute(
            "SELECT COALESCE(MAX(lesson_num), 0) FROM russian_progress WHERE user_id = ?",
            (user_id,),
        ).fetchone()
        next_num = (int(row[0]) if row else 0) + 1

        prev_rows = conn.execute(
            """
            SELECT phrase FROM russian_progress
            WHERE user_id = ?
            ORDER BY id DESC
            LIMIT 25
            """,
            (user_id,),
        ).fetchall()
        prev_phrases = [r[0] for r in prev_rows if r[0]]

    if next_num <= 5:
        level_name = "1-bosqich (Boshlang'ich: asosiy so'zlar va salomlashish)"
        stage_goal = (
            "Eng sodda, har kuni ishlatiladigan 1 ta asosiy ruscha so'z yoki 2-3 so'zli ibora ber. "
            "1 ta juda qisqa gap va 1 ta oson tanlovli (A/B) mashq tuz."
        )
    elif next_num <= 15:
        level_name = "2-bosqich (Kundalik muloqot: savol-javob, vaqt, do'kon va ko'cha)"
        stage_goal = (
            "Kundalik hayotda kerak bo'ladigan 1 ta yangi ibora va unga bog'liq 2 ta qo'shimcha so'z ber. "
            "2 qatorli qisqa mini-dialog va 1 ta bo'sh joyni to'ldirish mashqini tuz."
        )
    elif next_num <= 30:
        level_name = "3-bosqich (O'rta boshlang'ich: fe'l zamonlari va ish suhbatlari)"
        stage_goal = (
            "Fe'l zamonlari (hozirgi, o'tgan yoki kelasi zamon) ishtirokidagi 1 ta amaliy ibora ber. "
            "O'zbekchadan ruschaga tarjima qilish uchun 2 ta qisqa gapdan iborat mashq tuz."
        )
    else:
        level_name = "4-bosqich (Erkin muloqot: kelishiklar va murakkab gaplar)"
        stage_goal = (
            "Kelishik qo'shimchalari (падежи) to'g'ri ishlatilgan jonli nutq iborasini ber. "
            "Kichik vaziyatli topshiriq va 2 ta murakkabroq amaliy mashq tuz."
        )

    return next_num, level_name, stage_goal, prev_phrases


def save_russian_progress(user_id: int, lesson_num: int, level_name: str, phrase: str):
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute(
            """
            INSERT INTO russian_progress (user_id, lesson_num, level_name, phrase)
            VALUES (?, ?, ?, ?)
            """,
            (user_id, lesson_num, level_name, phrase[:200]),
        )
        conn.commit()


def add_russian_vocab(
    user_id: int, ru_word: str, uz_meaning: str, example_ru: str = ""
) -> str:
    w_clean = (ru_word or "").strip()
    m_clean = (uz_meaning or "").strip()
    if not w_clean or not m_clean:
        return "Lug'atga saqlash uchun ruscha so'z va o'zbekcha ma'nosi kerak."

    with sqlite3.connect(DB_PATH) as conn:
        existing = conn.execute(
            "SELECT id FROM russian_vocabulary WHERE user_id = ? AND LOWER(ru_word) = LOWER(?)",
            (user_id, w_clean),
        ).fetchone()
        if existing:
            conn.execute(
                "UPDATE russian_vocabulary SET uz_meaning = ?, example_ru = ? WHERE id = ?",
                (m_clean[:160], (example_ru or "")[:200], existing[0]),
            )
        else:
            conn.execute(
                """
                INSERT INTO russian_vocabulary (user_id, ru_word, uz_meaning, example_ru)
                VALUES (?, ?, ?, ?)
                """,
                (user_id, w_clean[:120], m_clean[:160], (example_ru or "")[:200]),
            )
        conn.commit()
    return f"Lug'atga saqlandi: '{w_clean}' — {m_clean}"


def get_russian_vocab_list(user_id: int, limit: int = 25) -> list[tuple]:
    with sqlite3.connect(DB_PATH) as conn:
        return conn.execute(
            """
            SELECT id, ru_word, uz_meaning, example_ru
            FROM russian_vocabulary
            WHERE user_id = ?
            ORDER BY id DESC
            LIMIT ?
            """,
            (user_id, limit),
        ).fetchall()


def has_seen_yt_count() -> int:
    with sqlite3.connect(DB_PATH) as conn:
        row = conn.execute("SELECT COUNT(*) FROM seen_yt_items").fetchone()
        return int(row[0]) if row else 0


def is_yt_item_seen(item_key: str) -> bool:
    with sqlite3.connect(DB_PATH) as conn:
        row = conn.execute(
            "SELECT 1 FROM seen_yt_items WHERE item_key = ?", (item_key,)
        ).fetchone()
        return bool(row)


def mark_yt_item_seen(item_key: str, kind: str, title: str, channel: str):
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute(
            """
            INSERT OR IGNORE INTO seen_yt_items (item_key, kind, title, channel)
            VALUES (?, ?, ?, ?)
            """,
            (item_key, kind, title[:200], channel[:120]),
        )
        conn.commit()


def save_message_to_db(user_id: int, role: str, text: str):
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute(
            "INSERT INTO chat_history (user_id, role, text) VALUES (?, ?, ?)",
            (user_id, role, text),
        )
        conn.commit()


def load_history_from_db(user_id: int) -> list[types.Content]:
    with sqlite3.connect(DB_PATH) as conn:
        cursor = conn.execute(
            """
            SELECT role, text FROM (
                SELECT id, role, text FROM chat_history
                WHERE user_id = ?
                ORDER BY id DESC
                LIMIT ?
            ) ORDER BY id ASC
            """,
            (user_id, MAX_HISTORY_MESSAGES),
        )
        rows = cursor.fetchall()

    return [
        types.Content(role=role, parts=[types.Part.from_text(text=text)])
        for role, text in rows
    ]


def clear_history_in_db(user_id: int):
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute("DELETE FROM chat_history WHERE user_id = ?", (user_id,))
        conn.commit()


# --- 5. Markaziy Bank (CBU) Valyuta Kurslari, Taqiqlangan Kontent Filtri, Ishonchli PDF Kitob Yuklash va YouTube ---
async def fetch_cbu_currency_rates(query: str) -> str | None:
    url = "https://cbu.uz/uz/arkhiv-kursov-valyut/json/"
    async with aiohttp.ClientSession() as session:
        async with session.get(url, timeout=aiohttp.ClientTimeout(total=10)) as resp:
            if resp.status != 200:
                return None
            data = await resp.json()

    if not isinstance(data, list) or not data:
        return None

    q = query.lower()
    target_codes = ["USD", "EUR", "RUB"]
    if "dollar" in q or "dollr" in q or "usd" in q:
        target_codes = ["USD"]
    elif "yevro" in q or "evro" in q or "eur" in q:
        target_codes = ["EUR"]
    elif "rubl" in q or "rub" in q:
        target_codes = ["RUB"]

    lines = []
    rate_date = ""
    for item in data:
        code = item.get("Ccy")
        if code in target_codes:
            rate_date = item.get("Date", "")
            name = item.get("CcyNm_UZ", code)
            rate = item.get("Rate", "")
            diff = item.get("Diff", "")
            sign = "+" if diff and not str(diff).startswith("-") and float(diff) > 0 else ""
            lines.append(f"• 1 {name} ({code}) = {rate} so'm ({sign}{diff})")

    if not lines:
        return None

    header = f"Janob, O‘zbekiston Respublikasi Markaziy bankining {rate_date} sanadagi rasmiy valyuta kursi:\n"
    return header + "\n".join(lines) + "\n\nManba: https://cbu.uz"


def _get_custom_blocked_channels() -> tuple[str, ...]:
    raw = os.getenv("BLOCKED_YT_CHANNELS", "")
    return tuple(c.strip().lower() for c in raw.split(",") if c.strip())


def is_prohibited_uzb_content(
    text: str, channel: str = "", description: str = ""
) -> bool:
    normalized = f"{text} {channel} {description}".lower()
    normalized = normalized.replace("ʻ", "'").replace("’", "'").replace("‘", "'")

    if any(bad in normalized for bad in UZB_PROHIBITED_KEYWORDS):
        return True

    custom_blocked = _get_custom_blocked_channels()
    if custom_blocked and any(ch in normalized for ch in custom_blocked):
        return True

    return False


def _is_trusted_book_url(url: str) -> bool:
    try:
        host = (urlparse(url).hostname or "").lower()
    except Exception:
        return False
    return any(host == dom or host.endswith("." + dom) for dom in TRUSTED_BOOK_SITES)


def _extract_book_search_title(raw_text: str) -> str:
    cleaned = re.sub(
        r"\b(jarvis|menga|kitob|kitobni|kitobini|asar|asarini|roman|romanini|qissa|qissasini|darslik|qo'llanma|qollanma|pdf|farmat|format|farmatda|formatda|holatda|holatida|ko'rinishda|korinishda|yuklab|yukla|yuklaver|tortib|tort|skachat|topib|top|ber|bersang|bersinda|ishonchli|ochiq|manbadan|manbalardan|elektron|fayl|qilib)\b",
        " ",
        raw_text,
        flags=re.IGNORECASE,
    )
    cleaned = re.sub(r"\s+", " ", cleaned).strip(" -.,!?\"'")
    return cleaned or raw_text.strip()


async def _try_download_direct_pdf(
    session: aiohttp.ClientSession, url: str, max_bytes: int = 48 * 1024 * 1024
) -> tuple[bytes | None, str | None]:
    if is_prohibited_uzb_content(url):
        return None, None

    try:
        async with session.get(
            url, allow_redirects=True, timeout=aiohttp.ClientTimeout(total=25)
        ) as resp:
            if resp.status != 200:
                return None, None
            final_url = str(resp.url)
            if is_prohibited_uzb_content(final_url):
                return None, None

            ctype = (resp.headers.get("Content-Type") or "").lower()
            raw = await resp.content.read(max_bytes + 1)
            if len(raw) > max_bytes:
                return None, final_url

            if raw.startswith(b"%PDF") or "application/pdf" in ctype or final_url.lower().endswith(".pdf"):
                if raw.startswith(b"%PDF"):
                    return raw, final_url

            if "text/html" in ctype and _is_trusted_book_url(final_url):
                html_text = raw.decode("utf-8", errors="ignore")
                pdf_links = re.findall(
                    r'href=["\']([^"\']+\.pdf(?:\?[^"\']*)?)["\']',
                    html_text,
                    flags=re.IGNORECASE,
                )
                for rel_link in pdf_links[:4]:
                    abs_pdf_url = urljoin(final_url, html.unescape(rel_link))
                    if is_prohibited_uzb_content(abs_pdf_url):
                        continue
                    try:
                        async with session.get(
                            abs_pdf_url,
                            allow_redirects=True,
                            timeout=aiohttp.ClientTimeout(total=25),
                        ) as pdf_resp:
                            if pdf_resp.status == 200:
                                pdf_data = await pdf_resp.content.read(max_bytes + 1)
                                if len(pdf_data) <= max_bytes and pdf_data.startswith(b"%PDF"):
                                    return pdf_data, str(pdf_resp.url)
                    except Exception:
                        continue
    except Exception as e:
        logging.warning(f"PDF havolasini yuklashda xato ({url}): {e}")

    return None, None


async def _search_archive_org_pdf(
    session: aiohttp.ClientSession, book_title: str
) -> list[tuple[str, str]]:
    api_url = (
        "https://archive.org/advancedsearch.php?"
        f"q={quote_plus(book_title + ' AND mediatype:texts')}"
        "&fl[]=identifier,title&rows=4&page=1&output=json"
    )
    results: list[tuple[str, str]] = []
    try:
        async with session.get(api_url, timeout=aiohttp.ClientTimeout(total=12)) as resp:
            if resp.status != 200:
                return results
            data = await resp.json()
        docs = data.get("response", {}).get("docs", [])
        for doc in docs:
            ident = doc.get("identifier")
            title = doc.get("title") or ident or book_title
            if not ident or is_prohibited_uzb_content(f"{title} {ident}"):
                continue
            meta_url = f"https://archive.org/metadata/{ident}/files"
            async with session.get(meta_url, timeout=aiohttp.ClientTimeout(total=10)) as m_resp:
                if m_resp.status != 200:
                    continue
                m_data = await m_resp.json()
            for f in m_data.get("result", []):
                fname = f.get("name") or ""
                if fname.lower().endswith(".pdf"):
                    dl_url = f"https://archive.org/download/{ident}/{quote_plus(fname)}"
                    results.append((str(title), dl_url))
                    break
    except Exception as e:
        logging.warning(f"Archive.org PDF qidiruvida xato: {e}")
    return results


async def fetch_trusted_open_book_pdf(
    user_id: int, raw_query: str
) -> tuple[bytes | None, str, str, list[str]]:
    book_title = _extract_book_search_title(raw_query)
    if is_prohibited_uzb_content(book_title):
        raise PermissionError(
            "O‘zbekiston Respublikasi qonunchiligida taqiqlangan adabiyotlarni qidira olmayman."
        )

    trusted_filter = " OR ".join(f"site:{s}" for s in TRUSTED_BOOK_SITES)
    prompt = (
        f"Faqat ishonchli ochiq elektron kutubxonalardan ({trusted_filter}) "
        f"'{book_title}' kitobi/hujjati haqida aniq ma'lumot (muallifi, qisqa tavsifi) "
        f"va to'g'ridan-to'g'ri PDF yoki kitob sahifasi havolalarini keltir."
    )

    response, _, _ = await send_message_with_fallback(
        user_id, prompt, use_custom_tools=False, enable_google_search=True
    )

    summary_text = (response.text or "").strip()
    candidate_urls: list[str] = []
    source_lines: list[str] = []

    try:
        candidate = response.candidates[0]
        metadata = getattr(candidate, "grounding_metadata", None)
        chunks = getattr(metadata, "grounding_chunks", None) if metadata else None
        if chunks:
            for chunk in chunks:
                web_info = getattr(chunk, "web", None)
                uri = getattr(web_info, "uri", None) if web_info else None
                title = (getattr(web_info, "title", None) if web_info else None) or "Manba"
                if not uri or is_prohibited_uzb_content(title, uri):
                    continue
                if _is_trusted_book_url(uri) and uri not in candidate_urls:
                    candidate_urls.append(uri)
                    source_lines.append(f"• {title}: {uri}")
    except Exception:
        pass

    for u in re.findall(r"https?://[^\s\)\]>\"']+", summary_text):
        u_clean = u.rstrip(".,;:!?")
        if _is_trusted_book_url(u_clean) and u_clean not in candidate_urls:
            candidate_urls.append(u_clean)
            source_lines.append(f"• Manba: {u_clean}")

    candidate_urls.sort(key=lambda u: 0 if ".pdf" in u.lower() else 1)

    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"
    }
    pdf_bytes: bytes | None = None
    downloaded_from: str = ""

    async with aiohttp.ClientSession(headers=headers) as session:
        for url in candidate_urls[:6]:
            data, final_pdf_url = await _try_download_direct_pdf(session, url)
            if data:
                pdf_bytes = data
                downloaded_from = final_pdf_url or url
                if downloaded_from not in "\n".join(source_lines):
                    source_lines.insert(0, f"• PDF manba: {downloaded_from}")
                break

        if not pdf_bytes:
            archive_hits = await _search_archive_org_pdf(session, book_title)
            for arch_title, arch_url in archive_hits[:3]:
                data, final_pdf_url = await _try_download_direct_pdf(session, arch_url)
                if data:
                    pdf_bytes = data
                    downloaded_from = final_pdf_url or arch_url
                    source_lines.insert(0, f"• Archive.org ({arch_title}): {downloaded_from}")
                    break

    safe_pdf_name = _safe_filename(book_title[:60], ".pdf")
    return pdf_bytes, safe_pdf_name, summary_text, source_lines[:4]


async def fetch_public_telegram_channel_posts(
    channel_or_url: str, keyword: str = "", limit: int = 6
) -> list[dict]:
    if is_prohibited_uzb_content(f"{channel_or_url} {keyword}"):
        raise PermissionError(
            "O‘zbekiston Respublikasi qonunchiligida taqiqlangan manbalar tekshirilmaydi."
        )

    m = TELEGRAM_URL_PATTERN.search(channel_or_url)
    if m:
        username = m.group(1)
    else:
        username = re.sub(r"[^a-zA-Z0-9_]", "", channel_or_url.lstrip("@").strip())

    if not username or len(username) < 4:
        return []

    web_url = f"https://t.me/s/{username}"
    if keyword:
        web_url += f"?q={keyword}"

    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"
    }
    async with aiohttp.ClientSession(headers=headers) as session:
        async with session.get(web_url, timeout=aiohttp.ClientTimeout(total=15)) as resp:
            if resp.status != 200:
                return []
            page_html = await resp.text()

    blocks = re.findall(
        r'<div class="tgme_widget_message_wrap[\s\S]*?(?=<div class="tgme_widget_message_wrap|</section>)',
        page_html,
    )
    posts = []
    kw_lower = keyword.lower().strip()

    for block in reversed(blocks):
        post_link_m = re.search(
            rf'href="(https://t\.me/{re.escape(username)}/\d+)"', block
        )
        post_url = post_link_m.group(1) if post_link_m else f"https://t.me/{username}"

        text_m = re.search(
            r'<div class="tgme_widget_message_text[^"]*"[^>]*>([\s\S]*?)</div>', block
        )
        raw_text = text_m.group(1) if text_m else ""
        clean_text = re.sub(r"<br\s*/?>", "\n", raw_text)
        clean_text = re.sub(r"<[^>]+>", "", clean_text)
        clean_text = html.unescape(clean_text).strip()

        media_tag = ""
        if "tgme_widget_message_audio" in block or "tgme_widget_message_document" in block:
            doc_m = re.search(
                r'<div class="tgme_widget_message_document_title"[^>]*>([\s\S]*?)</div>',
                block,
            )
            doc_name = (
                html.unescape(re.sub(r"<[^>]+>", "", doc_m.group(1))).strip()
                if doc_m
                else "Audio/Fayl"
            )
            media_tag = f"[Fayl: {doc_name}] "
        elif "tgme_widget_message_video" in block:
            media_tag = "[Video] "

        combined = f"{media_tag}{clean_text}".strip()
        if not combined:
            continue
        if is_prohibited_uzb_content(combined, username):
            continue
        if kw_lower and kw_lower not in combined.lower():
            continue

        posts.append(
            {
                "channel": f"@{username}",
                "text": combined[:350],
                "url": post_url,
            }
        )
        if len(posts) >= limit:
            break

    return posts


def _prepare_youtube_cookie_file(out_dir: str) -> str | None:
    raw_cookies = os.getenv("YOUTUBE_COOKIES", "").strip()
    if not raw_cookies:
        return None

    fixed_lines = ["# Netscape HTTP Cookie File"]
    for raw_line in raw_cookies.replace("\r\n", "\n").split("\n"):
        line = raw_line.strip()
        if not line or line.startswith("#"):
            continue

        if "\t" in line:
            parts = line.split("\t")
        else:
            parts = line.split(None, 6)

        if len(parts) == 7:
            fixed_lines.append("\t".join(parts))

    if len(fixed_lines) <= 1:
        return None

    cookie_path = os.path.join(out_dir, "youtube_cookies.txt")
    with open(cookie_path, "w", encoding="utf-8", newline="\n") as f:
        f.write("\n".join(fixed_lines) + "\n")
    return cookie_path


def _resolve_yt_account_feed(section: str) -> tuple[str, str]:
    s = (section or "").lower().strip()
    if any(k in s for k in ("like", "yoqtir")):
        return ":ytliked", "Yoqtirilgan videolar (Liked Videos)"
    if any(k in s for k in ("sub", "obuna")):
        return ":ytsubs", "Obunalar lentasi (Subscriptions)"
    if any(k in s for k in ("hist", "tarix", "ko'rgan", "korgan")):
        return ":ythistory", "Ko'rish tarixi (History)"
    if any(k in s for k in ("rec", "tavsiya", "bosh sahifa", "home")):
        return ":ytrec", "Tavsiya etilgan videolar"
    return ":ytwatchlater", "Keyinroq ko'rish (Watch Later)"


def fetch_my_youtube_entries(
    section: str = "watch_later", limit: int = 10
) -> tuple[str, list[dict]]:
    feed_target, feed_label = _resolve_yt_account_feed(section)
    limit = max(1, min(int(limit), 25))

    with tempfile.TemporaryDirectory() as tmp_dir:
        cookie_file = _prepare_youtube_cookie_file(tmp_dir)
        if not cookie_file:
            raise RuntimeError(
                "YOUTUBE_COOKIES topilmadi. Shaxsiy akkaunt ma'lumotlari uchun Render’da YOUTUBE_COOKIES sozlangan bo‘lishi kerak."
            )

        opts = {
            "cookiefile": cookie_file,
            "extract_flat": "in_playlist",
            "playlistend": limit + 5,
            "skip_download": True,
            "quiet": True,
            "no_warnings": True,
        }

        with yt_dlp.YoutubeDL(opts) as ydl:
            info = ydl.extract_info(feed_target, download=False)

        entries = info.get("entries") if isinstance(info, dict) else None
        if not entries:
            return feed_label, []

        results = []
        for entry in entries:
            if not isinstance(entry, dict):
                continue
            title = entry.get("title") or "Nomsiz video"
            uploader = entry.get("uploader") or entry.get("channel") or ""
            desc = entry.get("description") or ""

            if is_prohibited_uzb_content(title, uploader, desc):
                continue

            vid_id = entry.get("id") or ""
            raw_url = entry.get("url") or entry.get("webpage_url") or ""
            if raw_url.startswith("http"):
                url = raw_url
            elif vid_id:
                url = f"https://www.youtube.com/watch?v={vid_id}"
            else:
                url = ""

            live_status = (entry.get("live_status") or "").lower()
            is_live = bool(entry.get("is_live")) or live_status in (
                "is_live",
                "live",
            )

            results.append(
                {
                    "index": len(results) + 1,
                    "id": vid_id,
                    "title": title,
                    "uploader": uploader,
                    "url": url,
                    "is_live": is_live,
                }
            )
            if len(results) >= limit:
                break

        return feed_label, results


def scan_subscriptions_for_new_and_live(limit: int = 12) -> dict:
    if not os.getenv("YOUTUBE_COOKIES", "").strip():
        return {"new_videos": [], "live_streams": []}

    _, sub_items = fetch_my_youtube_entries(section="subscriptions", limit=limit)
    first_run = has_seen_yt_count() == 0

    new_videos = []
    live_streams = []

    for item in sub_items:
        vid_id = item.get("id") or item.get("url") or item.get("title")
        if not vid_id:
            continue
        title = item.get("title") or "Nomsiz video"
        uploader = item.get("uploader") or "Noma'lum kanal"
        url = item.get("url") or ""
        is_live = bool(item.get("is_live"))

        if is_live:
            live_key = f"live:{vid_id}"
            if not is_yt_item_seen(live_key):
                mark_yt_item_seen(live_key, "live", title, uploader)
                live_streams.append(
                    {"title": title, "uploader": uploader, "url": url}
                )
        else:
            vid_key = f"video:{vid_id}"
            if not is_yt_item_seen(vid_key):
                mark_yt_item_seen(vid_key, "video", title, uploader)
                if not first_run:
                    new_videos.append(
                        {"title": title, "uploader": uploader, "url": url}
                    )

    return {"new_videos": new_videos[:4], "live_streams": live_streams[:4]}


def download_youtube_media(
    query_or_url: str, audio_only: bool, out_dir: str, link_only: bool = False
) -> tuple[str | None, str, str, list[dict]]:
    if is_prohibited_uzb_content(query_or_url):
        raise PermissionError(
            "O‘zbekiston Respublikasi qonunchiligida taqiqlangan ma’ruzalar, ekstremistik oqimlar "
            "yoki bloklangan kanal va videolarni qidira olmayman hamda yuklab bera olmayman."
        )

    out_tmpl = os.path.join(out_dir, "%(title).60s.%(ext)s")
    is_direct_url = bool(YOUTUBE_URL_PATTERN.search(query_or_url))
    target = query_or_url if is_direct_url else f"ytsearch8:{query_or_url}"
    cookie_file = _prepare_youtube_cookie_file(out_dir)

    base_opts = {
        "noplaylist": True,
        "default_search": "ytsearch",
        "quiet": True,
        "no_warnings": True,
        "extractor_args": {"youtube": {"player_client": ["android", "web", "mweb"]}},
    }
    if cookie_file:
        base_opts["cookiefile"] = cookie_file

    try:
        flat_opts = {**base_opts, "extract_flat": "in_playlist", "skip_download": True}
        with yt_dlp.YoutubeDL(flat_opts) as ydl:
            info = ydl.extract_info(target, download=False)
            candidates = (
                [e for e in info["entries"] if isinstance(e, dict)]
                if isinstance(info, dict) and "entries" in info and info["entries"]
                else ([info] if isinstance(info, dict) else [])
            )

            if not candidates:
                raise RuntimeError("YouTube qidiruvidan natija qaytmadi.")

            safe_candidates = []
            for cand in candidates:
                c_title = cand.get("title") or ""
                c_channel = cand.get("uploader") or cand.get("channel") or ""
                c_desc = cand.get("description") or ""
                if is_prohibited_uzb_content(c_title, c_channel, c_desc):
                    continue

                vid_id = cand.get("id") or ""
                raw_url = cand.get("url") or cand.get("webpage_url") or ""
                if raw_url.startswith("http"):
                    v_url = raw_url
                elif vid_id:
                    v_url = f"https://www.youtube.com/watch?v={vid_id}"
                else:
                    v_url = query_or_url if is_direct_url else ""

                safe_candidates.append(
                    {
                        "raw": cand,
                        "title": c_title or "YouTube Media",
                        "channel": c_channel,
                        "url": v_url,
                    }
                )

            if not safe_candidates:
                raise PermissionError(
                    "Topilgan kanal yoki video O‘zbekiston Respublikasida taqiqlangan manbalar ro‘yxatiga kiradi."
                )

            variants = safe_candidates[:5]
            selected_item = variants[0]
            title = selected_item["title"]
            video_url = selected_item["url"]

        if link_only:
            return None, title, video_url, variants

        if audio_only:
            dl_opts = {
                **base_opts,
                "format": "bestaudio/best",
                "outtmpl": out_tmpl,
            }
        else:
            dl_opts = {
                **base_opts,
                "format": "best[ext=mp4]/best[height<=720]/best",
                "outtmpl": out_tmpl,
            }

        try:
            with yt_dlp.YoutubeDL(dl_opts) as ydl:
                dl_info = ydl.extract_info(video_url or target, download=True)
                if isinstance(dl_info, dict) and "entries" in dl_info and dl_info["entries"]:
                    dl_info = dl_info["entries"][0]

                full_title = dl_info.get("title") or title
                full_channel = dl_info.get("uploader") or dl_info.get("channel") or ""
                full_desc = dl_info.get("description") or ""
                if is_prohibited_uzb_content(full_title, full_channel, full_desc):
                    raise PermissionError(
                        "Ushbu ma’ruza, kanal yoki video O‘zbekiston Respublikasida taqiqlangan, yuklash bekor qilindi."
                    )

                title = full_title
                downloaded_path = ydl.prepare_filename(dl_info)
                if not os.path.exists(downloaded_path):
                    files = [
                        p
                        for p in glob.glob(os.path.join(out_dir, "*"))
                        if os.path.abspath(p) != os.path.abspath(cookie_file or "")
                    ]
                    if not files:
                        return None, title, video_url, variants
                    downloaded_path = files[0]

                return downloaded_path, title, video_url, variants
        except PermissionError:
            raise
        except Exception as dl_err:
            logging.warning(f"Media fayl yuklanmadi, variantlar va havola qaytariladi: {dl_err}")
            return None, title, video_url, variants
    finally:
        if cookie_file and os.path.exists(cookie_file):
            try:
                os.remove(cookie_file)
            except OSError:
                pass


# --- 6. Eslatmalar, lex.uz Soliq Kalkulyatori, YouTube Akkaunt va Fayl Yaratish/Tahlil ---
def _safe_filename(filename: str, default_ext: str) -> str:
    clean = re.sub(r'[\\/*?:"<>|]', "_", filename.strip())
    if not clean:
        clean = f"jarvis_fayl{default_ext}"
    if not clean.lower().endswith(default_ext):
        clean += default_ext
    return clean


def _normalize_category(category: str | None) -> str:
    c = (category or "umumiy").strip().lower()
    if any(k in c for k in ("soliq", "buxgalter", "qqs", "hisobot")):
        return "soliq"
    if any(k in c for k in ("ish", "ofis", "mijoz", "topshiriq")):
        return "ish"
    if any(k in c for k in ("o'qish", "oqish", "rus", "dars", "kitob", "o'rgan")):
        return "o'qish"
    if any(k in c for k in ("shaxsiy", "uy", "sog'liq", "sogliq", "oila")):
        return "shaxsiy"
    return "umumiy"


def _find_unicode_ttf_font() -> str | None:
    candidates = [
        "DejaVuSans.ttf",
        "NotoSans-Regular.ttf",
        "ArialUnicode.ttf",
        os.path.join("fonts", "DejaVuSans.ttf"),
        os.path.join("fonts", "NotoSans-Regular.ttf"),
        r"C:\Windows\Fonts\arial.ttf",
        r"C:\Windows\Fonts\DejaVuSans.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
    ]
    for path in candidates:
        if path and os.path.exists(path):
            return path
    return None


def _build_pdf_bytes_from_text(title: str, content: str) -> bytes:
    clean_title = (title or "").strip()
    clean_content = (content or "").strip()

    pdf = FPDF()
    pdf.add_page()
    pdf.set_auto_page_break(auto=True, margin=15)

    font_path = _find_unicode_ttf_font()
    if font_path:
        pdf.add_font("JarvisUni", style="", fname=font_path)
        pdf.add_font("JarvisUni", style="B", fname=font_path)
        body_font = "JarvisUni"
        title_font = "JarvisUni"
    else:
        body_font = "Helvetica"
        title_font = "Helvetica"
        replacements = {
            "‘": "'",
            "’": "'",
            "“": '"',
            "”": '"',
            "—": "-",
            "–": "-",
            "…": "...",
            "ʻ": "'",
            "ʼ": "'",
        }
        for k, v in replacements.items():
            clean_title = clean_title.replace(k, v)
            clean_content = clean_content.replace(k, v)
        clean_title = clean_title.encode("latin-1", "replace").decode("latin-1")
        clean_content = clean_content.encode("latin-1", "replace").decode("latin-1")

    if clean_title:
        pdf.set_font(title_font, style="B", size=16)
        pdf.multi_cell(0, 10, text=clean_title)
        pdf.ln(4)

    pdf.set_font(body_font, style="", size=12)
    pdf.multi_cell(0, 8, text=clean_content)
    return bytes(pdf.output())


def extract_text_and_formulas_from_xlsx(xlsx_bytes: bytes) -> str:
    wb = load_workbook(io.BytesIO(xlsx_bytes), data_only=False)
    wb_val = load_workbook(io.BytesIO(xlsx_bytes), data_only=True)
    parts: list[str] = []

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        ws_v = wb_val[sheet_name]
        rows_txt: list[str] = [f"\n[Sheet: {sheet_name}]"]
        error_tokens = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!")

        for r in range(1, min(ws.max_row, 80) + 1):
            row_cells: list[str] = []
            has_content = False
            for c in range(1, min(ws.max_column, 20) + 1):
                col_let = get_column_letter(c)
                f_val = ws.cell(row=r, column=c).value
                c_val = ws_v.cell(row=r, column=c).value
                if f_val is not None:
                    has_content = True
                    f_str = str(f_val)
                    if f_str.startswith("="):
                        row_cells.append(f"{col_let}{r}: formula={f_str} (qiymat={c_val})")
                    elif any(err in f_str for err in error_tokens) or (
                        c_val is not None and any(err in str(c_val) for err in error_tokens)
                    ):
                        row_cells.append(f"{col_let}{r}: [XATO: {f_str} / {c_val}]")
                    else:
                        row_cells.append(f"{col_let}{r}={f_str}")
            if has_content:
                rows_txt.append(f"Qator {r}: " + " | ".join(row_cells))

        if len(rows_txt) > 1:
            parts.append("\n".join(rows_txt))

    return "\n".join(parts)


async def fetch_lex_uz_tax_rate(
    user_id: int,
    tax_topic: str,
    article_hint: str = "",
    default_rate: float = 12.0,
) -> tuple[float, str, str]:
    source_url = "https://lex.uz/docs/-4674902"
    search_terms = " ".join(
        x for x in ("Soliq kodeksi", article_hint, tax_topic, "stavka") if x
    ).strip()

    candidate_urls = [
        "https://lex.uz/docs/-4674902",
        f"https://lex.uz/search/all?query={quote_plus(search_terms)}",
    ]
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
        "Accept-Language": "uz,ru;q=0.9,en;q=0.8",
    }

    try:
        async with aiohttp.ClientSession(headers=headers) as session:
            for url in candidate_urls:
                async with session.get(
                    url, timeout=aiohttp.ClientTimeout(total=12)
                ) as resp:
                    if resp.status != 200:
                        continue
                    raw_html = await resp.text()
                    plain = re.sub(r"<[^>]+>", " ", raw_html)
                    plain = html.unescape(re.sub(r"\s+", " ", plain)).strip()

                    if article_hint:
                        idx = plain.lower().find(article_hint.lower())
                        if idx != -1:
                            snippet = plain[max(0, idx - 120) : idx + 1000].strip()
                            pct_m = re.search(
                                r"(\d+(?:[.,]\d+)?)\s*(?:foiz|%)", snippet.lower()
                            )
                            if pct_m:
                                rate_val = float(pct_m.group(1).replace(",", "."))
                                if 0 < rate_val <= 100:
                                    return rate_val, snippet, url
    except Exception as lex_err:
        logging.warning(f"lex.uz to'g'ridan-to'g'ri o'qishda xato: {lex_err}")

    try:
        prompt = (
            f"Faqat site:lex.uz manbasidan O'zbekiston Respublikasi Soliq kodeksi bo'yicha "
            f"'{search_terms}' mavzusidagi asosiy foiz stavkasini (raqamda) va o'sha moddada nima yozilganini to'liqroq ko'rsat. "
            f"Javobning birinchi qatorida STAVKA: <son>% formatida yoz, keyingi qatorlarda modda raqami, moddada yozilgan to'liq qoida va lex.uz havolasini ber."
        )
        resp_ai, _, _ = await send_message_with_fallback(
            user_id, prompt, use_custom_tools=False, enable_google_search=True
        )
        ai_txt = (resp_ai.text or "").strip()

        try:
            chunks = getattr(
                resp_ai.candidates[0].grounding_metadata, "grounding_chunks", None
            )
            if chunks:
                for ch in chunks:
                    uri = getattr(getattr(ch, "web", None), "uri", None)
                    if uri and "lex.uz" in uri.lower():
                        source_url = uri
                        break
        except Exception:
            pass

        stavka_m = re.search(
            r"STAVKA\s*:\s*(\d+(?:[.,]\d+)?)\s*%", ai_txt, flags=re.IGNORECASE
        )
        if stavka_m:
            rate_val = float(stavka_m.group(1).replace(",", "."))
            if 0 < rate_val <= 100:
                clean_excerpt = re.sub(
                    r"^STAVKA\s*:\s*\d+(?:[.,]\d+)?\s*%?\s*",
                    "",
                    ai_txt,
                    flags=re.IGNORECASE,
                ).strip()
                return rate_val, clean_excerpt[:1400], source_url
    except Exception as search_err:
        logging.warning(f"site:lex.uz qidiruv orqali stavka olishda xato: {search_err}")

    return default_rate, "", source_url


def calculate_vat_and_depreciation(
    amount: float,
    vat_rate: float = 12.0,
    mode: str = "extract_vat",
    useful_life_years: float = 5.0,
    tax_label: str = "",
    lex_excerpt: str = "",
    lex_url: str = "https://lex.uz/docs/-4674902",
) -> str:
    m = (mode or "").strip().lower()
    rate_factor = vat_rate / 100.0
    label = (tax_label or "").strip()
    excerpt_block = (
        f"\nlex.uz modda matni va tafsiloti:\n{lex_excerpt.strip()}\n"
        if lex_excerpt and lex_excerpt.strip()
        else ""
    )

    if m in ("income_tax", "daromad", "jshds"):
        tax_sum = amount * rate_factor
        net_amount = amount - tax_sum
        return (
            f"Soliq turi: Jismoniy shaxslardan olinadigan daromad solig'i (JShDS)\n"
            f"Huquqiy asos: O'zbekiston Respublikasi Soliq kodeksi, 381-modda (O'zbekiston Respublikasining rezidentlari bo'lgan jismoniy shaxslar uchun soliq stavkalari)\n"
            f"Modda mazmuni (to'liq qoidasi): Ushbu modda rezident jismoniy shaxslarning soliq solinadigan daromadlariga nisbatan qo'llaniladigan soliq stavkalarini belgilaydi. "
            f"Asosiy daromadlar bo'yicha standart soliq stavkasi 12 foiz miqdorida qo'llaniladi (ayrim maxsus daromad turlari va imtiyozli holatlar Kodeksning tegishli qismlari/moddalari bilan tartibga solinadi). "
            f"Soliq agenti (ish beruvchi yoki daromad to'lovchi) soliq solinadigan bazadan belgilangan foizda daromad solig'ini ushlab qoladi."
            f"{excerpt_block}\n"
            f"Qo'llangan stavka (lex.uz asosida): {vat_rate:g}%\n"
            f"Hisob-kitob: {amount:,.2f} × {vat_rate:g}% = {tax_sum:,.2f}\n"
            f"• Daromad summasi: {amount:,.2f} so'm\n"
            f"• Daromad solig'i ({vat_rate:g}%): {tax_sum:,.2f} so'm\n"
            f"• Soliqdan keyingi (sof) summa: {net_amount:,.2f} so'm\n"
            f"Rasmiy manba: {lex_url}"
        )

    if m in ("depreciation", "amortizatsiya", "os"):
        years = max(useful_life_years, 0.1)
        annual = amount / years
        monthly = annual / 12.0
        return (
            f"Amal turi: Asosiy vositalar amortizatsiyasi\n"
            f"Huquqiy asos: O'zbekiston Respublikasi Soliq kodeksi, 306-modda (Amortizatsiya xarajatlari)\n"
            f"Modda mazmuni (to'liq qoidasi): Ushbu modda soliq solish maqsadida amortizatsiya qilinadigan aktivlar (asosiy vositalar va nomoddiy aktivlar) bo'yicha amortizatsiya xarajatlarini hisoblash va chegirish tartibini belgilaydi. "
            f"Amortizatsiya aktivning boshlang'ich qiymati (yoki qayta baholangan/qoldiq qiymati) va foydali xizmat muddati (yoki belgilangan amortizatsiya normalari) asosida hisoblanadi; "
            f"faoliyatda foydalanilmaydigan yoki konservatsiyadagi aktivlar bo'yicha o'ziga xos qoidalar Kodeksning tegishli normalariga muvofiq qo'llaniladi."
            f"{excerpt_block}\n"
            f"• Boshlang'ich qiymat: {amount:,.2f} so'm\n"
            f"• Foydali xizmat muddati: {years:g} yil\n"
            f"• Yillik amortizatsiya: {annual:,.2f} so'm\n"
            f"• Oylik amortizatsiya: {monthly:,.2f} so'm\n"
            f"Rasmiy manba: {lex_url}"
        )

    if m in ("custom_tax", "other_tax", "soliq"):
        tax_sum = amount * rate_factor
        net_amount = amount - tax_sum
        gross_with_tax = amount + tax_sum
        tax_name = label or "Ko'rsatilgan soliq"
        t_low = tax_name.lower()

        if "foyda" in t_low:
            modda_info = (
                "O'zbekiston Respublikasi Soliq kodeksi, 337-modda (Foyda solig'i stavkalari) — "
                "soliq solinadigan foyda (jami daromaddan chegiriladigan xarajatlar va imtiyozlar ayirilgandan keyingi summa) bo'yicha "
                "belgilangan asosiy va tabaqalashtirilgan stavkalarni tartibga soladi."
            )
        elif "aylanma" in t_low:
            modda_info = (
                "O'zbekiston Respublikasi Soliq kodeksi, 467-modda (Aylanmadan olinadigan soliq stavkalari) — "
                "aylanmadan olinadigan soliq to'lovchilarining jami tushumi/aylanmasiga nisbatan qo'llaniladigan "
                "asosiy va faoliyat turiga ko'ra farqlanuvchi soliq stavkalarini belgilaydi."
            )
        elif "ijtimoiy" in t_low:
            modda_info = (
                "O'zbekiston Respublikasi Soliq kodeksi, 405-modda (Ijtimoiy soliq stavkalari) — "
                "ish haqi va boshqa mehnatga haq to'lash tarzidagi daromadlarga nisbatan "
                "soliq to'lovchi toifalariga qarab ijtimoiy soliq stavkalarini belgilaydi."
            )
        elif "mol-mulk" in t_low or "mol mulk" in t_low:
            modda_info = (
                "O'zbekiston Respublikasi Soliq kodeksi, 415 va 422-moddalar (Yuridik va jismoniy shaxslar mol-mulkiga solinadigan soliq stavkalari) — "
                "ko'chmas mulk obyektlarining soliq solinadigan bazasi va kadastr/buxgalteriya qiymatiga nisbatan stavkalarni belgilaydi."
            )
        elif "yer" in t_low:
            modda_info = (
                "O'zbekiston Respublikasi Soliq kodeksi, 429-modda (Yer solig'i stavkalari) — "
                "yer uchastkalarining toifasi, joylashuvi va maydoniga qarab yer solig'i stavkalarini belgilaydi."
            )
        else:
            modda_info = (
                "O'zbekiston Respublikasi Soliq kodeksi (tegishli maxsus bo'lim/modda) — "
                "soliq bazasi, soliq stavkasi va soliqni hisoblab chiqarish tartibini belgilaydi."
            )

        return (
            f"Soliq turi: {tax_name}\n"
            f"Huquqiy asos: {modda_info}"
            f"{excerpt_block}\n"
            f"Qo'llangan stavka (lex.uz asosida): {vat_rate:g}%\n"
            f"Hisob-kitob: {amount:,.2f} × {vat_rate:g}% = {tax_sum:,.2f}\n"
            f"• Boshlang'ich / soliq solinadigan summa: {amount:,.2f} so'm\n"
            f"• Hisoblangan soliq ({vat_rate:g}%): {tax_sum:,.2f} so'm\n"
            f"• Soliq chegirilgandan keyingi qoldiq: {net_amount:,.2f} so'm\n"
            f"• Soliq ustiga qo'shilganda jami: {gross_with_tax:,.2f} so'm\n"
            f"Rasmiy manba: {lex_url}"
        )

    if m in ("add_vat", "add", "qoshish", "qo'shish"):
        vat_sum = amount * rate_factor
        total = amount + vat_sum
        return (
            f"Soliq turi: QQS qo'shish (Qo'shilgan qiymat solig'i)\n"
            f"Huquqiy asos: O'zbekiston Respublikasi Soliq kodeksi, 258-modda (Soliq stavkalari)\n"
            f"Modda mazmuni (to'liq qoidasi): Ushbu modda tovarlar (xizmatlar)ni realizatsiya qilish aylanmasiga va tovarlar importiga "
            f"nisbatan qo'shilgan qiymat solig'i stavkalarini belgilaydi. Soliq bazasiga belgilangan foiz stavkasida QQS qo'shilib, "
            f"hisob-faktura va hisob-kitob hujjatlarida soliq summasi alohida ajratib ko'rsatiladi."
            f"{excerpt_block}\n"
            f"Qo'llangan stavka (lex.uz asosida): {vat_rate:g}%\n"
            f"• Asosiy summa (QQSsiz): {amount:,.2f} so'm\n"
            f"• QQS ({vat_rate:g}%): {vat_sum:,.2f} so'm\n"
            f"• QQS bilan jami summa: {total:,.2f} so'm\n"
            f"Rasmiy manba: {lex_url}"
        )

    base_amount = amount / (1.0 + rate_factor)
    vat_sum = amount - base_amount
    return (
        f"Soliq turi: QQS ajratish (Qo'shilgan qiymat solig'i)\n"
        f"Huquqiy asos: O'zbekiston Respublikasi Soliq kodeksi, 258-modda (Soliq stavkalari)\n"
        f"Modda mazmuni (to'liq qoidasi): Ushbu modda qo'shilgan qiymat solig'i stavkalarini belgilaydi. "
        f"Agar summa QQSni o'z ichiga olgan holda ko'rsatilgan bo'lsa, undagi QQS ulushi S / (1 + stavka) formulasi orqali "
        f"asosiy (QQSsiz) summa va soliq summasiga ajratib hisoblanadi."
        f"{excerpt_block}\n"
        f"Qo'llangan stavka (lex.uz asosida): {vat_rate:g}%\n"
        f"• Jami summa (QQS bilan): {amount:,.2f} so'm\n"
        f"• Ajratilgan QQS ({vat_rate:g}%): {vat_sum:,.2f} so'm\n"
        f"• QQSsiz asosiy summa: {base_amount:,.2f} so'm\n"
        f"Rasmiy manba: {lex_url}"
    )


def create_tools_for_user(
    user_id: int,
    generated_files: list,
    yt_download_requests: list,
):
    def set_reminder(
        remind_at_iso: str,
        reminder_text: str,
        is_daily: bool = False,
        category: str = "umumiy",
    ) -> str:
        try:
            dt = datetime.strptime(remind_at_iso, "%Y-%m-%d %H:%M:%S").replace(
                tzinfo=LOCAL_TZ
            )
            now = datetime.now(LOCAL_TZ)

            if dt <= now:
                if is_daily:
                    while dt <= now:
                        dt += timedelta(days=1)
                else:
                    return (
                        f"Xatolik: Ko'rsatilgan vaqt ({remind_at_iso}) allaqachon o'tib ketgan. "
                        f"Hozirgi vaqt: {now.strftime('%Y-%m-%d %H:%M:%S')}."
                    )

            cat = _normalize_category(category)
            with sqlite3.connect(DB_PATH) as conn:
                cursor = conn.execute(
                    "INSERT INTO reminders (user_id, remind_at, message, category, is_daily) VALUES (?, ?, ?, ?, ?)",
                    (
                        user_id,
                        dt.strftime("%Y-%m-%d %H:%M:%S"),
                        reminder_text,
                        cat,
                        int(is_daily),
                    ),
                )
                new_id = cursor.lastrowid
                conn.commit()

            mode_label = "har kuni takrorlanadigan" if is_daily else "bir martalik"
            return (
                f"Muvaffaqiyatli saqlandi [ID: {new_id} | {cat}]: '{reminder_text}' ({mode_label}) "
                f"eslatmasi {dt.strftime('%Y-%m-%d %H:%M:%S')} ga o'rnatildi."
            )
        except ValueError:
            return "Xatolik: Vaqt formati noto'g'ri. 'YYYY-MM-DD HH:MM:SS' formatidan foydalanish kerak."

    def update_reminder(
        reminder_id: int,
        new_remind_at_iso: str | None = None,
        new_text: str | None = None,
        new_category: str | None = None,
    ) -> str:
        with sqlite3.connect(DB_PATH) as conn:
            row = conn.execute(
                "SELECT remind_at, message, category FROM reminders WHERE id = ? AND user_id = ? AND is_sent = 0",
                (reminder_id, user_id),
            ).fetchone()
            if not row:
                return f"Xatolik: ID={reminder_id} raqamli faol eslatma topilmadi."

            cur_time, cur_msg, cur_cat = row
            final_time = cur_time
            if new_remind_at_iso and new_remind_at_iso.strip():
                try:
                    dt = datetime.strptime(
                        new_remind_at_iso.strip(), "%Y-%m-%d %H:%M:%S"
                    ).replace(tzinfo=LOCAL_TZ)
                    final_time = dt.strftime("%Y-%m-%d %H:%M:%S")
                except ValueError:
                    return "Xatolik: Yangi vaqt 'YYYY-MM-DD HH:MM:SS' formatida bo'lishi kerak."

            final_msg = (new_text or cur_msg).strip()
            final_cat = _normalize_category(new_category) if new_category else cur_cat

            conn.execute(
                "UPDATE reminders SET remind_at = ?, message = ?, category = ? WHERE id = ? AND user_id = ?",
                (final_time, final_msg, final_cat, reminder_id, user_id),
            )
            conn.commit()

        return (
            f"Yangilandi [ID: {reminder_id} | {final_cat}]: '{final_msg}' "
            f"eslatmasi {final_time} ga ko'chirildi/yangilandi."
        )

    def list_reminders(category: str | None = None) -> str:
        with sqlite3.connect(DB_PATH) as conn:
            if category and category.lower() not in ("all", "barchasi", "hammasi"):
                cat = _normalize_category(category)
                cursor = conn.execute(
                    """
                    SELECT id, remind_at, message, category, is_daily FROM reminders
                    WHERE user_id = ? AND is_sent = 0 AND category = ?
                    ORDER BY remind_at ASC
                    """,
                    (user_id, cat),
                )
            else:
                cursor = conn.execute(
                    """
                    SELECT id, remind_at, message, category, is_daily FROM reminders
                    WHERE user_id = ? AND is_sent = 0
                    ORDER BY category ASC, remind_at ASC
                    """,
                    (user_id,),
                )
            rows = cursor.fetchall()

        if not rows:
            return "Hozirda faol eslatmalar mavjud emas."
        result = ["Faol eslatmalar ro'yxati:"]
        for r_id, r_time, r_msg, r_cat, r_daily in rows:
            tag = "[Har kuni]" if r_daily else "[Bir martalik]"
            result.append(f"- ID: {r_id} | [{r_cat}] {tag} {r_time} — {r_msg}")
        return "\n".join(result)

    def delete_reminder(reminder_id: int) -> str:
        with sqlite3.connect(DB_PATH) as conn:
            cursor = conn.execute(
                "SELECT message FROM reminders WHERE id = ? AND user_id = ? AND is_sent = 0",
                (reminder_id, user_id),
            )
            row = cursor.fetchone()
            if not row:
                return f"Xatolik: ID={reminder_id} raqamli faol eslatma topilmadi."

            conn.execute(
                "DELETE FROM reminders WHERE id = ? AND user_id = ?",
                (reminder_id, user_id),
            )
            conn.commit()

        return f"Bekor qilindi: [ID: {reminder_id}] '{row[0]}' eslatmasi muvaffaqiyatli o'chirildi."

    def save_russian_vocab_word(
        ru_word: str, uz_meaning: str, example_ru: str = ""
    ) -> str:
        return add_russian_vocab(user_id, ru_word, uz_meaning, example_ru)

    def get_my_youtube_videos(section: str = "watch_later", limit: int = 10) -> str:
        try:
            feed_label, items = fetch_my_youtube_entries(section=section, limit=limit)
            if not items:
                return f"YouTube akkauntingizning '{feed_label}' bo‘limida ruxsat etilgan videolar topilmadi."

            lines = [f"YouTube akkauntingiz — {feed_label} (oxirgi {len(items)} ta):"]
            for item in items:
                channel_part = f" ({item['uploader']})" if item["uploader"] else ""
                live_tag = " [JONLI EFIR]" if item.get("is_live") else ""
                lines.append(
                    f"{item['index']}. {item['title']}{channel_part}{live_tag}\n   Havola: {item['url']}"
                )
            return "\n".join(lines)
        except Exception as e:
            return f"YouTube akkaunt ma'lumotlarini olishda xatolik: {e}"

    def download_from_my_youtube(
        section: str = "watch_later",
        index: int = 1,
        audio_only: bool = False,
    ) -> str:
        try:
            idx = max(1, int(index))
            feed_label, items = fetch_my_youtube_entries(section=section, limit=idx)
            if len(items) < idx:
                return f"Xatolik: '{feed_label}' bo‘limida {idx}-raqamli video topilmadi."

            chosen = items[idx - 1]
            if not chosen["url"]:
                return f"Xatolik: '{chosen['title']}' videosining havolasi topilmadi."

            yt_download_requests.append(
                {
                    "url": chosen["url"],
                    "title": chosen["title"],
                    "audio_only": bool(audio_only),
                }
            )
            media_type = "audio" if audio_only else "video"
            return (
                f"'{feed_label}' ro‘yxatidagi #{idx} ('{chosen['title']}') {media_type} sifatida "
                f"yuklash navbatiga qo‘shildi. Havola: {chosen['url']}"
            )
        except Exception as e:
            return f"Akkauntdan video tanlashda xatolik: {e}"

    def analyze_my_youtube_interests(limit_per_section: int = 15) -> str:
        sections_to_check = [
            ("history", "Ko'rish tarixi (History)"),
            ("liked", "Yoqtirilgan videolar (Liked)"),
            ("watch_later", "Keyinroq ko'rish (Watch Later)"),
        ]
        collected_lines = []
        total_found = 0

        for sec_key, sec_name in sections_to_check:
            try:
                _, items = fetch_my_youtube_entries(
                    section=sec_key, limit=limit_per_section
                )
                if items:
                    total_found += len(items)
                    collected_lines.append(f"\n--- {sec_name} ({len(items)} ta) ---")
                    for item in items:
                        ch = f" [{item['uploader']}]" if item.get("uploader") else ""
                        collected_lines.append(f"- {item['title']}{ch}")
            except Exception as sec_err:
                logging.warning(f"YouTube '{sec_key}' bo'limini o'qishda xato: {sec_err}")

        if total_found == 0:
            return (
                "Xatolik: YouTube akkauntingizdan (History, Liked, Watch Later) videolar olinmadi. "
                "YOUTUBE_COOKIES muddati tugamaganini tekshiring."
            )

        raw_summary = "\n".join(collected_lines)
        return (
            f"Quyida foydalanuvchining YouTube akkauntidan olingan jami {total_found} ta video ro'yxati keltirilgan.\n"
            f"Vazifa: Ushbu videolar va kanallar nomlariga qarab:\n"
            f"1) Foydalanuvchi eng ko'p qaysi 3-5 ta mavzu/sohada video va materiallar ko'rayotganini aniqlab, ulushini (%) ko'rsat;\n"
            f"2) Uning qiziqishlari va faoliyatiga mos qisqa va aniq tahliliy xulosa chiqar;\n"
            f"3) Aynan shu yo'nalishlar bo'yicha keyingi qadamda nimalarni ko'rish/o'rganish kerakligi haqida 4-5 ta amaliy tavsiya ber.\n"
            f"{raw_summary}"
        )

    def create_excel_file(filename: str, sheet_title: str, rows_json: str) -> str:
        try:
            raw_data = json.loads(rows_json)
            if isinstance(raw_data, dict):
                rows = raw_data.get("rows") or raw_data.get("data") or [raw_data]
            elif isinstance(raw_data, list):
                rows = raw_data
            else:
                rows = [[str(raw_data)]]

            wb = Workbook()
            ws = wb.active
            ws.title = (sheet_title or "Jadval")[:31]
            ws.views.sheetView[0].showGridLines = True

            normalized_rows: list[list[Any]] = []
            headers: list[str] = []

            if rows and all(isinstance(r, dict) for r in rows):
                for r in rows:
                    for k in r.keys():
                        if k not in headers:
                            headers.append(str(k))
                normalized_rows.append(headers)
                for r in rows:
                    normalized_rows.append([r.get(h, "") for h in headers])
            else:
                for r in rows:
                    if isinstance(r, list):
                        normalized_rows.append(r)
                    elif isinstance(r, dict):
                        normalized_rows.append(list(r.values()))
                    else:
                        normalized_rows.append([r])

            header_fill = PatternFill(
                start_color="1F4E78", end_color="1F4E78", fill_type="solid"
            )
            header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
            total_fill = PatternFill(
                start_color="E9EDF4", end_color="E9EDF4", fill_type="solid"
            )
            total_font = Font(name="Calibri", size=11, bold=True, color="000000")
            body_font = Font(name="Calibri", size=11, bold=False, color="111111")

            thin_side = Side(border_style="thin", color="BFBFBF")
            cell_border = Border(
                left=thin_side, right=thin_side, top=thin_side, bottom=thin_side
            )

            col_widths: dict[int, int] = {}

            for r_idx, row_vals in enumerate(normalized_rows, start=1):
                is_header = r_idx == 1 and len(normalized_rows) > 1
                first_cell_str = str(row_vals[0]).lower() if row_vals else ""
                is_total_row = r_idx > 1 and any(
                    w in first_cell_str for w in ("jami", "umumiy", "total", "итого")
                )

                for c_idx, val in enumerate(row_vals, start=1):
                    cell_val = val
                    if isinstance(val, str):
                        s_val = val.strip()
                        if s_val.startswith("="):
                            cell_val = s_val
                        else:
                            num_candidate = s_val.replace(" ", "")
                            if re.fullmatch(r"-?\d+(?:[.,]\d+)?", num_candidate):
                                try:
                                    num_f = float(num_candidate.replace(",", "."))
                                    cell_val = (
                                        int(num_f) if num_f.is_integer() else num_f
                                    )
                                except ValueError:
                                    pass

                    cell = ws.cell(row=r_idx, column=c_idx, value=cell_val)
                    cell.border = cell_border

                    if is_header:
                        cell.fill = header_fill
                        cell.font = header_font
                        cell.alignment = Alignment(
                            horizontal="center", vertical="center", wrap_text=True
                        )
                    elif is_total_row:
                        cell.fill = total_fill
                        cell.font = total_font
                        cell.alignment = Alignment(
                            horizontal="right"
                            if isinstance(cell_val, (int, float))
                            or (isinstance(cell_val, str) and cell_val.startswith("="))
                            else "left",
                            vertical="center",
                        )
                    else:
                        cell.font = body_font
                        cell.alignment = Alignment(
                            horizontal="right"
                            if isinstance(cell_val, (int, float))
                            or (isinstance(cell_val, str) and cell_val.startswith("="))
                            else "left",
                            vertical="center",
                        )

                    if isinstance(cell_val, (int, float)) or (
                        isinstance(cell_val, str) and cell_val.startswith("=")
                    ):
                        cell.number_format = "#,##0.##"

                    disp_len = len(str(cell_val)) if cell_val is not None else 0
                    col_widths[c_idx] = max(
                        col_widths.get(c_idx, 10), min(disp_len + 5, 42)
                    )

                ws.row_dimensions[r_idx].height = 24 if is_header else 20

            for c_idx, width in col_widths.items():
                col_letter = get_column_letter(c_idx)
                ws.column_dimensions[col_letter].width = width

            buf = io.BytesIO()
            wb.save(buf)
            safe_name = _safe_filename(filename, ".xlsx")
            generated_files.append((safe_name, buf.getvalue()))
            return f"Excel fayl '{safe_name}' chiroyli jadval va formulalar bilan yaratildi."
        except Exception as e:
            return f"Excel fayl yaratishda xatolik: {e}"

    def create_word_file(filename: str, title: str, content: str) -> str:
        try:
            doc = Document()
            if title:
                doc.add_heading(title, level=1)
            for line in content.split("\n"):
                if line.strip():
                    doc.add_paragraph(line.strip())

            buf = io.BytesIO()
            doc.save(buf)
            safe_name = _safe_filename(filename, ".docx")
            generated_files.append((safe_name, buf.getvalue()))
            return f"Word fayl '{safe_name}' muvaffaqiyatli yaratildi va yuborish navbatiga qo'shildi."
        except Exception as e:
            return f"Word fayl yaratishda xatolik: {e}"

    def create_pdf_file(filename: str, title: str, content: str) -> str:
        try:
            pdf_bytes = _build_pdf_bytes_from_text(title, content)
            safe_name = _safe_filename(filename, ".pdf")
            generated_files.append((safe_name, pdf_bytes))
            return f"PDF fayl '{safe_name}' muvaffaqiyatli yaratildi va yuborish navbatiga qo'shildi."
        except Exception as e:
            return f"PDF fayl yaratishda xatolik: {e}"

    def create_text_file(filename: str, content: str) -> str:
        try:
            safe_name = _safe_filename(filename, ".txt")
            generated_files.append((safe_name, content.encode("utf-8")))
            return f"TXT fayl '{safe_name}' muvaffaqiyatli yaratildi va yuborish navbatiga qo'shildi."
        except Exception as e:
            return f"TXT fayl yaratishda xatolik: {e}"

    def create_python_file(filename: str, code_content: str) -> str:
        try:
            clean_code = code_content or ""
            if clean_code.startswith("```"):
                lines = clean_code.splitlines()
                if lines and lines[0].startswith("```"):
                    lines = lines[1:]
                if lines and lines[-1].strip() == "```":
                    lines = lines[:-1]
                clean_code = "\n".join(lines)

            safe_name = _safe_filename(filename, ".py")
            generated_files.append((safe_name, clean_code.encode("utf-8")))
            return f"Python fayl '{safe_name}' muvaffaqiyatli yaratildi va yuborish navbatiga qo'shildi."
        except Exception as e:
            return f"Python fayl yaratishda xatolik: {e}"

    extra_tools = create_finance_notes_tools(DB_PATH, user_id, TIMEZONE_STR)
    return [
        set_reminder,
        update_reminder,
        list_reminders,
        delete_reminder,
        save_russian_vocab_word,
        calculate_vat_and_depreciation,
        get_my_youtube_videos,
        download_from_my_youtube,
        analyze_my_youtube_interests,
        create_excel_file,
        create_word_file,
        create_pdf_file,
        create_text_file,
        create_python_file,
        *extra_tools,
    ]


def should_enable_custom_tools(text: str) -> bool:
    lower_text = text.lower()
    if any(b in lower_text for b in BOOK_SEARCH_KEYWORDS) and not any(
        w in lower_text for w in ("yarat", "tayyorla", "eslat", "tahlil", "taxlil", "tavsiya")
    ):
        return False

    return (
        any(k in lower_text for k in REMINDER_KEYWORDS)
        or any(k in lower_text for k in FILE_GEN_KEYWORDS)
        or any(k in lower_text for k in MY_YT_KEYWORDS)
        or any(k in lower_text for k in ("qqs", "amortizatsiya", "hisobla"))
        or any(
            k in lower_text
            for k in (
                "kirim",
                "chiqim",
                "xarajat",
                "daromad",
                "byudjet",
                "moliya",
                "vazifa",
                "qayd",
                "esda tut",
                "yozib qo'y",
                "yozib qoy",
            )
        )
    )


def build_chat_config(
    user_id: int,
    custom_tools: list | None = None,
    enable_google_search: bool = True,
    user_prompt: str = "",
):
    now_str = datetime.now(LOCAL_TZ).strftime("%Y-%m-%d %H:%M:%S (%A)")
    creative_guide = build_creative_tech_guidance(user_prompt)
    dynamic_instruction = (
        f"{JARVIS_BASE_INSTRUCTION}\n"
        f"{creative_guide}\n"
        f"Hozirgi aniq mahalliy sana va vaqt ({TIMEZONE_STR}): {now_str}. "
        f"Bugungi kun va soat holatidagi savollarga shu vaqt asosida javob ber."
    )

    active_tools = (
        custom_tools
        if custom_tools
        else ([types.Tool(google_search=types.GoogleSearch())] if enable_google_search else None)
    )

    return types.GenerateContentConfig(
        system_instruction=dynamic_instruction,
        tools=active_tools,
        temperature=0.7,
    )


async def send_message_with_fallback(
    user_id: int,
    message_content: Any,
    use_custom_tools: bool = False,
    enable_google_search: bool = True,
):
    history = load_history_from_db(user_id)
    last_error = None
    quota_hit = False
    auth_hit = False
    prompt_hint = (
        message_content
        if isinstance(message_content, str)
        else " ".join(x for x in message_content if isinstance(x, str))
        if isinstance(message_content, (list, tuple))
        else ""
    )

    for api_key in API_KEYS_POOL:
        key_client = genai.Client(api_key=api_key)

        for model_id in FALLBACK_MODELS:
            search_modes = (
                [True, False]
                if (not use_custom_tools and enable_google_search)
                else [False]
            )

            for use_search in search_modes:
                generated_files: list[tuple[str, bytes]] = []
                yt_download_requests: list[dict] = []
                custom_tools = (
                    create_tools_for_user(user_id, generated_files, yt_download_requests)
                    if use_custom_tools
                    else None
                )
                config = build_chat_config(
                    user_id,
                    custom_tools=custom_tools,
                    enable_google_search=use_search,
                    user_prompt=prompt_hint,
                )

                try:
                    chat = key_client.chats.create(
                        model=model_id,
                        history=history,
                        config=config,
                    )
                    response = await asyncio.to_thread(chat.send_message, message_content)
                    return response, generated_files, yt_download_requests
                except Exception as e:
                    last_error = e
                    err_str = str(e)
                    if "429" in err_str or "RESOURCE_EXHAUSTED" in err_str:
                        quota_hit = True
                    elif "401" in err_str or "UNAUTHENTICATED" in err_str:
                        auth_hit = True
                    elif "404" in err_str or "NOT_FOUND" in err_str:
                        logging.warning(f"{model_id} topilmadi (404), keyingi variantga o'tilmoqda...")
                    logging.warning(
                        f"{model_id} (search={use_search}) javob bermadi ({e}), keyingi variantga o'tilmoqda..."
                    )
                    await asyncio.sleep(0.8)

    if quota_hit:
        raise RuntimeError(
            "Gemini API bepul kvotasi vaqtincha tugadi (429). Birozdan so‘ng qayta urinib ko‘ring "
            "yoki boshqa Google-akkaunt / yangi loyihadan API kalit ulab qo‘ying."
        )
    if auth_hit:
        raise RuntimeError(
            "Gemini API kaliti yaroqsiz (401). Render Environment sozlamasidagi GEMINI_API_KEY ni "
            "Google AI Studio’dagi haqiqiy kalitga almashtiring."
        )
    raise last_error


def format_response_with_sources(
    response,
    strict_book_sources: bool = False,
    strict_official_sources: bool = False,
) -> str:
    text = response.text or ""
    if is_prohibited_uzb_content(text):
        return (
            "Uzr so‘rayman, Janob. O‘zbekiston Respublikasi qonunchiligida taqiqlangan "
            "manbalar yoki ma’lumotlar javobdan olib tashlandi."
        )

    try:
        candidate = response.candidates[0]
        metadata = getattr(candidate, "grounding_metadata", None)
        chunks = getattr(metadata, "grounding_chunks", None) if metadata else None

        if chunks:
            sources = []
            seen_urls = set()
            for chunk in chunks:
                web = getattr(chunk, "web", None)
                uri = getattr(web, "uri", None) if web else None
                title = (getattr(web, "title", None) if web else None) or "Manba"
                if not uri or uri in seen_urls:
                    continue
                if is_prohibited_uzb_content(title, uri):
                    continue
                if strict_book_sources and not _is_trusted_book_url(uri):
                    continue
                if strict_official_sources and not any(
                    dom in uri.lower() for dom in TRUSTED_ACCOUNTING_TAX_SITES
                ):
                    continue

                seen_urls.add(uri)
                sources.append(f"• {title}: {uri}")
                if len(sources) >= 3:
                    break

            if sources:
                header_label = (
                    "Tasdiqlangan rasmiy manbalar"
                    if strict_official_sources
                    else "Isbotlangan manbalar"
                )
                text += f"\n\n{header_label}:\n" + "\n".join(sources)
            elif strict_book_sources:
                text += (
                    "\n\nEslatma: Faqat tasdiqlangan ochiq kutubxona manbalari "
                    "(ziyouz.com, kitobxon.com, mutolaa.com, library.ziyonet.uz, archive.org, gutenberg.org, lex.uz) tekshirildi."
                )
            elif strict_official_sources:
                text += (
                    "\n\nEslatma: Javob rasmiy me'yoriy-huquqiy va soliq manbalari "
                    "(lex.uz, soliq.uz, my.soliq.uz, new.soliqservis.uz, parliament.gov.uz) asosida tekshirildi."
                )
    except Exception:
        pass

    return text


# --- 7. Orqa fon Eslatma, Kundalik Brifing va YouTube Obuna/Jonli Efir Nazoratchisi ---
def _get_active_reminders_summary(user_id: int) -> str:
    with sqlite3.connect(DB_PATH) as conn:
        cursor = conn.execute(
            """
            SELECT id, remind_at, message, category, is_daily FROM reminders
            WHERE user_id = ? AND is_sent = 0
            ORDER BY category ASC, remind_at ASC
            """,
            (user_id,),
        )
        rows = cursor.fetchall()

    if not rows:
        return "Faol eslatmalar yo‘q."
    return "\n".join(
        f"- [{cat}] {r_time} — {r_msg} ({'har kuni' if daily else 'bir martalik'})"
        for _, r_time, r_msg, cat, daily in rows
    )


async def generate_daily_briefing_text(user_id: int) -> str:
    now_str = datetime.now(LOCAL_TZ).strftime("%Y-%m-%d %H:%M (%A)")
    reminders_txt = _get_active_reminders_summary(user_id)
    lesson_num, level_name, _, _ = get_next_russian_lesson_state(user_id)
    cbu_usd = ""
    try:
        cbu_usd = await fetch_cbu_currency_rates("dollar") or ""
    except Exception:
        pass

    prompt = (
        f"Bugun {now_str}. J.A.R.V.I.S. sifatida 'Janob'ga qisqa va aniq ertalabki brifing tayyorla:\n"
        f"1) Faol eslatmalar:\n{reminders_txt}\n"
        f"2) Valyuta ma'lumoti:\n{cbu_usd or 'Markaziy bank kursini keltir.'}\n"
        f"3) Rus tili o'rganish bo'yicha navbatdagi #{lesson_num}-dars ({level_name}) uchun 1 ta qisqa ruscha ibora va tarjimasini eslat;\n"
        f"4) O'zbekistondagi soliq/buxgalteriya/iqtisodiyotga oid 1 ta foydali fikr ber.\n"
        f"Matnni ovozga o'qishga qulay va qisqa yoz."
    )
    response, _, _ = await send_message_with_fallback(
        user_id, prompt, use_custom_tools=False, enable_google_search=False
    )
    return format_response_with_sources(response) or f"Xayrli tong, Janob.\n\n{reminders_txt}"


async def analyze_and_notify_yt_updates(user_id: int, scan_result: dict):
    new_videos = scan_result.get("new_videos") or []
    live_streams = scan_result.get("live_streams") or []
    if not new_videos and not live_streams:
        return

    raw_items = []
    for lv in live_streams:
        raw_items.append(
            f"[JONLI TRANSLYATSIYA] Kanal: {lv['uploader']} | Mavzu: {lv['title']} | Havola: {lv['url']}"
        )
    for nv in new_videos:
        raw_items.append(
            f"[YANGI VIDEO] Kanal: {nv['uploader']} | Mavzu: {nv['title']} | Havola: {nv['url']}"
        )

    prompt = (
        "J.A.R.V.I.S. sifatida 'Janob'ga quyidagi YouTube obunalar yangilanishlari bo'yicha "
        "avtomatik tahlil va eslatma tayyorla:\n"
        "- Har bir jonli translyatsiya uchun 'manabu kanalda jonli translyatsiya bo'lyabdi' mazmunida aniq xabar va qisqa tahlil ber;\n"
        "- Har bir yangi video uchun 'obunangizdagi kanalda yangi video qo'yildi' mazmunida aniq xabar va qisqa mavzu tahlilini ber;\n"
        "- Oxirida foydalanuvchi qiziqishlariga mos 1 qatorlik tavsiya qo'sh va havolalarni saqlab qol.\n"
        + "\n".join(raw_items)
    )

    try:
        response, _, _ = await send_message_with_fallback(
            user_id, prompt, use_custom_tools=False, enable_google_search=False
        )
        msg_text = format_response_with_sources(response) or "\n".join(raw_items)
    except Exception as ai_err:
        logging.warning(f"YouTube yangilanishini tahlil qilishda AI xatosi: {ai_err}")
        lines = ["Janob, YouTube obunalaringizda yangilanish aniqlandi:"]
        for lv in live_streams:
            lines.append(
                f"🔴 Jonli translyatsiya: {lv['uploader']} — {lv['title']}\n   🔗 {lv['url']}"
            )
        for nv in new_videos:
            lines.append(
                f"🆕 Yangi video: {nv['uploader']} — {nv['title']}\n   🔗 {nv['url']}"
            )
        msg_text = "\n".join(lines)

    voice_bytes = (
        await text_to_speech(msg_text) if is_voice_mode_enabled(user_id) else None
    )
    if voice_bytes:
        voice_file = BufferedInputFile(voice_bytes, filename="jarvis_yt_alert.mp3")
        await bot.send_voice(
            chat_id=user_id,
            voice=voice_file,
            caption=msg_text[:1000] if len(msg_text) <= 1000 else None,
            reply_markup=MAIN_MENU_KEYBOARD,
        )
        if len(msg_text) > 1000:
            await bot.send_message(
                chat_id=user_id,
                text=msg_text[:4000],
                reply_markup=MAIN_MENU_KEYBOARD,
            )
    else:
        await bot.send_message(
            chat_id=user_id,
            text=msg_text[:4000],
            reply_markup=MAIN_MENU_KEYBOARD,
        )


async def youtube_subscription_watcher():
    await asyncio.sleep(10)
    while True:
        try:
            scan_res = await asyncio.to_thread(scan_subscriptions_for_new_and_live, 12)
            await analyze_and_notify_yt_updates(ALLOWED_USER_ID, scan_res)
        except Exception as yt_err:
            logging.warning(f"YouTube obuna kuzatuvchisida xato: {yt_err}")
        await asyncio.sleep(max(120, YT_WATCH_INTERVAL_SEC))


def _reminder_action_keyboard(reminder_id: int) -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(
                    text="⏰ +15 daqiqa", callback_data=f"rem_snooze:{reminder_id}:15"
                ),
                InlineKeyboardButton(
                    text="🗑 O'chirish", callback_data=f"rem_del:{reminder_id}"
                ),
            ]
        ]
    )


async def reminder_scheduler():
    while True:
        try:
            now = datetime.now(LOCAL_TZ)
            now_str = now.strftime("%Y-%m-%d %H:%M:%S")
            today_str = now.strftime("%Y-%m-%d")

            with sqlite3.connect(DB_PATH) as conn:
                cursor = conn.execute(
                    """
                    SELECT id, user_id, remind_at, message, category, is_daily FROM reminders
                    WHERE is_sent = 0 AND remind_at <= ?
                    """,
                    (now_str,),
                )
                due_reminders = cursor.fetchall()

                for r_id, user_id, remind_at_str, msg_text, category, is_daily in due_reminders:
                    prefix = "Kunlik eslatma" if is_daily else "Rejalashtirilgan eslatma"
                    alert_text = f"Janob, [{category}] {prefix.lower()} vaqti keldi: {msg_text}"
                    kb = _reminder_action_keyboard(r_id)
                    try:
                        voice_bytes = (
                            await text_to_speech(alert_text)
                            if is_voice_mode_enabled(user_id)
                            else None
                        )
                        if voice_bytes:
                            voice_file = BufferedInputFile(
                                voice_bytes, filename="jarvis_reminder.mp3"
                            )
                            await bot.send_voice(
                                chat_id=user_id,
                                voice=voice_file,
                                caption=alert_text[:1000],
                                reply_markup=kb,
                            )
                        else:
                            await bot.send_message(
                                chat_id=user_id,
                                text=f"⏰ {alert_text}",
                                reply_markup=kb,
                            )

                        if is_daily:
                            next_dt = datetime.strptime(
                                remind_at_str, "%Y-%m-%d %H:%M:%S"
                            ).replace(tzinfo=LOCAL_TZ)
                            while next_dt <= now:
                                next_dt += timedelta(days=1)

                            conn.execute(
                                "UPDATE reminders SET remind_at = ? WHERE id = ?",
                                (next_dt.strftime("%Y-%m-%d %H:%M:%S"), r_id),
                            )
                        else:
                            conn.execute(
                                "UPDATE reminders SET is_sent = 1 WHERE id = ?", (r_id,)
                            )
                        conn.commit()
                    except Exception as send_err:
                        logging.error(f"Eslatma yuborishda xatolik (ID={r_id}): {send_err}")

            if (
                now.hour == BRIEFING_HOUR
                and now.minute >= BRIEFING_MINUTE
                and get_last_briefing_date(ALLOWED_USER_ID) != today_str
            ):
                set_last_briefing_date(ALLOWED_USER_ID, today_str)
                try:
                    briefing_text = await generate_daily_briefing_text(ALLOWED_USER_ID)
                    voice_bytes = (
                        await text_to_speech(briefing_text)
                        if is_voice_mode_enabled(ALLOWED_USER_ID)
                        else None
                    )
                    if voice_bytes:
                        voice_file = BufferedInputFile(
                            voice_bytes, filename="jarvis_briefing.mp3"
                        )
                        await bot.send_voice(
                            chat_id=ALLOWED_USER_ID,
                            voice=voice_file,
                            caption=briefing_text[:1000] if len(briefing_text) <= 1000 else None,
                            reply_markup=MAIN_MENU_KEYBOARD,
                        )
                        if len(briefing_text) > 1000:
                            await bot.send_message(
                                chat_id=ALLOWED_USER_ID,
                                text=briefing_text[:4000],
                                reply_markup=MAIN_MENU_KEYBOARD,
                            )
                    else:
                        await bot.send_message(
                            chat_id=ALLOWED_USER_ID,
                            text=briefing_text[:4000],
                            reply_markup=MAIN_MENU_KEYBOARD,
                        )
                except Exception as br_err:
                    logging.warning(f"Kundalik brifing yuborishda xato: {br_err}")

        except Exception as loop_err:
            logging.error(f"Scheduler siklida xatolik: {loop_err}")

        await asyncio.sleep(15)


# --- 8. Matn, Ovoz va Fayl Yuborish Yordamchilari ---
def extract_text_from_docx(doc_bytes: bytes) -> str:
    doc = Document(io.BytesIO(doc_bytes))
    extracted_parts = []

    for para in doc.paragraphs:
        if para.text.strip():
            extracted_parts.append(para.text.strip())

    for table_idx, table in enumerate(doc.tables, start=1):
        table_rows = []
        for row in table.rows:
            cells = [cell.text.strip().replace("\n", " ") for cell in row.cells]
            table_rows.append(" | ".join(cells))
        if table_rows:
            extracted_parts.append(f"\n[Jadval #{table_idx}]\n" + "\n".join(table_rows))

    return "\n".join(extracted_parts)


def clean_text_for_tts(text: str) -> str:
    text = (
        text.split("\n\nTasdiqlangan rasmiy manbalar:\n")[0]
        .split("\n\nIsbotlangan manbalar:\n")[0]
        .split("\n\nIshonchli manbalar:\n")[0]
        .split("\n\nManbalar:\n")[0]
        .split("\nRasmiy manba:")[0]
    )
    text = re.sub(r"[*_`#>-]", "", text)
    return text.strip()


async def text_to_speech(
    text: str, voice: str = TTS_VOICE, rate: str | None = "+5%"
) -> bytes | None:
    clean_text = clean_text_for_tts(text)
    if not clean_text:
        return None

    attempts = [
        {"rate": rate},
        {"rate": "+0%"},
        {},
    ]

    for opt in attempts:
        try:
            communicate = (
                edge_tts.Communicate(clean_text, voice, rate=opt["rate"])
                if "rate" in opt
                else edge_tts.Communicate(clean_text, voice)
            )
            audio_buffer = io.BytesIO()
            async for chunk in communicate.stream():
                if chunk["type"] == "audio":
                    audio_buffer.write(chunk["data"])
            audio_bytes = audio_buffer.getvalue()
            if audio_bytes:
                return audio_bytes
        except Exception as e:
            logging.warning(f"edge-tts xatosi ({voice}, {opt}): {e}")
            await asyncio.sleep(0.5)

    return None


async def speak_russian_slow_and_normal(message: Message, ru_text: str):
    clean = (ru_text or "").strip()
    if not clean:
        return

    slow_voice = await text_to_speech(clean, voice=RU_TTS_VOICE, rate="-20%")
    if slow_voice:
        await message.answer_voice(
            voice=BufferedInputFile(slow_voice, filename="rus_sekin.mp3"),
            caption=f"🐢 Sekin talaffuz (-20%): {clean}",
            reply_markup=MAIN_MENU_KEYBOARD,
        )

    normal_voice = await text_to_speech(clean, voice=RU_TTS_VOICE, rate="+0%")
    if normal_voice:
        await message.answer_voice(
            voice=BufferedInputFile(normal_voice, filename="rus_normal.mp3"),
            caption=f"🗣️ Odatiy talaffuz: {clean}",
            reply_markup=MAIN_MENU_KEYBOARD,
        )


async def send_long_message(message: Message, text: str):
    if len(text) > 4000:
        for i in range(0, len(text), 4000):
            await message.answer(text[i : i + 4000], reply_markup=MAIN_MENU_KEYBOARD)
    else:
        await message.answer(text, reply_markup=MAIN_MENU_KEYBOARD)


async def send_generated_files(message: Message, generated_files: list[tuple[str, bytes]]):
    for file_name, file_bytes in generated_files:
        doc_file = BufferedInputFile(file_bytes, filename=file_name)
        await message.answer_document(document=doc_file, reply_markup=MAIN_MENU_KEYBOARD)


def _format_variants_text(variants: list[dict]) -> str:
    if not variants:
        return ""
    lines = ["\n\nTopilgan varyantlar:"]
    for idx, item in enumerate(variants[:5], start=1):
        ch_part = f" — {item['channel']}" if item.get("channel") else ""
        url_part = f"\n   🔗 {item['url']}" if item.get("url") else ""
        lines.append(f"{idx}. {item['title']}{ch_part}{url_part}")
    return "\n".join(lines)


async def process_yt_download_and_send(
    message: Message, yt_target: str, audio_only: bool, link_only: bool = False
) -> str:
    status_msg = await message.answer(
        f"Janob, '{yt_target}' bo‘yicha YouTube variantlari qidirilmoqda..."
        if link_only
        else (
            f"Janob, '{yt_target}' bo‘yicha audio va variantlar tayyorlanmoqda, biroz kuting..."
            if audio_only
            else f"Janob, '{yt_target}' bo‘yicha video va variantlar tayyorlanmoqda, biroz kuting..."
        )
    )
    await bot.send_chat_action(
        chat_id=message.chat.id,
        action="typing" if link_only else ("upload_voice" if audio_only else "upload_video"),
    )

    try:
        with tempfile.TemporaryDirectory() as tmp_dir:
            file_path, title, video_url, variants = await asyncio.to_thread(
                download_youtube_media, yt_target, audio_only, tmp_dir, link_only
            )
            variants_text = _format_variants_text(variants)

            if link_only or not file_path:
                main_link = f"\n🔗 Havola: {video_url}" if video_url else ""
                await status_msg.edit_text(f"🎬 {title}{main_link}{variants_text}")
                return f"YouTube’dan '{title}' bo‘yicha variantlar yuborildi: {video_url}"

            file_size_mb = os.path.getsize(file_path) / (1024 * 1024)
            url_part = f"\n🔗 Havola: {video_url}" if video_url else ""

            if file_size_mb > 49.5:
                await status_msg.edit_text(
                    f"Janob, '{title}' fayli hajmi ({file_size_mb:.1f} MB) Telegram botining 50 MB cheklovidan katta, "
                    f"shuning uchun faylni jo‘nata olmadim. Quyidagi havola va varyantlardan foydalanishingiz mumkin:{url_part}{variants_text}"
                )
                return f"YouTube’dan '{title}' havolasi va variantlari berildi: {video_url}"

            media_file = FSInputFile(file_path)
            if audio_only:
                await message.answer_audio(
                    audio=media_file,
                    title=title,
                    caption=f"🎵 {title}{url_part}",
                )
            else:
                await message.answer_video(
                    video=media_file,
                    caption=f"🎬 {title}{url_part}",
                )

            if len(variants) > 1:
                await status_msg.edit_text(f"Boshqa varyantlar:{variants_text}")
            else:
                await status_msg.delete()

            return f"YouTube’dan '{title}' ({'audio' if audio_only else 'video'}) va variantlari yuborildi: {video_url}"
    except Exception as e:
        await status_msg.edit_text(f"Uzr so‘rayman, Janob. {e}")
        raise


async def send_jarvis_reply(message: Message, reply_text: str, force_voice: bool = False):
    user_id = message.from_user.id
    use_voice = force_voice or is_voice_mode_enabled(user_id)

    if use_voice:
        await bot.send_chat_action(chat_id=message.chat.id, action="record_voice")
        voice_bytes = await text_to_speech(reply_text)
        if voice_bytes:
            voice_file = BufferedInputFile(voice_bytes, filename="jarvis_reply.mp3")
            if len(reply_text) <= 1000:
                await message.answer_voice(
                    voice=voice_file, caption=reply_text, reply_markup=MAIN_MENU_KEYBOARD
                )
            else:
                await message.answer_voice(
                    voice=voice_file, reply_markup=MAIN_MENU_KEYBOARD
                )
                await send_long_message(message, reply_text)
            return

    await send_long_message(message, reply_text)


# --- 9. Telegram Handlerlar ---
@dp.callback_query(F.data.startswith("rem_snooze:"))
async def cb_reminder_snooze(callback: CallbackQuery):
    parts = (callback.data or "").split(":")
    if len(parts) != 3:
        await callback.answer("Noto'g'ri buyruq.", show_alert=True)
        return
    rem_id = int(parts[1])
    mins = int(parts[2])
    new_dt = (datetime.now(LOCAL_TZ) + timedelta(minutes=mins)).strftime(
        "%Y-%m-%d %H:%M:%S"
    )
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute(
            "UPDATE reminders SET remind_at = ?, is_sent = 0 WHERE id = ? AND user_id = ?",
            (new_dt, rem_id, callback.from_user.id),
        )
        conn.commit()
    await callback.answer(f"+{mins} daqiqaga ko'chirildi", show_alert=False)
    if callback.message:
        await callback.message.answer(
            f"⏰ Eslatma [ID: {rem_id}] {mins} daqiqaga ({new_dt}) ko'chirildi, Janob.",
            reply_markup=MAIN_MENU_KEYBOARD,
        )


@dp.callback_query(F.data.startswith("rem_del:"))
async def cb_reminder_delete(callback: CallbackQuery):
    parts = (callback.data or "").split(":")
    if len(parts) != 2:
        await callback.answer("Noto'g'ri buyruq.", show_alert=True)
        return
    rem_id = int(parts[1])
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute(
            "DELETE FROM reminders WHERE id = ? AND user_id = ?",
            (rem_id, callback.from_user.id),
        )
        conn.commit()
    await callback.answer("O'chirildi", show_alert=False)
    if callback.message:
        await callback.message.answer(
            f"🗑 Eslatma [ID: {rem_id}] o'chirildi, Janob.",
            reply_markup=MAIN_MENU_KEYBOARD,
        )


@dp.message(CommandStart())
async def cmd_start(message: Message):
    user_id = message.from_user.id
    clear_history_in_db(user_id)
    set_voice_mode(user_id, True)
    set_pending_tax_calc(user_id, False)

    welcome_text = (
        "Xush kelibsiz, Janob. J.A.R.V.I.S. tizimi barcha kengaytirilgan modullar bilan ishga tushirildi: "
        "lex.uz asosidagi soliq kalkulyatori, formatlangan va formulali Excel (.xlsx) generatori hamda .xlsx fayl tekshiruvchi/tuzatuvchi, "
        "Unicode (.ttf) PDF va .py kod generatori, AI .mp4 video generatori, rus tili darslari (/rus, /rus_lugat, /rus_test) hamda ovozli talaffuz tahlili, "
        "moliya/vazifa/qaydlar, dasturlash/AI/marketing yordamchisi, eslatmalar, YouTube obuna/jonli efir nazorati, "
        "kundalik brifing va /backup zaxirasi tayyor."
    )
    save_message_to_db(user_id, "model", welcome_text)
    await send_jarvis_reply(message, welcome_text, force_voice=True)


@dp.message(Command("clear"))
async def cmd_clear(message: Message):
    clear_history_in_db(message.from_user.id)
    await message.answer(
        "Suhbat xotirasi tozalandi, Janob.", reply_markup=MAIN_MENU_KEYBOARD
    )


@dp.message(Command("backup"))
async def cmd_backup(message: Message):
    if not os.path.exists(DB_PATH):
        await message.answer(
            "Baza fayli topilmadi, Janob.", reply_markup=MAIN_MENU_KEYBOARD
        )
        return
    with open(DB_PATH, "rb") as f:
        db_bytes = f.read()
    stamp = datetime.now(LOCAL_TZ).strftime("%Y%m%d_%H%M")
    await message.answer_document(
        document=BufferedInputFile(db_bytes, filename=f"jarvis_backup_{stamp}.db"),
        caption="🗄 J.A.R.V.I.S. SQLite baza zaxirasi tayyor, Janob.",
        reply_markup=MAIN_MENU_KEYBOARD,
    )


@dp.message(Command("voice"))
async def cmd_voice_toggle(message: Message):
    user_id = message.from_user.id
    new_state = toggle_voice_mode(user_id)

    if new_state:
        status_text = (
            "Ovozli javob rejimi yoqildi, Janob. Endi barcha javoblar va eslatmalar "
            "ham ovozli ko‘rinishda yuboriladi."
        )
        await send_jarvis_reply(message, status_text, force_voice=True)
    else:
        status_text = (
            "Ovozli javob rejimi o‘chirildi, Janob. Endi matnli javoblar rejimiga o‘tdik."
        )
        await message.answer(status_text, reply_markup=MAIN_MENU_KEYBOARD)


@dp.message(Command("briefing"))
async def cmd_briefing(message: Message):
    user_id = message.from_user.id
    await bot.send_chat_action(chat_id=message.chat.id, action="typing")
    try:
        briefing_text = await generate_daily_briefing_text(user_id)
        await send_jarvis_reply(message, briefing_text)
    except Exception as e:
        await message.answer(f"Uzr so‘rayman, Janob. {e}", reply_markup=MAIN_MENU_KEYBOARD)


@dp.message(Command("rus"))
async def cmd_russian_lesson(message: Message):
    user_id = message.from_user.id
    await bot.send_chat_action(chat_id=message.chat.id, action="typing")
    lesson_num, level_name, stage_goal, prev_phrases = get_next_russian_lesson_state(
        user_id
    )
    avoid_block = (
        f"Avval o'tilgan so'z/iboralar (bularni takrorlama): {', '.join(prev_phrases[:15])}.\n"
        if prev_phrases
        else ""
    )

    prompt = (
        f"Rus tilini noldan boshlab o'rganayotgan 'Janob' uchun #{lesson_num}-darsni tayyorla.\n"
        f"Joriy bosqich: {level_name}.\n"
        f"Bosqich talabi (oldingi darsdan bir pog'ona murakkabroq bo'lsin): {stage_goal}\n"
        f"{avoid_block}"
        f"Javob tuzilmasi:\n"
        f"1) Dars #{lesson_num} ({level_name});\n"
        f"2) Yangi ruscha so'z/ibora, o'zbekcha talaffuzi va tarjimasi;\n"
        f"3) Shu bosqichga mos jonli misol gap/dialog;\n"
        f"4) Amaliy mashq(lar) (javobini keyingi xabarda tekshirib berishingni ayt);\n"
        f"5) Oxirgi qatorda FAQAT talaffuz qilinadigan ruscha asosiy iborani 'RUS_AUDIO:' belgisidan keyin alohida yoz."
    )
    try:
        response, generated_files, _ = await send_message_with_fallback(
            user_id, prompt, use_custom_tools=True, enable_google_search=False
        )
        raw = response.text or ""
        ru_phrase = ""
        if "RUS_AUDIO:" in raw:
            main_part, ru_part = raw.split("RUS_AUDIO:", 1)
            reply_text = main_part.strip()
            ru_phrase = ru_part.strip().splitlines()[0].strip() if ru_part.strip() else ""
        else:
            reply_text = raw.strip()

        save_russian_progress(
            user_id, lesson_num, level_name, ru_phrase or f"Dars #{lesson_num}"
        )
        save_message_to_db(user_id, "user", f"/rus (Dars #{lesson_num})")
        save_message_to_db(user_id, "model", reply_text)

        await send_jarvis_reply(message, reply_text)
        if generated_files:
            await send_generated_files(message, generated_files)
        if ru_phrase:
            await speak_russian_slow_and_normal(message, ru_phrase)
    except Exception as e:
        await message.answer(f"Uzr so‘rayman, Janob. {e}", reply_markup=MAIN_MENU_KEYBOARD)


@dp.message(Command("rus_lugat"))
async def cmd_russian_vocab(message: Message):
    items = get_russian_vocab_list(message.from_user.id, limit=25)
    if not items:
        await message.answer(
            "Ruscha lug'at daftaringizda hali so'zlar yo'q, Janob. /rus buyrug'i bilan dars boshlang.",
            reply_markup=MAIN_MENU_KEYBOARD,
        )
        return
    lines = ["📖 Sizning ruscha lug'at daftaringiz (oxirgi 25 ta):"]
    for idx, (_, ru_w, uz_m, ex_ru) in enumerate(items, start=1):
        ex_part = f"\n   Misol: {ex_ru}" if ex_ru else ""
        lines.append(f"{idx}. <b>{html.escape(ru_w)}</b> — {html.escape(uz_m)}{html.escape(ex_part)}")
    await message.answer("\n".join(lines), parse_mode="HTML", reply_markup=MAIN_MENU_KEYBOARD)


@dp.message(Command("rus_test"))
async def cmd_russian_test(message: Message):
    user_id = message.from_user.id
    await bot.send_chat_action(chat_id=message.chat.id, action="typing")
    vocab_rows = get_russian_vocab_list(user_id, limit=12)
    vocab_ctx = (
        "O'rganilgan so'zlar: "
        + ", ".join(f"{r[1]} ({r[2]})" for r in vocab_rows)
        if vocab_rows
        else "Boshlang'ich kundalik ruscha so'zlar va iboralar."
    )
    prompt = (
        f"Janob uchun tezkor 3 savoldan iborat rus tili mini-test tuz.\n"
        f"{vocab_ctx}\n"
        f"Savollar tarjima, to'g'ri shaklni tanlash va qisqa gap tuzish ko'rinishida bo'lsin. "
        f"Javoblarni keyingi xabarda yozib yuborishni ayt."
    )
    try:
        response, _, _ = await send_message_with_fallback(
            user_id, prompt, use_custom_tools=False, enable_google_search=False
        )
        await send_jarvis_reply(message, response.text or "Test tayyorlanmadi.")
    except Exception as e:
        await message.answer(f"Uzr so‘rayman, Janob. {e}", reply_markup=MAIN_MENU_KEYBOARD)


@dp.message(Command("buxgalteriya"))
async def cmd_accounting_drill(message: Message):
    user_id = message.from_user.id
    await bot.send_chat_action(chat_id=message.chat.id, action="typing")
    prompt = (
        "O'zbekiston buxgalteriya hisobi (BHMS) va Soliq kodeksi rasmiy manbalari "
        "(site:lex.uz OR site:soliq.uz) asosida 'Janob' uchun 1 ta aniq amaliy mashq ber: "
        "1) 1 ta buxgalteriya operatsiyasi va uning buxgalteriya provodkasi (Debit/Kredit); "
        "2) Soliq/QQS/BHMS jihatidan aniq modda/qoida va manba havolasi; "
        "3) Oxirida javobni tekshirish uchun 1 ta amaliy savol."
    )
    try:
        response, _, _ = await send_message_with_fallback(
            user_id, prompt, use_custom_tools=False, enable_google_search=True
        )
        reply_text = format_response_with_sources(response, strict_official_sources=True)
        await send_jarvis_reply(message, reply_text)
    except Exception as e:
        await message.answer(f"Uzr so‘rayman, Janob. {e}", reply_markup=MAIN_MENU_KEYBOARD)


@dp.message(F.document)
async def handle_document(message: Message):
    user_id = message.from_user.id
    doc = message.document
    file_name = doc.file_name or "nomsiz_fayl"
    ext = os.path.splitext(file_name)[1].lower()
    mime_type = doc.mime_type or ""

    is_docx = ext == ".docx" or mime_type == DOCX_MIME
    is_xlsx = ext == ".xlsx" or mime_type == XLSX_MIME
    gemini_mime = SUPPORTED_DOC_MIMES.get(mime_type) or SUPPORTED_EXTENSIONS.get(ext)

    if not is_docx and not is_xlsx and not gemini_mime:
        await message.answer(
            f"Uzr so‘rayman, Janob. '{file_name}' fayl formati qo‘llab-quvvatlanmaydi. "
            "Excel (.xlsx), PDF, Word (.docx), TXT, CSV, MD, JSON yoki kod fayllarini (.py, .js, .html) yuborishingiz mumkin.",
            reply_markup=MAIN_MENU_KEYBOARD,
        )
        return

    if doc.file_size and doc.file_size > 20 * 1024 * 1024:
        await message.answer(
            "Janob, fayl hajmi 20 MB dan katta. Telegram cheklovi sababli uni yuklab ololmayman.",
            reply_markup=MAIN_MENU_KEYBOARD,
        )
        return

    await bot.send_chat_action(chat_id=message.chat.id, action="typing")

    try:
        buffer = io.BytesIO()
        await bot.download(doc, destination=buffer)
        doc_bytes = buffer.getvalue()

        prompt_text = (
            message.caption
            if message.caption
            else f"'{file_name}' faylini tekshir, formulalar yoki ma'lumotlardagi xatolarni aniqla va kerak bo'lsa tuzatilgan fayl yarat."
        )

        if is_xlsx:
            extracted_xlsx = await asyncio.to_thread(
                extract_text_and_formulas_from_xlsx, doc_bytes
            )
            if not extracted_xlsx.strip():
                await message.answer(
                    f"Janob, '{file_name}' Excel jadvali bo‘sh ko‘rinadi.",
                    reply_markup=MAIN_MENU_KEYBOARD,
                )
                return
            full_prompt = (
                f"Excel fayl nomi: {file_name}\n"
                f"Foydalanuvchi buyrug'i: {prompt_text}\n\n"
                f"--- EXCEL KATALARI VA FORMULALARI ---\n{extracted_xlsx}\n\n"
                f"Vazifa: Jadvaldagi formulalar, hisob-kitoblar va xatolarni tekshir; "
                f"xato yoki yaxshilash imkoni bo'lsa create_excel_file orqali tuzatilgan yangi .xlsx fayl tayyorla."
            )
            response, generated_files, _ = await send_message_with_fallback(
                user_id, full_prompt, use_custom_tools=True, enable_google_search=False
            )
        elif is_docx:
            extracted_text = await asyncio.to_thread(extract_text_from_docx, doc_bytes)
            if not extracted_text.strip():
                await message.answer(
                    f"Janob, '{file_name}' hujjati bo‘sh ko‘rinadi yoki undan matn ajratib bo‘lmadi.",
                    reply_markup=MAIN_MENU_KEYBOARD,
                )
                return

            full_prompt = (
                f"Hujjat nomi: {file_name}\n"
                f"Foydalanuvchi buyrug'i: {prompt_text}\n\n"
                f"--- HUJJAT MATNI ---\n{extracted_text}"
            )
            response, generated_files, _ = await send_message_with_fallback(
                user_id, full_prompt, use_custom_tools=True, enable_google_search=False
            )
        else:
            doc_part = types.Part.from_bytes(
                data=doc_bytes,
                mime_type=gemini_mime,
            )
            response, generated_files, _ = await send_message_with_fallback(
                user_id, [doc_part, prompt_text], use_custom_tools=True, enable_google_search=False
            )

        reply_text = (
            format_response_with_sources(response)
            or "Janob, hujjatni tahlil qilishda natija olinmadi."
        )

        save_message_to_db(user_id, "user", f"[Hujjat yuborildi: {file_name}] {prompt_text}")
        save_message_to_db(user_id, "model", reply_text)

        await send_jarvis_reply(message, reply_text)
        if generated_files:
            await send_generated_files(message, generated_files)

    except Exception as e:
        logging.exception("Hujjat tahlilida xatolik:")
        await message.answer(
            f"Uzr so‘rayman, Janob. Hujjatni qayta ishlash modulida nosozlik yuz berdi: {e}",
            reply_markup=MAIN_MENU_KEYBOARD,
        )


@dp.message(F.voice)
async def handle_voice(message: Message):
    user_id = message.from_user.id
    set_voice_mode(user_id, True)
    await bot.send_chat_action(chat_id=message.chat.id, action="record_voice")

    try:
        buffer = io.BytesIO()
        await bot.download(message.voice, destination=buffer)
        audio_bytes = buffer.getvalue()

        audio_part = types.Part.from_bytes(
            data=audio_bytes,
            mime_type="audio/ogg",
        )

        response, generated_files, yt_requests = await send_message_with_fallback(
            user_id,
            [
                audio_part,
                "Foydalanuvchining ovozli xabarini tingla va unga J.A.R.V.I.S. sifatida qisqa, tabiiy va aniq javob ber. "
                "Agar foydalanuvchi ruscha gapirgan yoki rus tili mashqi yuborgan bo'lsa, talaffuz va grammatikani muloyim tahlil qilib, to'g'ri ruscha variantni ko'rsat. "
                "Ovozli o'qishga qulay bo'lishi uchun ortiqcha belgilarsiz gapir. "
                "Agar eslatma qo'yish/o'zgartirish, moliya/vazifa/qayd yozish, fayl yaratish yoki YouTube akkauntdan video olish/tahlil qilish so'ralgan bo'lsa, tegishli funksiyadan foydalan.",
            ],
            use_custom_tools=True,
            enable_google_search=False,
        )

        reply_text = (
            format_response_with_sources(response)
            or "Kechirasiz, Janob, ovozli xabarni tushunishda muammo yuz berdi."
        )

        save_message_to_db(user_id, "user", "[Foydalanuvchi ovozli xabar yubordi]")
        save_message_to_db(user_id, "model", reply_text)

        await send_jarvis_reply(message, reply_text, force_voice=True)
        if generated_files:
            await send_generated_files(message, generated_files)
        for req in yt_requests:
            await process_yt_download_and_send(
                message, req["url"], req["audio_only"], link_only=False
            )

    except Exception as e:
        logging.exception("Ovozli xabarni qayta ishlashda xatolik:")
        await message.answer(
            f"Uzr so‘rayman, Janob. Audio modulida nosozlik yuz berdi: {e}",
            reply_markup=MAIN_MENU_KEYBOARD,
        )


@dp.message(F.video)
async def handle_video(message: Message):
    user_id = message.from_user.id
    vid = message.video

    if vid.file_size and vid.file_size > 20 * 1024 * 1024:
        await message.answer(
            "Janob, video hajmi 20 MB dan katta. Telegram botining yuklab olish cheklovi sababli videoni tahlil qila olmadim.",
            reply_markup=MAIN_MENU_KEYBOARD,
        )
        return

    await bot.send_chat_action(chat_id=message.chat.id, action="typing")

    try:
        buffer = io.BytesIO()
        await bot.download(vid, destination=buffer)
        video_bytes = buffer.getvalue()
        mime_type = vid.mime_type or "video/mp4"

        caption_txt = (message.caption or "").strip()
        prompt_text = (
            f"Foydalanuvchi izohi: {caption_txt}\n"
            "Ushbu videoni diqqat bilan ko'rib chiq (sohasidan qat'i nazar: buxgalteriya, dasturlash/kod, "
            "texnik nosozlik, hujjat, o'quv topshirig'i yoki kundalik muammo):\n"
            "1) Videodagi holat, matn, raqamlar yoki xato xabarini aniq tahlil qil;\n"
            "2) Muammoning asl sababini va to'g'ri yechimini (kod, provodka, formula yoki javobni) ko'rsat;\n"
            "3) Muammoni bosqichma-bosqich to'g'irlash yo'lini aniq va tushunarli ayt."
            if caption_txt
            else (
                "Ushbu videoni diqqat bilan ko'rib chiq (sohasidan qat'i nazar: buxgalteriya, dasturlash/kod, "
                "texnik nosozlik, hujjat, o'quv topshirig'i yoki kundalik muammo):\n"
                "1) Videodagi holat, raqamlar yoki xatoni tahlil qil;\n"
                "2) Muammoning asl sababini va to'g'ri yechimini ko'rsat;\n"
                "3) To'g'irlash yo'lini bosqichma-bosqich ayt."
            )
        )

        video_part = types.Part.from_bytes(
            data=video_bytes,
            mime_type=mime_type,
        )

        response, generated_files, _ = await send_message_with_fallback(
            user_id,
            [video_part, prompt_text],
            use_custom_tools=True,
            enable_google_search=False,
        )

        reply_text = (
            format_response_with_sources(response)
            or "Janob, videoni tahlil qilishda natija olinmadi."
        )

        save_message_to_db(user_id, "user", f"[Video yuborildi] {prompt_text}")
        save_message_to_db(user_id, "model", reply_text)

        await send_jarvis_reply(message, reply_text)
        if generated_files:
            await send_generated_files(message, generated_files)

    except Exception as e:
        logging.exception("Video tahlilida xatolik:")
        await message.answer(
            f"Uzr so‘rayman, Janob. Video tahlil modulida nosozlik yuz berdi: {e}",
            reply_markup=MAIN_MENU_KEYBOARD,
        )


@dp.message(F.photo)
async def handle_photo(message: Message):
    user_id = message.from_user.id
    await bot.send_chat_action(chat_id=message.chat.id, action="typing")

    try:
        photo = message.photo[-1]
        buffer = io.BytesIO()
        await bot.download(photo, destination=buffer)
        image_bytes = buffer.getvalue()

        caption_txt = (message.caption or "").strip()
        prompt_text = (
            f"Foydalanuvchi izohi: {caption_txt}\n"
            "Ushbu tasvirni diqqat bilan tahlil qil (sohasidan qat'i nazar: buxgalteriya, dasturlash/kod, "
            "texnik xato, hujjat, o'quv topshirig'i yoki kundalik muammo):\n"
            "1) Rasmdagi matn, raqamlar, xato xabari yoki holatni aniq tahlil qil;\n"
            "2) Muammoning asl sababini va to'g'ri yechimini (kod, provodka, formula yoki javobni) yoz;\n"
            "3) Muammoni bosqichma-bosqich to'g'irlash yo'lini aniq ko'rsat."
            if caption_txt
            else (
                "Ushbu tasvirni diqqat bilan tahlil qil (sohasidan qat'i nazar: buxgalteriya, dasturlash/kod, "
                "texnik xato, hujjat, o'quv topshirig'i yoki kundalik muammo):\n"
                "1) Rasmdagi holat, raqamlar yoki xatoni tahlil qil;\n"
                "2) Muammoning asl sababini va to'g'ri yechimini ber;\n"
                "3) To'g'irlash yo'lini bosqichma-bosqich ayt."
            )
        )

        image_part = types.Part.from_bytes(
            data=image_bytes,
            mime_type="image/jpeg",
        )

        response, generated_files, _ = await send_message_with_fallback(
            user_id, [image_part, prompt_text], use_custom_tools=True, enable_google_search=False
        )

        reply_text = (
            format_response_with_sources(response)
            or "Janob, tasvirni tahlil qilishda ma'lumot olinmadi."
        )

        save_message_to_db(user_id, "user", f"[Rasm yuborildi] {prompt_text}")
        save_message_to_db(user_id, "model", reply_text)

        await send_jarvis_reply(message, reply_text)
        if generated_files:
            await send_generated_files(message, generated_files)

    except Exception as e:
        logging.exception("Rasm tahlilida xatolik:")
        await message.answer(
            f"Uzr so‘rayman, Janob. Vizual tahlil modulida nosozlik yuz berdi: {e}",
            reply_markup=MAIN_MENU_KEYBOARD,
        )


@dp.message(F.text)
async def handle_text(message: Message):
    user_id = message.from_user.id
    text_body = (message.text or "").strip()
    lower_text = text_body.lower()

    if text_body == "📋 Eslatmalar":
        set_pending_tax_calc(user_id, False)
        text_body = "Barcha faol eslatmalarimni ko'rsat"
        lower_text = text_body.lower()
    elif text_body == "🔊 Ovoz rejimi":
        set_pending_tax_calc(user_id, False)
        await cmd_voice_toggle(message)
        return
    elif text_body == "📊 YouTube tahlil":
        set_pending_tax_calc(user_id, False)
        text_body = "YouTube akkauntimni tahlil qilib, qaysi mavzuda ko'p video ko'rayotganimga qarab tavsiyalar ber"
        lower_text = text_body.lower()
    elif text_body == "🌅 Brifing":
        set_pending_tax_calc(user_id, False)
        await cmd_briefing(message)
        return
    elif text_body == "🇷🇺 Rus tili":
        set_pending_tax_calc(user_id, False)
        await cmd_russian_lesson(message)
        return
    elif text_body == "📒 Buxgalteriya":
        set_pending_tax_calc(user_id, False)
        await cmd_accounting_drill(message)
        return
    elif text_body == "💰 Moliya":
        set_pending_tax_calc(user_id, False)
        text_body = "Oxirgi 30 kunlik kirim-chiqim moliya hisobotimni ko'rsat"
        lower_text = text_body.lower()
    elif text_body == "✅ Vazifalar":
        set_pending_tax_calc(user_id, False)
        text_body = "Barcha faol vazifalarim ro'yxatini ko'rsat"
        lower_text = text_body.lower()
    elif text_body == "📝 Qaydlar":
        set_pending_tax_calc(user_id, False)
        text_body = "Oxirgi saqlangan tezkor qaydlarimni ko'rsat"
        lower_text = text_body.lower()
    elif text_body == "💻 IT / AI / Marketing":
        set_pending_tax_calc(user_id, False)
        await message.answer(
            "IT, AI va Marketing yordamchisi faol, Janob. Istalgan so‘rov yozing:\n"
            "• Dasturlash: 'Python skript yozib ber' yoki 'koddagi xatoni top'\n"
            "• AI / Prompt: 'Telegram bot uchun tizimli prompt tuz'\n"
            "• Marketing: 'Instagram/Telegram uchun 7 kunlik kontent-reja va reklama matni tuz'",
            reply_markup=MAIN_MENU_KEYBOARD,
        )
        return
    elif text_body == "🧮 Soliq kalkulyatori":
        set_pending_tax_calc(user_id, True)
        await message.answer(
            "Soliq kalkulyatori faol, Janob. Soliq turi va summani yozing — stavkani lex.uz dan olib, modda mazmuni bilan hisoblab beraman "
            "(masalan: 'daromad solig'i 1360000', 'foyda solig'i 50000000', 'aylanma soliq 80000000', 'qqs 112000000' yoki '120000000 5 yil amortizatsiya'). "
            "Chiqish uchun 'bekor' deb yozing.",
            reply_markup=MAIN_MENU_KEYBOARD,
        )
        return
    elif text_body == "📚 Kitob (PDF)":
        set_pending_tax_calc(user_id, False)
        await message.answer(
            "Qaysi kitob yoki hujjatning PDF nusxasi kerak, Janob? "
            "(Masalan: 'O‘tkan kunlar kitobini pdf yuklab ber' yoki 'Soliq kodeksi pdf')",
            reply_markup=MAIN_MENU_KEYBOARD,
        )
        return
    elif text_body == "🧹 Xotirani tozalash":
        set_pending_tax_calc(user_id, False)
        await cmd_clear(message)
        return

    if is_pending_tax_calc(user_id):
        if lower_text in ("bekor", "chiqish", "stop", "cancel"):
            set_pending_tax_calc(user_id, False)
            await message.answer(
                "Soliq kalkulyatori rejimi yopildi, Janob.",
                reply_markup=MAIN_MENU_KEYBOARD,
            )
            return

        set_pending_tax_calc(user_id, False)
        await bot.send_chat_action(chat_id=message.chat.id, action="typing")
        rate_m = re.search(r"(\d+(?:[.,]\d+)?)\s*%", lower_text)
        text_without_pct = (
            lower_text[: rate_m.start()] + " " + lower_text[rate_m.end() :]
            if rate_m
            else lower_text
        )
        num_match = re.search(r"(\d[\d\s.,]*)", text_without_pct) or re.search(
            r"(\d[\d\s.,]*)", text_body
        )

        if num_match:
            raw_num = num_match.group(1).replace(" ", "").replace(",", ".")
            try:
                val = float(raw_num)
                if any(k in lower_text for k in ("amort", "os", "yil", "eski")):
                    years_m = re.search(r"(\d+(?:\.\d+)?)\s*yil", lower_text)
                    years = float(years_m.group(1)) if years_m else 5.0
                    _, lex_note, lex_url = await fetch_lex_uz_tax_rate(
                        user_id, "amortizatsiya xarajatlari", "306-modda", 0.0
                    )
                    calc_res = calculate_vat_and_depreciation(
                        amount=val,
                        mode="depreciation",
                        useful_life_years=years,
                        lex_excerpt=lex_note,
                        lex_url=lex_url,
                    )
                elif any(k in lower_text for k in ("daromad", "jshds", "ish haqi", "oylik")):
                    if rate_m:
                        tax_rate = float(rate_m.group(1).replace(",", "."))
                        lex_note, lex_url = "", "[https://lex.uz/docs/-4674902](https://lex.uz/docs/-4674902)"
                    else:
                        tax_rate, lex_note, lex_url = await fetch_lex_uz_tax_rate(
                            user_id,
                            "jismoniy shaxslar daromad solig'i stavkasi",
                            "381-modda",
                            12.0,
                        )
                    calc_res = calculate_vat_and_depreciation(
                        amount=val,
                        vat_rate=tax_rate,
                        mode="income_tax",
                        tax_label="Daromad solig'i (JShDS)",
                        lex_excerpt=lex_note,
                        lex_url=lex_url,
                    )
                elif "qqs" in lower_text or "nds" in lower_text:
                    if rate_m:
                        vat_r = float(rate_m.group(1).replace(",", "."))
                        lex_note, lex_url = "", "[https://lex.uz/docs/-4674902](https://lex.uz/docs/-4674902)"
                    else:
                        vat_r, lex_note, lex_url = await fetch_lex_uz_tax_rate(
                            user_id,
                            "qo'shilgan qiymat solig'i QQS stavkasi",
                            "258-modda",
                            12.0,
                        )
                    calc_mode = (
                        "add_vat"
                        if any(k in lower_text for k in ("qo'sh", "qosh", "add", "ustiga"))
                        else "extract_vat"
                    )
                    calc_res = calculate_vat_and_depreciation(
                        amount=val,
                        vat_rate=vat_r,
                        mode=calc_mode,
                        lex_excerpt=lex_note,
                        lex_url=lex_url,
                    )
                elif "soliq" in lower_text or rate_m:
                    tax_name_match = re.search(
                        r"([a-zа-яёʻ’‘\-\s]{2,30}?soli[qg][a-zа-яёʻ’‘]*)",
                        lower_text,
                    )
                    detected_tax_name = (
                        tax_name_match.group(1).strip().capitalize()
                        if tax_name_match
                        else "Soliq"
                    )
                    t_low = detected_tax_name.lower()
                    art_hint = ""
                    default_r = 12.0
                    if "foyda" in t_low:
                        art_hint, default_r = "337-modda", 15.0
                    elif "aylanma" in t_low:
                        art_hint, default_r = "467-modda", 4.0
                    elif "ijtimoiy" in t_low:
                        art_hint, default_r = "405-modda", 12.0
                    elif "mol-mulk" in t_low or "mol mulk" in t_low:
                        art_hint, default_r = "415-modda", 1.5
                    elif "yer" in t_low:
                        art_hint, default_r = "429-modda", 1.0

                    if rate_m:
                        tax_r = float(rate_m.group(1).replace(",", "."))
                        lex_note, lex_url = "", "[https://lex.uz/docs/-4674902](https://lex.uz/docs/-4674902)"
                    else:
                        tax_r, lex_note, lex_url = await fetch_lex_uz_tax_rate(
                            user_id,
                            f"{detected_tax_name} stavkasi",
                            art_hint,
                            default_r,
                        )

                    calc_res = calculate_vat_and_depreciation(
                        amount=val,
                        vat_rate=tax_r,
                        mode="custom_tax",
                        tax_label=detected_tax_name,
                        lex_excerpt=lex_note,
                        lex_url=lex_url,
                    )
                else:
                    vat_r, lex_note, lex_url = await fetch_lex_uz_tax_rate(
                        user_id,
                        "qo'shilgan qiymat solig'i QQS stavkasi",
                        "258-modda",
                        12.0,
                    )
                    calc_res = calculate_vat_and_depreciation(
                        amount=val,
                        vat_rate=vat_r,
                        mode="extract_vat",
                        lex_excerpt=lex_note,
                        lex_url=lex_url,
                    )

                reply_txt = f"🧮 Hisob-kitob tayyor, Janob:\n{calc_res}"
                save_message_to_db(user_id, "user", text_body)
                save_message_to_db(user_id, "model", reply_txt)
                await send_jarvis_reply(message, reply_txt)
                return
            except ValueError:
                pass

        text_body = f"Soliq kodeksi (site:lex.uz) asosida hisob-kitob va modda matni: {text_body}"
        lower_text = text_body.lower()

    if is_prohibited_uzb_content(text_body):
        await message.answer(
            "Uzr so‘rayman, Janob. O‘zbekiston Respublikasi qonunchiligida taqiqlangan "
            "ma’ruzalar, kitoblar, ekstremistik oqimlar yoki bloklangan manbalarni qidira olmayman hamda yuklab bera olmayman.",
            reply_markup=MAIN_MENU_KEYBOARD,
        )
        return

    if any(w in lower_text for w in ("kurs", "dollar", "dollr", "yevro", "evro", "rubl", "valyuta")) and not any(
        k in lower_text for k in REMINDER_KEYWORDS
    ):
        try:
            cbu_reply = await fetch_cbu_currency_rates(lower_text)
            if cbu_reply:
                save_message_to_db(user_id, "user", text_body)
                save_message_to_db(user_id, "model", cbu_reply)
                await send_jarvis_reply(message, cbu_reply)
                return
        except Exception as cbu_err:
            logging.warning(f"CBU valyuta kursini olishda xato: {cbu_err}")

    tg_url_match = TELEGRAM_URL_PATTERN.search(text_body)
    at_channel_match = re.search(r"@([a-zA-Z0-9_]{4,})", text_body)
    is_telegram_query = bool(tg_url_match) or (
        any(k in lower_text for k in TELEGRAM_SEARCH_KEYWORDS)
    )

    if is_telegram_query:
        await bot.send_chat_action(chat_id=message.chat.id, action="typing")
        target_channel = (
            tg_url_match.group(1)
            if tg_url_match
            else (at_channel_match.group(1) if at_channel_match else "")
        )
        clean_tg_kw = re.sub(
            r"(https?://\S+|@[a-zA-Z0-9_]+|\b(jarvis|telegram|telegramdan|telegramdagi|kanaldan|kanallardan|dan|dagi|oxirgi|yangi|postlarni|xabarlarni|qo'shiq|qoshiq|qo'shiqlarini|qoshig'ini|video|videolarini|topib|top|ber|o'qib|oqib|chiqar|menga)\b)",
            " ",
            lower_text,
        )
        clean_tg_kw = re.sub(r"\s+", " ", clean_tg_kw).strip()

        if target_channel:
            try:
                posts = await fetch_public_telegram_channel_posts(
                    target_channel, keyword=clean_tg_kw, limit=6
                )
                if posts:
                    lines = [f"📢 Ochiq Telegram kanali ({posts[0]['channel']}) natijalari:"]
                    for idx, p in enumerate(posts, start=1):
                        lines.append(f"\n{idx}. {p['text']}\n   🔗 {p['url']}")
                    reply_text = "\n".join(lines)
                    save_message_to_db(user_id, "user", text_body)
                    save_message_to_db(user_id, "model", reply_text)
                    await send_jarvis_reply(message, reply_text)
                    return
            except PermissionError as pe:
                await message.answer(
                    f"Uzr so‘rayman, Janob. {pe}", reply_markup=MAIN_MENU_KEYBOARD
                )
                return
            except Exception as tg_err:
                logging.warning(f"Ochiq Telegram kanalini o'qishda xatolik: {tg_err}")

        tg_search_prompt = (
            f"Ochiq Telegram kanallari va postlari (site:t.me) ichidan quyidagi so'rov bo'yicha "
            f"eng mos kanallar/postlar va ularning haqiqiy t.me havolalarini ro'yxat qilib ber: {clean_tg_kw or text_body}"
        )
        try:
            response, _, _ = await send_message_with_fallback(
                user_id, tg_search_prompt, use_custom_tools=False, enable_google_search=True
            )
            reply_text = (
                format_response_with_sources(response)
                or "Janob, ochiq Telegram kanallaridan mos natija topilmadi."
            )
            save_message_to_db(user_id, "user", text_body)
            save_message_to_db(user_id, "model", reply_text)
            await send_jarvis_reply(message, reply_text)
        except Exception as e:
            await message.answer(
                f"Uzr so‘rayman, Janob. {e}", reply_markup=MAIN_MENU_KEYBOARD
            )
        return

    is_book_query = any(b in lower_text for b in BOOK_SEARCH_KEYWORDS)
    wants_audio_book = is_book_query and any(
        a in lower_text for a in ("audio", "mp3", "ovoz", "audiokitob", "eshit")
    )
    wants_pdf_book_download = (
        is_book_query
        and not wants_audio_book
        and any(w in lower_text for w in ("pdf", "yukl", "tort", "skachat", "fayl"))
    )

    if wants_pdf_book_download:
        status_msg = await message.answer(
            "Janob, ishonchli ochiq kutubxonalardan kitobning PDF nusxasi qidirilmoqda va yuklanmoqda..."
        )
        await bot.send_chat_action(chat_id=message.chat.id, action="upload_document")
        try:
            pdf_bytes, pdf_filename, summary_text, source_lines = (
                await fetch_trusted_open_book_pdf(user_id, text_body)
            )
            sources_block = (
                "\n\nIsbotlangan ochiq manbalar:\n" + "\n".join(source_lines)
                if source_lines
                else ""
            )

            if pdf_bytes:
                doc_file = BufferedInputFile(pdf_bytes, filename=pdf_filename)
                caption_txt = f"📚 {pdf_filename}\nIshonchli ochiq manbadan yuklandi."
                await message.answer_document(
                    document=doc_file,
                    caption=caption_txt[:1000],
                    reply_markup=MAIN_MENU_KEYBOARD,
                )
                await status_msg.delete()

                reply_text = (
                    (summary_text or f"Janob, '{pdf_filename}' PDF fayli tayyor.")
                    + sources_block
                )
                save_message_to_db(user_id, "user", text_body)
                save_message_to_db(user_id, "model", reply_text)
                await send_jarvis_reply(message, reply_text)
                return

            await status_msg.delete()
            fallback_reply = (
                (
                    summary_text
                    or "Janob, ushbu kitob bo‘yicha ochiq kutubxona sahifalari topildi, lekin to‘g‘ridan-to‘g‘ri PDF fayl yuklash havolasi mavjud emas."
                )
                + sources_block
            )
            save_message_to_db(user_id, "user", text_body)
            save_message_to_db(user_id, "model", fallback_reply)
            await send_jarvis_reply(message, fallback_reply)
            return
        except PermissionError as pe:
            await status_msg.edit_text(f"Uzr so‘rayman, Janob. {pe}")
            return
        except Exception as book_err:
            logging.warning(f"Kitob PDF yuklashda xatolik: {book_err}")
            try:
                await status_msg.delete()
            except Exception:
                pass

    is_make_ai_video = any(
        k in lower_text
        for k in (
            "ai video",
            "sun'iy intellekt video",
            "video yasab",
            "video yasa",
            "video yarat",
            "video tayyorla",
        )
    ) and not any(
        w in lower_text for w in ("youtube", "yutub", "yutube", "silka", "havola", "link")
    )

    if is_make_ai_video:
        clean_topic = re.sub(
            r"\b(menga|jarvis|ai|sun'iy|intellekt|video|yasab|yasa|yarat|tayyorla|ber|mavzusi|mavzusida|haqida|bo'yicha|boyicha)\b",
            " ",
            text_body,
            flags=re.IGNORECASE,
        )
        clean_topic = re.sub(r"\s+", " ", clean_topic).strip(" -.,!?\"'") or text_body

        status_msg = await message.answer(
            f"Janob, '{clean_topic}' mavzusida AI video ssenariy, tasvirlar, ovoz va subtitrlar bilan .mp4 fayl yig‘ilmoqda..."
        )
        await bot.send_chat_action(chat_id=message.chat.id, action="upload_video")

        try:
            with tempfile.TemporaryDirectory() as tmp_dir:
                mp4_path, script_summary = await create_ai_video_file(
                    topic=clean_topic,
                    api_keys=API_KEYS_POOL,
                    models=FALLBACK_MODELS,
                    tts_voice=TTS_VOICE,
                    out_dir=tmp_dir,
                )
                await message.answer_video(
                    video=FSInputFile(mp4_path),
                    caption=f"🎬 {clean_topic}\n\n{script_summary}"[:1000],
                    reply_markup=MAIN_MENU_KEYBOARD,
                )
            await status_msg.delete()
            save_message_to_db(user_id, "user", text_body)
            save_message_to_db(user_id, "model", f"AI .mp4 video yaratildi: {script_summary}")
        except Exception as vid_err:
            logging.exception("AI video yaratishda xato:")
            await status_msg.edit_text(f"Uzr so‘rayman, Janob. AI video yaratishda xato: {vid_err}")
        return

    is_my_yt_query = any(k in lower_text for k in MY_YT_KEYWORDS) and any(
        w in lower_text
        for w in (
            "youtube",
            "yutub",
            "yutube",
            "video",
            "fayl",
            "ro'yxat",
            "royxat",
            "yukl",
            "tort",
            "tahlil",
            "taxlil",
            "tavsiya",
        )
    )

    yt_match = YOUTUBE_URL_PATTERN.search(text_body)
    is_book_pdf_only = is_book_query and not wants_audio_book
    is_creative_ai_request = any(
        w in lower_text
        for w in (
            "yasab ber",
            "yasa",
            "yarat",
            "tayyorla",
            "ssenariy",
            "prompt",
            "promt",
            "ai video",
            "sun'iy intellekt video",
            "reja",
        )
    )
    has_media_download_intent = (
        not is_my_yt_query
        and not is_book_pdf_only
        and not is_creative_ai_request
        and not any(k in lower_text for k in FILE_GEN_KEYWORDS)
        and any(w in lower_text for w in YT_MEDIA_KEYWORDS)
    )

    if yt_match or has_media_download_intent:
        if yt_match:
            yt_target = yt_match.group(1)
        else:
            clean_query = re.sub(
                r"\b(jarvis|youtube|yutub|yutube|dan|ni|bironta|bir|video|videosini|videoni|qo'shiq|qoshiq|qo'shig'ini|qoshig'ini|qoʻshigʻini|to'plam|toplam|to'plamini|toplamini|musiqa|audio|mp3|mp4|topib|top|yuklab|yuklaver|yukla|tortib|tort|skachat|tashlab|tashla|ber|bersang|bersinda|qilib|shuni|silkasini|silka|havolasini|havola|linkini|link|varyant|variant|varyantlar|variantlar|ha|ham|menga|desam|kerak|bo'laveradi|bolaveradi|farmat|format|farmatini|formatini)\b",
                " ",
                lower_text,
            )
            clean_query = re.sub(r"\s+", " ", clean_query).strip()
            if is_book_query and "audiokitob" not in clean_query:
                clean_query = f"{clean_query} audiokitob".strip()
            yt_target = clean_query or text_body

        audio_only = any(k in lower_text for k in AUDIO_INTENT_KEYWORDS)
        link_only = any(k in lower_text for k in LINK_ONLY_KEYWORDS) and not any(
            k in lower_text for k in ("yukl", "tort", "skachat", "mp3", "mp4", "audio", "video", "fayl", "to'plam", "toplam")
        )

        try:
            log_summary = await process_yt_download_and_send(
                message, yt_target, audio_only, link_only
            )
            save_message_to_db(user_id, "user", text_body)
            save_message_to_db(user_id, "model", log_summary)
        except Exception:
            logging.exception("YouTube yuklashda xatolik:")
        return

    await bot.send_chat_action(chat_id=message.chat.id, action="typing")

    try:
        needs_custom_tools = should_enable_custom_tools(text_body)
        is_tax_query = any(k in lower_text for k in TAX_DOMAIN_KEYWORDS)
        is_legal_query = any(k in lower_text for k in LEGAL_DOMAIN_KEYWORDS)
        strict_official_mode = not needs_custom_tools and (is_tax_query or is_legal_query)
        strict_book_mode = not needs_custom_tools and not strict_official_mode and is_book_query
        use_search_for_text = not needs_custom_tools

        if strict_book_mode:
            trusted_filter = " OR ".join(f"site:{s}" for s in TRUSTED_BOOK_SITES)
            query_to_send = (
                f"Faqat ishonchli va taqiqlanmagan ochiq elektron kutubxona manbalaridan "
                f"({trusted_filter}) quyidagi kitobning PDF, elektron yoki audio (audiokitob) "
                f"shaklini topib, muallifi, qisqacha tavsifi va haqiqiy manba havolalarini keltir. "
                f"Taqiqlangan yoki shubhali manbalardan foydalanma: {text_body}"
            )
        elif not needs_custom_tools and is_legal_query:
            query_to_send = (
                f"O'zbekiston Respublikasi qonunchiligi va rasmiy huquqiy manbalari "
                f"(site:lex.uz OR site:parliament.gov.uz) ma'lumotlari asosida quyidagi so'rovga "
                f"aniq modda raqamlari, moddada yozilgan mazmun, sanalar va havolalar bilan javob ber: {text_body}"
            )
        elif not needs_custom_tools and is_tax_query:
            query_to_send = (
                f"O'zbekiston Respublikasi buxgalteriya hisobi (BHMS), Soliq kodeksi va rasmiy manbalari "
                f"(site:lex.uz OR site:soliq.uz OR site:my.soliq.uz OR site:new.soliqservis.uz) "
                f"ma'lumotlari asosida quyidagi buxgalteriya/soliq savoliga aniq modda raqamlari, modda mazmuni, stavkalar, "
                f"provodka/hisob-kitob va rasmiy havolalar bilan javob ber: {text_body}"
            )
        elif not needs_custom_tools:
            query_to_send = (
                f"Quyidagi savolga tekshirilgan, aniq va isbotlangan manbalar asosida "
                f"faktlar va havolalar bilan javob ber: {text_body}"
            )
        else:
            query_to_send = text_body

        response, generated_files, yt_requests = await send_message_with_fallback(
            user_id,
            query_to_send,
            use_custom_tools=needs_custom_tools,
            enable_google_search=use_search_for_text,
        )
        reply_text = (
            format_response_with_sources(
                response,
                strict_book_sources=strict_book_mode,
                strict_official_sources=strict_official_mode,
            )
            or "Kechirasiz, Janob, javob shakllantirishda uzilish yuz berdi."
        )

        save_message_to_db(user_id, "user", text_body)
        save_message_to_db(user_id, "model", reply_text)

        await send_jarvis_reply(message, reply_text)
        if generated_files:
            await send_generated_files(message, generated_files)
        for req in yt_requests:
            await process_yt_download_and_send(
                message, req["url"], req["audio_only"], link_only=False
            )

    except Exception as e:
        logging.exception("Matn so'rovida xatolik:")
        await message.answer(
            f"Uzr so‘rayman, Janob. {e}", reply_markup=MAIN_MENU_KEYBOARD
        )


async def health_check(request):
    return web.Response(text="J.A.R.V.I.S. 24/7 faol!")


async def start_web_server():
    app = web.Application()
    app.router.add_get("/", health_check)
    runner = web.AppRunner(app)
    await runner.setup()
    port = int(os.getenv("PORT", 8080))
    site = web.TCPSite(runner, "0.0.0.0", port)
    await site.start()


async def main():
    logging.basicConfig(level=logging.INFO)
    init_db()
    await start_web_server()
    asyncio.create_task(reminder_scheduler())
    asyncio.create_task(youtube_subscription_watcher())
    await asyncio.sleep(3.5)
    await dp.start_polling(bot, drop_pending_updates=False)


if __name__ == "__main__":
    asyncio.run(main())