"""
O'qituvchilar davomati Telegram boti (geo joylashuv asosida).

- Bir nechta bino (asosiy maktab va filiallar): har birining joylashuvi va radiusi alohida.
- Har bir xodim o'z binosiga biriktiriladi; masofa o'sha binogacha hisoblanadi.
- Radius ichida: 🟢 "Siz bino ichidasiz" + tasdiqlash tugmasi; tashqarida: 🔴.
- Har bir xodimning shaxsiy haftalik ish jadvali (dars yuklamasiga qarab).
- Jonli joylashuv (Live Location) orqali ish vaqtida hududdan chiqib ketishni nazorat qilish.
- Admin: binolar, umumiy ish vaqti, xodim jadvali, keldi-ketdini tahrirlash,
  bugungi hisobot (bino bo'yicha), Excel hisobot.
"""
import asyncio
import io
import json
import logging
import math
import os
import re
import sqlite3
import time
from datetime import date, datetime, timedelta
from zoneinfo import ZoneInfo

from aiogram import Bot, Dispatcher, F, Router
from aiogram.client.default import DefaultBotProperties
from aiogram.filters import CommandStart, StateFilter
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import State, StatesGroup
from aiogram.types import (BufferedInputFile, CallbackQuery, InlineKeyboardButton,
                           InlineKeyboardMarkup, KeyboardButton, Message,
                           ReplyKeyboardMarkup, ReplyKeyboardRemove)
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

# ----------------------------- SOZLAMALAR -----------------------------
load_dotenv()
BOT_TOKEN = os.getenv("BOT_TOKEN", "")
ADMIN_IDS = {int(x) for x in os.getenv("ADMIN_IDS", "").replace(" ", "").split(",") if x}
DB_PATH = os.getenv("DB_PATH", "davomat.db")
TZ = ZoneInfo(os.getenv("TZ_NAME", "Asia/Tashkent"))
CONFIRM_TIMEOUT = 120                                   # tasdiqlash tugmasi amal qilish vaqti (soniya)
NOTIFY_ADMINS = os.getenv("NOTIFY_ADMINS", "0") == "1"  # har bir keldi/ketdi adminga yuborilsinmi
EXIT_BUFFER = int(os.getenv("EXIT_BUFFER", "15"))       # GPS tebranishi uchun qo'shimcha metr

DEFAULTS = {
    "radius": "30",
    "work_start": "08:00",
    "work_end": "16:00",
    "late_grace": "5",           # kechikish uchun ruxsat etilgan daqiqa
    "work_days": "1,2,3,4,5,6",  # 1=Dushanba ... 7=Yakshanba
}

logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
log = logging.getLogger("davomat")

# ----------------------------- MA'LUMOTLAR BAZASI -----------------------------
_db_dir = os.path.dirname(DB_PATH)
if _db_dir:
    os.makedirs(_db_dir, exist_ok=True)
db = sqlite3.connect(DB_PATH, check_same_thread=False)
db.row_factory = sqlite3.Row
db.executescript("""
CREATE TABLE IF NOT EXISTS settings(key TEXT PRIMARY KEY, value TEXT);
CREATE TABLE IF NOT EXISTS teachers(
    user_id INTEGER PRIMARY KEY, full_name TEXT, phone TEXT,
    status TEXT DEFAULT 'pending', created_at TEXT);
CREATE TABLE IF NOT EXISTS attendance(
    id INTEGER PRIMARY KEY AUTOINCREMENT, user_id INTEGER, day TEXT,
    check_in TEXT, in_dist REAL, check_out TEXT, out_dist REAL,
    early_exit INTEGER DEFAULT 0, UNIQUE(user_id, day));
CREATE TABLE IF NOT EXISTS zone_events(
    id INTEGER PRIMARY KEY AUTOINCREMENT, user_id INTEGER, day TEXT,
    left_at TEXT, back_at TEXT, max_dist REAL);
CREATE TABLE IF NOT EXISTS buildings(
    id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT, lat REAL, lon REAL, radius INTEGER DEFAULT 30);
""")


def _add_column(table, col, decl):
    if col not in [r["name"] for r in db.execute(f"PRAGMA table_info({table})")]:
        db.execute(f"ALTER TABLE {table} ADD COLUMN {col} {decl}")


def get_setting(key):
    row = db.execute("SELECT value FROM settings WHERE key=?", (key,)).fetchone()
    return row["value"] if row else DEFAULTS.get(key)


def set_setting(key, value):
    db.execute("INSERT INTO settings(key,value) VALUES(?,?) "
               "ON CONFLICT(key) DO UPDATE SET value=excluded.value", (key, str(value)))
    db.commit()


# Migratsiya: eski bazaga yangi ustunlar va birinchi bino
_add_column("teachers", "schedule", "TEXT")
_add_column("teachers", "building_id", "INTEGER")
_add_column("attendance", "edited", "INTEGER DEFAULT 0")   # 1 = admin tahriri, 2 = avtomatik chiqish
_add_column("attendance", "live", "INTEGER DEFAULT 0")     # 1 = jonli joylashuv yoqilgan
if not db.execute("SELECT 1 FROM buildings").fetchone():
    _lat, _lon = get_setting("school_lat"), get_setting("school_lon")
    db.execute("INSERT INTO buildings(name,lat,lon,radius) VALUES(?,?,?,?)",
               ("Asosiy bino", float(_lat) if _lat else None, float(_lon) if _lon else None,
                int(float(get_setting("radius")))))
db.execute("UPDATE teachers SET building_id=(SELECT MIN(id) FROM buildings) WHERE building_id IS NULL")
db.commit()


def get_teacher(uid):
    return db.execute("SELECT * FROM teachers WHERE user_id=?", (uid,)).fetchone()


def active_teachers(bid=None):
    if bid:
        return db.execute("SELECT * FROM teachers WHERE status='active' AND building_id=? ORDER BY full_name",
                          (bid,)).fetchall()
    return db.execute("SELECT * FROM teachers WHERE status='active' ORDER BY building_id, full_name").fetchall()


def get_att(uid, day):
    return db.execute("SELECT * FROM attendance WHERE user_id=? AND day=?", (uid, day)).fetchone()


def open_zone_event(uid, day):
    return db.execute("SELECT * FROM zone_events WHERE user_id=? AND day=? AND back_at IS NULL "
                      "ORDER BY id DESC LIMIT 1", (uid, day)).fetchone()


def zone_count(uid, day):
    return db.execute("SELECT COUNT(*) c FROM zone_events WHERE user_id=? AND day=?", (uid, day)).fetchone()["c"]


# ----------------------------- BINOLAR -----------------------------
def all_buildings():
    return db.execute("SELECT * FROM buildings ORDER BY id").fetchall()


def get_building(bid):
    return db.execute("SELECT * FROM buildings WHERE id=?", (bid,)).fetchone() if bid else None


def teacher_building(t):
    return get_building(t["building_id"]) if t else None


def bname(bid):
    b = get_building(bid)
    return b["name"] if b else "—"


def multi_building():
    return len(all_buildings()) > 1


def building_staff_count(bid):
    return db.execute("SELECT COUNT(*) c FROM teachers WHERE building_id=? AND status IN ('active','pending')",
                      (bid,)).fetchone()["c"]


# ----------------------------- YORDAMCHI FUNKSIYALAR -----------------------------
def now():
    return datetime.now(TZ)


def hm_to_minutes(hm):
    h, m = hm.split(":")[:2]
    return int(h) * 60 + int(m)


def now_minutes():
    n = now()
    return n.hour * 60 + n.minute


def distance_m(lat1, lon1, lat2, lon2):
    """Ikki nuqta orasidagi masofa (metr), Haversine formulasi."""
    r = 6371000
    p1, p2 = math.radians(lat1), math.radians(lat2)
    dp, dl = p2 - p1, math.radians(lon2 - lon1)
    a = math.sin(dp / 2) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dl / 2) ** 2
    return 2 * r * math.asin(math.sqrt(a))


def parse_coords(text):
    """'41.311081, 69.240562' yoki Google Maps havolasidan koordinata ajratadi."""
    m = re.search(r"(-?\d{1,2}\.\d{3,})\s*[,; ]\s*(-?\d{1,3}\.\d{3,})", text or "")
    if not m:
        return None
    lat, lon = float(m.group(1)), float(m.group(2))
    return (lat, lon) if -90 <= lat <= 90 and -180 <= lon <= 180 else None


def parse_hours(text):
    m = re.fullmatch(r"\s*(\d{1,2}):(\d{2})\s*[-–—]\s*(\d{1,2}):(\d{2})\s*", text or "")
    if not m:
        return None
    h1, m1, h2, m2 = map(int, m.groups())
    if not (0 <= h1 < 24 and 0 <= h2 < 24 and m1 < 60 and m2 < 60) or h1 * 60 + m1 >= h2 * 60 + m2:
        return None
    return f"{h1:02d}:{m1:02d}", f"{h2:02d}:{m2:02d}"


def late_minutes(check_in, start):
    """Kechikkan daqiqalar (ruxsat etilgan vaqtdan oshsa), aks holda 0."""
    if not check_in or not start:
        return 0
    diff = hm_to_minutes(check_in) - hm_to_minutes(start)
    return diff if diff > int(get_setting("late_grace")) else 0


def worked(check_in, check_out):
    if not check_in or not check_out:
        return ""
    mins = hm_to_minutes(check_out) - hm_to_minutes(check_in)
    return f"{mins // 60}:{mins % 60:02d}" if mins > 0 else ""


def work_days():
    return {int(x) for x in get_setting("work_days").split(",") if x.strip()}


def split_text(text, limit=4000):
    parts, buf = [], ""
    for line in text.split("\n"):
        if len(buf) + len(line) + 1 > limit:
            parts.append(buf)
            buf = ""
        buf += line + "\n"
    if buf.strip():
        parts.append(buf)
    return parts


# ----------------------------- XODIM JADVALI -----------------------------
DAY_KEYS = ["du", "se", "ch", "pa", "ju", "sh", "ya"]
DAY_SHORT = ["Du", "Se", "Ch", "Pa", "Ju", "Sh", "Ya"]
OFF_WORDS = {"-", "—", "dam", "yo'q", "yoq", "yo‘q", "yoʻq"}


def general_schedule():
    s, e = get_setting("work_start"), get_setting("work_end")
    return {str(d): f"{s}-{e}" for d in work_days()}


def teacher_schedule(t):
    """Xodimning shaxsiy jadvali (bo'lmasa None)."""
    if t and t["schedule"]:
        try:
            return json.loads(t["schedule"])
        except ValueError:
            pass
    return None


def hours_for(uid, day: date):
    """Xodimning shu kungi ish vaqti (start, end) yoki None (dam olish kuni)."""
    sched = teacher_schedule(get_teacher(uid)) or general_schedule()
    v = sched.get(str(day.isoweekday()))
    return tuple(v.split("-")) if v else None


def fmt_hours(h):
    return f"{h[0]}–{h[1]}" if h else "dam olish"


def parse_schedule(text):
    """
    Formatlar:
      08:00-13:00            -> umumiy ish kunlarining hammasiga
      Du 08:00-13:00         -> kun bo'yicha
      Du-Pa 08:00-12:00      -> kunlar oralig'i
      Ch -   yoki  Ch dam    -> dam olish
    Yozilmagan kunlar dam olish kuni hisoblanadi.
    Natija: (dict, None) yoki (None, xato_matni)
    """
    lines = [ln.strip().lower() for ln in (text or "").splitlines() if ln.strip()]
    if not lines:
        return None, "Bo'sh xabar."
    if len(lines) == 1 and parse_hours(lines[0]):
        a, b = parse_hours(lines[0])
        return {str(d): f"{a}-{b}" for d in work_days()}, None
    result = {}
    for ln in lines:
        m = re.match(r"^([a-zʻ'`‘]+)(?:\s*[-–]\s*([a-zʻ'`‘]+))?[\s:]+(.+)$", ln)
        if not m:
            return None, f"Tushunarsiz qator: <code>{ln}</code>"
        k1, k2, rest = m.group(1)[:2], (m.group(2) or "")[:2], m.group(3).strip()
        if k1 not in DAY_KEYS or (k2 and k2 not in DAY_KEYS):
            return None, f"Kun nomi noto'g'ri: <code>{ln}</code> (Du, Se, Ch, Pa, Ju, Sh, Ya)"
        i1 = DAY_KEYS.index(k1)
        i2 = DAY_KEYS.index(k2) if k2 else i1
        if i2 < i1:
            return None, f"Kunlar oralig'i noto'g'ri: <code>{ln}</code>"
        if rest in OFF_WORDS:
            val = None
        else:
            h = parse_hours(rest)
            if not h:
                return None, f"Vaqt noto'g'ri: <code>{ln}</code> (masalan 08:00-13:00)"
            val = f"{h[0]}-{h[1]}"
        for i in range(i1, i2 + 1):
            if val:
                result[str(i + 1)] = val
            else:
                result.pop(str(i + 1), None)
    if not result:
        return None, "Kamida bitta ish kuni bo'lishi kerak."
    return result, None


def format_schedule(sched):
    return "\n".join(f"{DAY_SHORT[i]}: " + (sched[str(i + 1)].replace("-", "–") if sched.get(str(i + 1)) else "dam")
                     for i in range(7))


def parse_att_edit(text):
    """
    '07.12.2026 08:05-16:10' | '07.12.2026 08:05' | '07.12.2026 -' | '08:05-16:10' (bugun)
    Natija: (sana, kelish, ketish) ; kelish == 'delete' -> o'chirish ; xato bo'lsa None
    """
    s = (text or "").strip()
    d = now().date()
    m = re.match(r"^(\d{1,2})\.(\d{1,2})\.(\d{4})\s*(.*)$", s)
    if m:
        try:
            d = date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
        except ValueError:
            return None
        s = m.group(4).strip()
    if d > now().date():
        return None
    if s.lower() in OFF_WORDS:
        return d, "delete", None
    h = parse_hours(s)
    if h:
        return d, h[0], h[1]
    m = re.fullmatch(r"(\d{1,2}):(\d{2})", s)
    if m and int(m.group(1)) < 24 and int(m.group(2)) < 60:
        return d, f"{int(m.group(1)):02d}:{m.group(2)}", None
    return None


# ----------------------------- KLAVIATURALAR -----------------------------
BTN_LOC = "📍 Joylashuvni yuborish"
BTN_MY = "📊 Davomatim va jadvalim"
BTN_LIVE = "📡 Jonli kuzatuvni yoqish"
BTN_TODAY = "📋 Bugungi hisobot"
BTN_EXCEL = "📅 Excel hisobot"
BTN_SCHOOL = "🏫 Binolar"
BTN_SETTINGS = "⚙️ Sozlamalar"
BTN_TEACHERS = "👥 Xodimlar"
BTN_CANCEL = "❌ Bekor qilish"

LIVE_HELP = ("📡 <b>Jonli joylashuvni yoqish</b> (ish vaqtida hududdan chiqib ketishni nazorat qilish uchun):\n\n"
             "1. Shu chatda 📎 (qisqich) belgisini bosing\n"
             "2. <b>Joylashuv</b> (Location) ni tanlang\n"
             "3. <b>Jonli joylashuvni ulashish</b> (Share Live Location) ni bosing\n"
             "4. Muddatni <b>8 soat</b> (yoki \"o'zim o'chirgunimcha\") qilib tanlang\n\n"
             "Binodan uzoqlashsangiz, bot avtomatik ogohlantiradi va adminga xabar beradi.\n"
             "<i>Telefonda Telegram'ga joylashuvdan doim foydalanish (fon rejimi) ruxsatini bering.</i>")

teacher_kb = ReplyKeyboardMarkup(resize_keyboard=True, keyboard=[
    [KeyboardButton(text=BTN_LOC, request_location=True)],
    [KeyboardButton(text=BTN_LIVE), KeyboardButton(text=BTN_MY)],
])
admin_kb = ReplyKeyboardMarkup(resize_keyboard=True, keyboard=[
    [KeyboardButton(text=BTN_TODAY), KeyboardButton(text=BTN_EXCEL)],
    [KeyboardButton(text=BTN_TEACHERS), KeyboardButton(text=BTN_SETTINGS)],
    [KeyboardButton(text=BTN_SCHOOL)],
])
cancel_kb = ReplyKeyboardMarkup(resize_keyboard=True, keyboard=[[KeyboardButton(text=BTN_CANCEL)]])
admin_loc_kb = ReplyKeyboardMarkup(resize_keyboard=True, keyboard=[
    [KeyboardButton(text="📍 Hozirgi joylashuvim (bino ichida turib)", request_location=True)],
    [KeyboardButton(text=BTN_CANCEL)],
])
contact_kb = ReplyKeyboardMarkup(resize_keyboard=True, keyboard=[
    [KeyboardButton(text="📱 Telefon raqamni yuborish", request_contact=True)],
])


def ikb(rows):
    return InlineKeyboardMarkup(inline_keyboard=[[InlineKeyboardButton(text=t, callback_data=d) for t, d in row]
                                                 for row in rows])


# ----------------------------- HOLATLAR (FSM) -----------------------------
class Reg(StatesGroup):
    name = State()
    phone = State()
    building = State()


class Adm(StatesGroup):
    school_loc = State()
    school_manual = State()
    bradius = State()
    bname = State()
    bnew = State()
    hours = State()
    period = State()
    schedule = State()
    edit_att = State()


router = Router()
bot: Bot | None = None
PENDING: dict[int, dict] = {}   # tasdiqlanishi kutilayotgan kirish/chiqish


def is_admin(uid):
    return uid in ADMIN_IDS


async def notify_admins(text, kb=None):
    for aid in ADMIN_IDS:
        try:
            await bot.send_message(aid, text, reply_markup=kb)
        except Exception as e:
            log.warning("Adminga yuborilmadi %s: %s", aid, e)


async def safe_send(uid, text, **kw):
    try:
        await bot.send_message(uid, text, **kw)
    except Exception as e:
        log.warning("Xabar yuborilmadi %s: %s", uid, e)


def who(t):
    """Xodim nomi; bir nechta bino bo'lsa, bino nomi bilan."""
    return f"{t['full_name']} ({bname(t['building_id'])})" if multi_building() else t["full_name"]


# ----------------------------- START VA RO'YXATDAN O'TISH -----------------------------
REJECTED_TEXT = ("❌ Arizangiz rad etildi.\n\n"
                 "Ehtimol, bino yoki F.I.Sh noto'g'ri tanlangan. Ma'lumotlarni to'g'irlab, "
                 "qayta ro'yxatdan o'tishingiz mumkin 👇")
REREG_KB = ikb([[("📝 Qayta ro'yxatdan o'tish", "rereg")]])


def application_kb(uid):
    rows = [[("✅ Tasdiqlash", f"approve:{uid}"), ("❌ Rad etish", f"reject:{uid}")]]
    if multi_building():
        rows.append([("🏫 Binoni to'g'irlash", f"tb:{uid}")])
    return ikb(rows)


@router.callback_query(F.data == "rereg")
async def cb_rereg(c: CallbackQuery, state: FSMContext):
    t = get_teacher(c.from_user.id)
    if not t or t["status"] not in ("rejected", "blocked"):
        await c.message.edit_text("ℹ️ Holatingiz o'zgargan. /start ni bosing.")
        return await c.answer()
    await c.message.edit_text("📝 Qayta ro'yxatdan o'tish boshlandi.")
    await state.set_state(Reg.name)
    await c.message.answer("Familiya, ism, sharifingizni to'liq yozing:")
    await c.answer()


@router.message(CommandStart())
async def cmd_start(m: Message, state: FSMContext):
    await state.clear()
    uid = m.from_user.id
    if is_admin(uid):
        missing = [b["name"] for b in all_buildings() if b["lat"] is None]
        warn = (f"\n\n⚠️ Joylashuvi kiritilmagan binolar: <b>{', '.join(missing)}</b>.\n"
                f"<b>{BTN_SCHOOL}</b> bo'limida kiriting.") if missing else ""
        return await m.answer(f"👋 Admin paneli.{warn}", reply_markup=admin_kb)
    t = get_teacher(uid)
    if t and t["status"] == "active":
        return await m.answer(f"👋 Assalomu alaykum, {t['full_name']}!\n"
                              f"🏫 Binongiz: {bname(t['building_id'])}\n"
                              f"Kelganda va ketishda <b>{BTN_LOC}</b> tugmasini bosing.\n"
                              f"Kirishni tasdiqlagach, <b>{BTN_LIVE}</b> ni ham yoqing.",
                              reply_markup=teacher_kb)
    if t and t["status"] == "pending":
        return await m.answer("⏳ Arizangiz admin tasdig'ini kutmoqda.")
    if t and t["status"] == "rejected":
        return await m.answer(REJECTED_TEXT, reply_markup=REREG_KB)
    if t and t["status"] == "blocked":
        return await m.answer("⛔ Siz tizimdan chiqarilgansiz.\n"
                              "Xato bo'lgan bo'lsa, qayta ariza yuboring 👇",
                              reply_markup=ikb([[("📝 Qayta ariza yuborish", "reapply")],
                                                [("✏️ Ma'lumotlarni o'zgartirib ro'yxatdan o'tish", "rereg")]]))
    await state.set_state(Reg.name)
    await m.answer("👋 Xush kelibsiz! Ro'yxatdan o'tish uchun <b>familiya, ism, sharifingizni</b> yozing:")


@router.message(Reg.name, F.text)
async def reg_name(m: Message, state: FSMContext):
    name = " ".join(m.text.split())
    if len(name) < 5 or len(name.split()) < 2:
        return await m.answer("Iltimos, to'liq F.I.Sh yozing (masalan: Karimov Anvar Olimovich).")
    await state.update_data(name=name)
    await state.set_state(Reg.phone)
    await m.answer("📱 Telefon raqamingizni tugma orqali yuboring:", reply_markup=contact_kb)


async def finish_registration(user, state: FSMContext, bid, target: Message):
    data = await state.get_data()
    await state.clear()
    uid = user.id
    old = get_teacher(uid)
    db.execute("INSERT OR REPLACE INTO teachers(user_id,full_name,phone,status,created_at,schedule,building_id) "
               "VALUES(?,?,?,?,?,?,?)",
               (uid, data["name"], data["phone"], "pending", now().isoformat(),
                old["schedule"] if old else None, bid))
    db.commit()
    await target.answer(f"✅ Ariza yuborildi (🏫 {bname(bid)}). Admin tasdiqlagach xabar olasiz.",
                        reply_markup=ReplyKeyboardMarkup(keyboard=[[KeyboardButton(text="/start")]],
                                                         resize_keyboard=True))
    await notify_admins(f"🆕 Yangi xodim arizasi:\n<b>{data['name']}</b>\n📱 {data['phone']}\n🏫 {bname(bid)}",
                        application_kb(uid))


@router.message(Reg.phone, F.contact)
async def reg_phone(m: Message, state: FSMContext):
    if m.contact.user_id != m.from_user.id:
        return await m.answer("Faqat o'z raqamingizni tugma orqali yuboring.")
    await state.update_data(phone=m.contact.phone_number)
    bs = all_buildings()
    if len(bs) > 1:
        await state.set_state(Reg.building)
        await m.answer("✅ Raqam qabul qilindi.", reply_markup=ReplyKeyboardRemove())
        return await m.answer("🏫 <b>Qaysi binoda ishlaysiz?</b>",
                              reply_markup=ikb([[(b["name"], f"regb:{b['id']}")] for b in bs]))
    await finish_registration(m.from_user, state, bs[0]["id"], m)


@router.callback_query(Reg.building, F.data.startswith("regb:"))
async def reg_building(c: CallbackQuery, state: FSMContext):
    bid = int(c.data.split(":")[1])
    if not get_building(bid):
        return await c.answer("Bino topilmadi", show_alert=True)
    await c.message.edit_text(f"🏫 Tanlandi: <b>{bname(bid)}</b>")
    await finish_registration(c.from_user, state, bid, c.message)
    await c.answer()


@router.message(Reg.building)
async def reg_building_wrong(m: Message):
    await m.answer("Yuqoridagi ro'yxatdan binongizni tanlang 👆")


@router.message(Reg.phone)
async def reg_phone_wrong(m: Message):
    await m.answer("Iltimos, pastdagi <b>📱 Telefon raqamni yuborish</b> tugmasini bosing.", reply_markup=contact_kb)


@router.callback_query(F.data == "reapply")
async def cb_reapply(c: CallbackQuery):
    uid = c.from_user.id
    t = get_teacher(uid)
    if not t or t["status"] != "blocked":
        await c.message.edit_text("ℹ️ Holatingiz o'zgargan. /start ni bosing.")
        return await c.answer()
    db.execute("UPDATE teachers SET status='pending' WHERE user_id=?", (uid,))
    db.commit()
    await c.message.edit_text("✅ Qayta ariza yuborildi. Admin tasdiqlagach xabar olasiz.")
    await notify_admins(f"🔁 Qayta ariza (avval chiqarilgan xodim):\n<b>{t['full_name']}</b>\n"
                        f"📱 {t['phone']}\n🏫 {bname(t['building_id'])}",
                        application_kb(uid))
    await c.answer()


def blocked_teachers(bid=0):
    if bid:
        return db.execute("SELECT * FROM teachers WHERE status='blocked' AND building_id=? ORDER BY full_name",
                          (bid,)).fetchall()
    return db.execute("SELECT * FROM teachers WHERE status='blocked' ORDER BY full_name").fetchall()


async def show_blocked(m: Message, bid=0):
    bs = blocked_teachers(bid)
    text = (f"🚫 <b>Chiqarilgan xodimlar: {len(bs)}</b>\nQayta tiklash uchun xodimni bosing 👇"
            if bs else "🚫 Chiqarilgan xodimlar yo'q.")
    rows = [[(f"♻️ {t['full_name']}", f"restore:{t['user_id']}:{bid}")] for t in bs[:90]]
    rows.append([("⬅️ Xodimlar ro'yxati", f"tl:{bid}")])
    await m.edit_text(text, reply_markup=ikb(rows))


@router.callback_query(F.data.startswith("blk:"))
async def cb_blk(c: CallbackQuery):
    if is_admin(c.from_user.id):
        await show_blocked(c.message, int(c.data.split(":")[1]))
    await c.answer()


@router.callback_query(F.data.startswith("restore:"))
async def cb_restore(c: CallbackQuery):
    if not is_admin(c.from_user.id):
        return await c.answer()
    _, uid, bid = c.data.split(":")
    uid = int(uid)
    t = get_teacher(uid)
    if not t:
        return await c.answer("Topilmadi", show_alert=True)
    db.execute("UPDATE teachers SET status='active' WHERE user_id=?", (uid,))
    db.commit()
    await safe_send(uid, f"🎉 Admin sizni tizimga qayta tikladi! (🏫 {bname(t['building_id'])})\n"
                         f"Kelganda va ketishda <b>{BTN_LOC}</b> tugmasini bosing.", reply_markup=teacher_kb)
    await c.answer(f"{t['full_name']} qayta tiklandi", show_alert=True)
    await show_blocked(c.message, int(bid))


@router.callback_query(F.data.startswith(("approve:", "reject:", "block:")))
async def cb_teacher_status(c: CallbackQuery):
    if not is_admin(c.from_user.id):
        return await c.answer("Ruxsat yo'q", show_alert=True)
    action, uid = c.data.split(":")
    uid = int(uid)
    t = get_teacher(uid)
    if not t:
        return await c.answer("Topilmadi", show_alert=True)
    status = {"approve": "active", "reject": "rejected", "block": "blocked"}[action]
    db.execute("UPDATE teachers SET status=? WHERE user_id=?", (status, uid))
    db.commit()
    if action == "approve":
        await c.message.edit_text(f"✅ Tasdiqlandi: <b>{t['full_name']}</b>\n🏫 {bname(t['building_id'])}",
                                  reply_markup=ikb([[("🗓 Ish jadvalini kiritish", f"sched:{uid}")],
                                                    [("👤 Xodim sahifasi", f"t:{uid}")]]))
        await safe_send(uid, f"🎉 Siz tasdiqlandingiz! (🏫 {bname(t['building_id'])})\n"
                             f"Kelganda va ketishda <b>{BTN_LOC}</b> tugmasini bosing.", reply_markup=teacher_kb)
    elif action == "reject":
        await c.message.edit_text(f"❌ Rad etildi: <b>{t['full_name']}</b>\n"
                                  f"Xodimga ma'lumotlarini to'g'irlab qayta ro'yxatdan o'tish imkoni berildi.")
        await safe_send(uid, REJECTED_TEXT, reply_markup=REREG_KB)
    else:
        await c.answer(f"{t['full_name']} tizimdan chiqarildi", show_alert=True)
        return await show_teachers(c.message, t["building_id"] if multi_building() else 0, edit=True)
    await c.answer()


# ----------------------------- O'QITUVCHI: JOYLASHUV VA TASDIQLASH -----------------------------
@router.message(StateFilter(None), F.location)
async def on_location(m: Message):
    uid = m.from_user.id
    t = get_teacher(uid)
    if not t or t["status"] != "active":
        return await m.answer("Siz ro'yxatdan o'tmagansiz yoki hali tasdiqlanmagansiz. /start ni bosing.")
    if m.forward_origin or m.via_bot or m.venue:
        return await m.answer("❗ Uzatilgan (forward) yoki xaritadan tanlangan joy qabul qilinmaydi.\n"
                              f"Faqat <b>{BTN_LOC}</b> tugmasi orqali yuboring.", reply_markup=teacher_kb)
    b = teacher_building(t)
    if not b or b["lat"] is None:
        return await m.answer("⚠️ Binongiz joylashuvi hali admin tomonidan kiritilmagan.")

    is_live = bool(m.location.live_period)
    d = distance_m(m.location.latitude, m.location.longitude, b["lat"], b["lon"])
    radius = float(b["radius"])
    n = now()
    day = n.date().isoformat()
    rec = get_att(uid, day)
    h = hours_for(uid, n.date())

    if rec and rec["check_out"]:
        return await m.answer(f"ℹ️ Bugungi davomat yakunlangan.\n"
                              f"Kirish: {rec['check_in'][:5]}  •  Chiqish: {rec['check_out'][:5]}")

    # Kirgandan keyin yoqilgan jonli joylashuv -> faqat kuzatuvni boshlaymiz
    if is_live and rec and rec["check_in"]:
        db.execute("UPDATE attendance SET live=1 WHERE id=?", (rec["id"],))
        db.commit()
        await m.answer("📡 <b>Jonli kuzatuv yoqildi.</b>\nIsh vaqtida binodan uzoqlashsangiz, ogohlantiraman.\n"
                       "Ketishda <b>📍 Joylashuvni yuborish</b> orqali chiqishni tasdiqlang.")
        return await track_live(uid, m.location.latitude, m.location.longitude)

    action = "out" if rec and rec["check_in"] else "in"
    if d > radius:
        return await m.answer(f"🔴 <b>Siz bino ichida emassiz!</b>\n\n"
                              f"🏫 {b['name']}\n"
                              f"📏 Binogacha masofa: <b>{d:.0f} m</b> (ruxsat: {radius:.0f} m)\n"
                              f"Bino ichiga kirib, qaytadan joylashuv yuboring.\n\n"
                              f"<i>Maslahat: telefonda GPS yoqilganini tekshiring.</i>")

    PENDING[uid] = {"action": action, "dist": d, "ts": time.time(), "live": is_live}
    head = (f"🟢 <b>Siz bino ichidasiz</b>\n🏫 {b['name']}\n📏 Masofa: {d:.0f} m\n🕐 Vaqt: {n:%H:%M}\n"
            f"🗓 Bugungi ish vaqtingiz: {fmt_hours(h)}\n\n")
    if action == "in":
        note = "" if h else "ℹ️ Jadvalingiz bo'yicha bugun dam olish kuni.\n"
        await m.answer(head + note + "Kirishni tasdiqlang 👇",
                       reply_markup=ikb([[("✅ Kirishni tasdiqlash", "confirm:in")]]))
    elif h and now_minutes() < hm_to_minutes(h[1]):
        await m.answer(head + f"⚠️ Ish vaqtingiz hali tugamagan (tugash: {h[1]}).\n"
                              f"Chiqsangiz, <b>erta ketgan</b> deb belgilanadi.",
                       reply_markup=ikb([[("⚠️ Erta chiqishni tasdiqlash", "confirm:out")]]))
    else:
        await m.answer(head + "Chiqishni tasdiqlang 👇", reply_markup=ikb([[("✅ Chiqishni tasdiqlash", "confirm:out")]]))


@router.callback_query(F.data.startswith("confirm:"))
async def cb_confirm(c: CallbackQuery):
    uid = c.from_user.id
    action = c.data.split(":")[1]
    p = PENDING.pop(uid, None)
    if not p or p["action"] != action or time.time() - p["ts"] > CONFIRM_TIMEOUT:
        await c.message.edit_text("⌛ Tasdiqlash vaqti o'tdi. Joylashuvni qaytadan yuboring.")
        return await c.answer()
    t = get_teacher(uid)
    n = now()
    day, hms = n.date().isoformat(), n.strftime("%H:%M:%S")
    rec = get_att(uid, day)
    h = hours_for(uid, n.date())

    if action == "in":
        if rec and rec["check_in"]:
            await c.message.edit_text(f"ℹ️ Kirish allaqachon qayd etilgan: {rec['check_in'][:5]}")
            return await c.answer()
        db.execute("INSERT INTO attendance(user_id,day,check_in,in_dist,live) VALUES(?,?,?,?,?)",
                   (uid, day, hms, p["dist"], 1 if p.get("live") else 0))
        db.commit()
        late = late_minutes(hms, h[0] if h else None)
        extra = f"\n⏰ Kechikish: <b>{late} daqiqa</b>" if late else ("\n👍 O'z vaqtida" if h else "")
        await c.message.edit_text(f"✅ <b>Kirish tasdiqlandi</b>\n🕐 {n:%H:%M}  •  📏 {p['dist']:.0f} m{extra}")
        if not p.get("live"):
            await c.message.answer(LIVE_HELP)
        if NOTIFY_ADMINS:
            await notify_admins(f"🟢 {who(t)} keldi — {n:%H:%M}" + (f" (⏰ {late} daq kechikdi)" if late else ""))
    else:
        if not rec or not rec["check_in"] or rec["check_out"]:
            await c.message.edit_text("ℹ️ Chiqishni qayd etib bo'lmadi. Joylashuvni qayta yuboring.")
            return await c.answer()
        early = 1 if h and now_minutes() < hm_to_minutes(h[1]) else 0
        db.execute("UPDATE attendance SET check_out=?, out_dist=?, early_exit=? WHERE id=?",
                   (hms, p["dist"], early, rec["id"]))
        db.execute("UPDATE zone_events SET back_at=? WHERE user_id=? AND day=? AND back_at IS NULL", (hms, uid, day))
        db.commit()
        await c.message.edit_text(f"✅ <b>Chiqish tasdiqlandi</b>\n🕐 {n:%H:%M}  •  "
                                  f"Ishlagan vaqt: {worked(rec['check_in'], hms)}"
                                  + ("\n⚠️ Erta ketish sifatida belgilandi" if early else "\nXayr, yaxshi dam oling! 👋")
                                  + ("\n\n📡 Jonli joylashuvni endi o'chirishingiz mumkin." if rec["live"] else ""))
        if NOTIFY_ADMINS:
            await notify_admins(f"🚪 {who(t)} ketdi — {n:%H:%M}" + (" (⚠️ erta)" if early else ""))
    await c.answer("Tasdiqlandi ✅")


# ----------------------------- JONLI JOYLASHUV: HUDUDDAN CHIQISHNI NAZORAT -----------------------------
async def track_live(uid, lat, lon):
    """Jonli joylashuvning har bir yangilanishida chaqiriladi."""
    t = get_teacher(uid)
    if not t or t["status"] != "active":
        return
    b = teacher_building(t)
    if not b or b["lat"] is None:
        return
    n = now()
    day = n.date().isoformat()
    rec = get_att(uid, day)
    if not rec or not rec["check_in"] or rec["check_out"]:
        return  # faqat ishda bo'lgan vaqtda kuzatamiz
    if not rec["live"]:
        db.execute("UPDATE attendance SET live=1 WHERE id=?", (rec["id"],))
    d = distance_m(lat, lon, b["lat"], b["lon"])
    radius = float(b["radius"])
    ev = open_zone_event(uid, day)
    hms = n.strftime("%H:%M:%S")
    h = hours_for(uid, n.date())

    if ev is None and d > radius + EXIT_BUFFER:
        # Ish vaqti tugagan bo'lsa -> chiqishni avtomatik qayd etamiz
        if not h or now_minutes() >= hm_to_minutes(h[1]):
            db.execute("UPDATE attendance SET check_out=?, out_dist=?, early_exit=0, edited=2 WHERE id=?",
                       (hms, d, rec["id"]))
            db.commit()
            await safe_send(uid, f"🚪 Siz hududdan chiqdingiz. Ish vaqti tugagani uchun chiqish "
                                 f"<b>avtomatik qayd etildi</b> ({n:%H:%M}).\n📡 Jonli joylashuvni o'chirishingiz mumkin.")
            return
        db.execute("INSERT INTO zone_events(user_id,day,left_at,max_dist) VALUES(?,?,?,?)", (uid, day, hms, d))
        db.commit()
        await safe_send(uid, f"🔴 <b>Siz hududdan chiqib ketdingiz!</b>\n\n"
                             f"📏 Binodan masofa: {d:.0f} m\n🕐 Vaqt: {n:%H:%M}\n"
                             f"Ish vaqtingiz {h[1]} da tugaydi. Iltimos, binoga qayting.")
        await notify_admins(f"🔴 <b>{who(t)}</b> ish vaqtida hududdan chiqib ketdi\n"
                            f"🕐 {n:%H:%M}  •  📏 {d:.0f} m")
    elif ev is not None:
        if d <= radius:
            db.execute("UPDATE zone_events SET back_at=? WHERE id=?", (hms, ev["id"]))
            db.commit()
            mins = hm_to_minutes(hms) - hm_to_minutes(ev["left_at"])
            await safe_send(uid, f"🟢 Hududga qaytdingiz ({n:%H:%M}). Tashqarida: {mins} daqiqa.")
            await notify_admins(f"🟢 {who(t)} hududga qaytdi — {n:%H:%M} (tashqarida {mins} daq)")
        elif d > (ev["max_dist"] or 0):
            db.execute("UPDATE zone_events SET max_dist=? WHERE id=?", (d, ev["id"]))
            db.commit()
    else:
        db.commit()


@router.edited_message(F.location)
async def on_live_update(m: Message):
    if m.location.live_period:
        await track_live(m.from_user.id, m.location.latitude, m.location.longitude)


@router.message(StateFilter(None), F.text == BTN_LIVE)
async def live_help(m: Message):
    await m.answer(LIVE_HELP)


@router.message(StateFilter(None), F.text == BTN_MY)
async def my_attendance(m: Message):
    uid = m.from_user.id
    t = get_teacher(uid)
    if not t or t["status"] != "active":
        return
    sched = teacher_schedule(t) or general_schedule()
    rows = db.execute("SELECT * FROM attendance WHERE user_id=? ORDER BY day DESC LIMIT 10", (uid,)).fetchall()
    lines = [f"🏫 Binongiz: <b>{bname(t['building_id'])}</b>\n",
             f"🗓 <b>Ish jadvalingiz:</b>\n{format_schedule(sched)}\n", "📊 <b>Oxirgi 10 kun:</b>"]
    for r in rows:
        dd = date.fromisoformat(r["day"])
        h = hours_for(uid, dd)
        late = late_minutes(r["check_in"], h[0] if h else None)
        zc = zone_count(uid, r["day"])
        lines.append(f"{dd:%d.%m}: {r['check_in'][:5] if r['check_in'] else '—'} → "
                     f"{r['check_out'][:5] if r['check_out'] else '—'}"
                     + (f" ⏰{late}d" if late else "") + (" ⚠️erta" if r["early_exit"] else "")
                     + (f" 🚶{zc}x" if zc else ""))
    if not rows:
        lines.append("Hali yozuvlar yo'q.")
    await m.answer("\n".join(lines))


# ----------------------------- ADMIN: BEKOR QILISH -----------------------------
@router.message(F.text == BTN_CANCEL)
async def cancel(m: Message, state: FSMContext):
    await state.clear()
    await m.answer("Bekor qilindi.", reply_markup=admin_kb if is_admin(m.from_user.id) else teacher_kb)


# ----------------------------- ADMIN: BINOLAR (asosiy maktab va filiallar) -----------------------------
def buildings_view():
    lines = ["🏫 <b>Binolar</b> (asosiy maktab va filiallar)\n"]
    rows = []
    for b in all_buildings():
        loc = "📍" if b["lat"] is not None else "⚠️ joylashuv yo'q"
        lines.append(f"• <b>{b['name']}</b> — {loc}, radius {b['radius']} m, xodimlar: {building_staff_count(b['id'])}")
        rows.append([(f"🏫 {b['name']}", f"b:{b['id']}")])
    rows.append([("➕ Yangi bino (filial) qo'shish", "bnew")])
    lines.append("\nBinoni tanlang yoki yangisini qo'shing 👇")
    return "\n".join(lines), ikb(rows)


def building_card(bid):
    b = get_building(bid)
    if b["lat"] is not None:
        loc = (f"<code>{b['lat']:.6f}, {b['lon']:.6f}</code>\n"
               f"<a href='https://maps.google.com/?q={b['lat']},{b['lon']}'>Xaritada ko'rish</a>")
    else:
        loc = "⚠️ hali kiritilmagan"
    n = building_staff_count(bid)
    text = f"🏫 <b>{b['name']}</b>\n\n📍 Joylashuv: {loc}\n📏 Radius: {b['radius']} m\n👥 Xodimlar: {n}"
    rows = [[("📍 Joylashuv: avtomatik", f"loc:auto:{bid}")],
            [("✍️ Joylashuv: qo'lda", f"loc:manual:{bid}")],
            [("📏 Radius", f"brad:{bid}"), ("✏️ Nomini o'zgartirish", f"bren:{bid}")]]
    if n == 0 and multi_building():
        rows.append([("🗑 Binoni o'chirish", f"bdel:{bid}")])
    rows.append([("⬅️ Binolar ro'yxati", "blist")])
    return text, ikb(rows)


@router.message(StateFilter(None), F.text == BTN_SCHOOL)
async def school_menu(m: Message):
    if not is_admin(m.from_user.id):
        return
    text, kb = buildings_view()
    await m.answer(text, reply_markup=kb)


@router.callback_query(F.data == "blist")
async def cb_blist(c: CallbackQuery):
    if is_admin(c.from_user.id):
        text, kb = buildings_view()
        await c.message.edit_text(text, reply_markup=kb)
    await c.answer()


@router.callback_query(F.data.startswith("b:"))
async def cb_building(c: CallbackQuery):
    if not is_admin(c.from_user.id):
        return await c.answer()
    bid = int(c.data.split(":")[1])
    if not get_building(bid):
        return await c.answer("Topilmadi", show_alert=True)
    text, kb = building_card(bid)
    await c.message.edit_text(text, reply_markup=kb, disable_web_page_preview=True)
    await c.answer()


@router.callback_query(F.data == "bnew")
async def cb_bnew(c: CallbackQuery, state: FSMContext):
    if not is_admin(c.from_user.id):
        return await c.answer()
    await state.set_state(Adm.bnew)
    await c.message.answer("Yangi bino nomini yozing, masalan: <code>Filial (2-bino)</code>", reply_markup=cancel_kb)
    await c.answer()


@router.message(Adm.bnew, F.text)
async def set_bnew(m: Message, state: FSMContext):
    name = " ".join(m.text.split())[:60]
    if len(name) < 2:
        return await m.answer("Nom juda qisqa.")
    cur = db.execute("INSERT INTO buildings(name,radius) VALUES(?,?)", (name, int(float(get_setting("radius")))))
    db.commit()
    await state.clear()
    await m.answer(f"✅ Bino qo'shildi: <b>{name}</b>\nEndi uning joylashuvini kiriting 👇", reply_markup=admin_kb)
    text, kb = building_card(cur.lastrowid)
    await m.answer(text, reply_markup=kb, disable_web_page_preview=True)


@router.callback_query(F.data.startswith("bren:"))
async def cb_bren(c: CallbackQuery, state: FSMContext):
    if not is_admin(c.from_user.id):
        return await c.answer()
    await state.set_state(Adm.bname)
    await state.update_data(bid=int(c.data.split(":")[1]))
    await c.message.answer("Binoning yangi nomini yozing:", reply_markup=cancel_kb)
    await c.answer()


@router.message(Adm.bname, F.text)
async def set_bname(m: Message, state: FSMContext):
    name = " ".join(m.text.split())[:60]
    if len(name) < 2:
        return await m.answer("Nom juda qisqa.")
    bid = (await state.get_data())["bid"]
    db.execute("UPDATE buildings SET name=? WHERE id=?", (name, bid))
    db.commit()
    await state.clear()
    await m.answer("✅ Nomi o'zgartirildi.", reply_markup=admin_kb)
    text, kb = building_card(bid)
    await m.answer(text, reply_markup=kb, disable_web_page_preview=True)


@router.callback_query(F.data.startswith("brad:"))
async def cb_brad(c: CallbackQuery, state: FSMContext):
    if not is_admin(c.from_user.id):
        return await c.answer()
    await state.set_state(Adm.bradius)
    await state.update_data(bid=int(c.data.split(":")[1]))
    await c.message.answer("Radiusni metrda yozing (10–500), masalan: <code>30</code>", reply_markup=cancel_kb)
    await c.answer()


@router.message(Adm.bradius, F.text)
async def set_bradius(m: Message, state: FSMContext):
    if not m.text.strip().isdigit() or not 10 <= int(m.text) <= 500:
        return await m.answer("10 dan 500 gacha son kiriting.")
    bid = (await state.get_data())["bid"]
    db.execute("UPDATE buildings SET radius=? WHERE id=?", (int(m.text), bid))
    db.commit()
    await state.clear()
    await m.answer(f"✅ Radius: {m.text.strip()} m", reply_markup=admin_kb)
    text, kb = building_card(bid)
    await m.answer(text, reply_markup=kb, disable_web_page_preview=True)


@router.callback_query(F.data.startswith("bdel:"))
async def cb_bdel(c: CallbackQuery):
    if not is_admin(c.from_user.id):
        return await c.answer()
    bid = int(c.data.split(":")[1])
    if building_staff_count(bid) or not multi_building():
        return await c.answer("Bu binoda xodimlar bor yoki u yagona bino — o'chirib bo'lmaydi.", show_alert=True)
    db.execute("DELETE FROM buildings WHERE id=?", (bid,))
    db.commit()
    text, kb = buildings_view()
    await c.message.edit_text(text, reply_markup=kb)
    await c.answer("O'chirildi")


@router.callback_query(F.data.startswith("loc:"))
async def cb_loc(c: CallbackQuery, state: FSMContext):
    if not is_admin(c.from_user.id):
        return await c.answer()
    _, mode, bid = c.data.split(":")
    await state.update_data(bid=int(bid))
    name = bname(int(bid))
    if mode == "auto":
        await state.set_state(Adm.school_loc)
        await c.message.answer(f"🏫 <b>{name}</b>\nBinoning <b>markazida</b> turib, pastdagi tugmani bosing.\n"
                               "<i>Aniqlik uchun GPS yoqilgan bo'lsin va 10–20 soniya kuting.</i>",
                               reply_markup=admin_loc_kb)
    else:
        await state.set_state(Adm.school_manual)
        await c.message.answer(f"🏫 <b>{name}</b>\nKoordinatani yuboring, masalan:\n<code>40.123456, 68.654321</code>\n\n"
                               "Google Maps'da binoni bosib turing → koordinata chiqadi, nusxa olib yuboring.\n"
                               "Google Maps havolasini ham yuborishingiz mumkin.", reply_markup=cancel_kb)
    await c.answer()


async def save_school(m: Message, state: FSMContext, lat, lon):
    bid = (await state.get_data()).get("bid")
    await state.clear()
    if not get_building(bid):
        return await m.answer("Bino topilmadi.", reply_markup=admin_kb)
    db.execute("UPDATE buildings SET lat=?, lon=? WHERE id=?", (lat, lon, bid))
    db.commit()
    await m.answer(f"✅ <b>{bname(bid)}</b> joylashuvi saqlandi:\n<code>{lat:.6f}, {lon:.6f}</code>",
                   reply_markup=admin_kb)
    await m.answer_location(lat, lon)


@router.message(Adm.school_loc, F.location)
async def school_loc_auto(m: Message, state: FSMContext):
    if m.forward_origin or m.venue:
        return await m.answer("Tugma orqali hozirgi joylashuvingizni yuboring.")
    acc = m.location.horizontal_accuracy
    if acc and acc > 25:
        await m.answer(f"⚠️ GPS aniqligi past (±{acc:.0f} m). Kerak bo'lsa qayta yuboring yoki qo'lda kiriting.")
    await save_school(m, state, m.location.latitude, m.location.longitude)


@router.message(Adm.school_manual, F.text)
async def school_loc_manual(m: Message, state: FSMContext):
    coords = parse_coords(m.text)
    if not coords:
        return await m.answer("❗ Format noto'g'ri. Masalan: <code>40.123456, 68.654321</code>")
    await save_school(m, state, *coords)


# ----------------------------- ADMIN: SOZLAMALAR -----------------------------
@router.message(StateFilter(None), F.text == BTN_SETTINGS)
async def settings_menu(m: Message):
    if not is_admin(m.from_user.id):
        return
    await m.answer(f"⚙️ <b>Sozlamalar</b>\n\n"
                   f"⏰ Umumiy ish vaqti: <b>{get_setting('work_start')} – {get_setting('work_end')}</b>\n"
                   f"<i>(shaxsiy jadvali kiritilmagan xodimlar uchun)</i>\n"
                   f"⏳ Kechikish chegarasi: {get_setting('late_grace')} daqiqa\n\n"
                   f"Binolar joylashuvi va radiusi: <b>{BTN_SCHOOL}</b>\n"
                   f"Xodimning shaxsiy jadvali: <b>{BTN_TEACHERS}</b> → xodimni tanlang.",
                   reply_markup=ikb([[("⏰ Umumiy ish vaqtini o'zgartirish", "set:hours")]]))


@router.callback_query(F.data == "set:hours")
async def cb_set(c: CallbackQuery, state: FSMContext):
    if not is_admin(c.from_user.id):
        return await c.answer()
    await state.set_state(Adm.hours)
    await c.message.answer("Umumiy ish vaqtini yozing, masalan: <code>08:00-16:00</code>", reply_markup=cancel_kb)
    await c.answer()


@router.message(Adm.hours, F.text)
async def set_hours(m: Message, state: FSMContext):
    h = parse_hours(m.text)
    if not h:
        return await m.answer("Format: <code>08:00-16:00</code>")
    set_setting("work_start", h[0])
    set_setting("work_end", h[1])
    await state.clear()
    await m.answer(f"✅ Umumiy ish vaqti: {h[0]} – {h[1]}", reply_markup=admin_kb)


# ----------------------------- ADMIN: XODIMLAR -----------------------------
async def show_teachers(m: Message, bid=0, edit=False):
    ts = active_teachers(bid or None)
    pend = [p for p in db.execute("SELECT * FROM teachers WHERE status='pending'").fetchall()
            if not bid or p["building_id"] == bid]
    title = f"🏫 {bname(bid)} — " if bid else ""
    text = f"👥 <b>{title}faol xodimlar: {len(ts)}</b>\n"
    text += "Jadval, bino, keldi-ketdini tahrirlash yoki o'chirish uchun xodimni tanlang 👇" if ts else "Hali xodimlar yo'q."
    if pend:
        text += f"\n\n⏳ Kutilayotgan arizalar: {len(pend)}"
    rows = [[(("🗓 " if t["schedule"] else "👤 ") + t["full_name"], f"t:{t['user_id']}")] for t in ts[:90]]
    nb = len(blocked_teachers(bid))
    if nb:
        rows.append([(f"🚫 Chiqarilganlar ({nb})", f"blk:{bid}")])
    if multi_building():
        rows.append([("⬅️ Binolar bo'yicha", "tsel")])
    kb = ikb(rows) if rows else None
    if edit:
        await m.edit_text(text, reply_markup=kb)
    else:
        await m.answer(text, reply_markup=kb)
        for t in pend:
            await m.answer(f"⏳ <b>{t['full_name']}</b> — {t['phone']}\n🏫 {bname(t['building_id'])}",
                           reply_markup=application_kb(t["user_id"]))


def teacher_select_view():
    rows = [[(f"🏫 {b['name']} ({len(active_teachers(b['id']))})", f"tl:{b['id']}")] for b in all_buildings()]
    rows.append([("👥 Hammasi", "tl:0")])
    return "👥 Qaysi bino xodimlari?", ikb(rows)


def teacher_card(uid):
    t = get_teacher(uid)
    sched = teacher_schedule(t)
    r = get_att(uid, now().date().isoformat())
    today_txt = (f"{r['check_in'][:5] if r['check_in'] else '—'} → {r['check_out'][:5] if r['check_out'] else '—'}"
                 if r else "qayd etilmagan")
    text = (f"👤 <b>{t['full_name']}</b>\n📱 {t['phone']}\n🏫 {bname(t['building_id'])}\n\n"
            f"🗓 <b>Ish jadvali</b> ({'shaxsiy' if sched else 'umumiy'}):\n"
            f"{format_schedule(sched or general_schedule())}\n\n"
            f"📍 Bugun: {today_txt}")
    rows = []
    if t["status"] == "pending":
        text = "⏳ <b>Ariza tasdiq kutmoqda</b>\n\n" + text
        rows.append([("✅ Tasdiqlash", f"approve:{uid}"), ("❌ Rad etish", f"reject:{uid}")])
    rows.append([("🗓 Jadvalni o'zgartirish", f"sched:{uid}")])
    if sched:
        rows.append([("♻️ Umumiy jadvalga qaytarish", f"schedreset:{uid}")])
    if multi_building():
        rows.append([("🏫 Binoni o'zgartirish", f"tb:{uid}")])
    rows += [[("✏️ Keldi-ketdini tahrirlash", f"edatt:{uid}")],
             [("🗑 Tizimdan chiqarish", f"block:{uid}")],
             [("⬅️ Ro'yxatga qaytish", f"tl:{t['building_id'] if multi_building() else 0}")]]
    return text, ikb(rows)


@router.message(StateFilter(None), F.text == BTN_TEACHERS)
async def teachers_menu(m: Message):
    if not is_admin(m.from_user.id):
        return
    if multi_building():
        text, kb = teacher_select_view()
        return await m.answer(text, reply_markup=kb)
    await show_teachers(m)


@router.callback_query(F.data == "tsel")
async def cb_tsel(c: CallbackQuery):
    if is_admin(c.from_user.id):
        text, kb = teacher_select_view()
        await c.message.edit_text(text, reply_markup=kb)
    await c.answer()


@router.callback_query(F.data.startswith("tl:"))
async def cb_tlist(c: CallbackQuery):
    if is_admin(c.from_user.id):
        await show_teachers(c.message, int(c.data.split(":")[1]), edit=True)
    await c.answer()


@router.callback_query(F.data.startswith("t:"))
async def cb_teacher(c: CallbackQuery):
    if not is_admin(c.from_user.id):
        return await c.answer()
    uid = int(c.data.split(":")[1])
    if not get_teacher(uid):
        return await c.answer("Topilmadi", show_alert=True)
    text, kb = teacher_card(uid)
    await c.message.edit_text(text, reply_markup=kb)
    await c.answer()


@router.callback_query(F.data.startswith("tb:"))
async def cb_tb(c: CallbackQuery):
    if not is_admin(c.from_user.id):
        return await c.answer()
    uid = int(c.data.split(":")[1])
    t = get_teacher(uid)
    rows = [[(("✅ " if b["id"] == t["building_id"] else "") + b["name"], f"setb:{uid}:{b['id']}")]
            for b in all_buildings()]
    rows.append([("⬅️ Orqaga", f"t:{uid}")])
    await c.message.edit_text(f"🏫 <b>{t['full_name']}</b> qaysi binoda ishlaydi?", reply_markup=ikb(rows))
    await c.answer()


@router.callback_query(F.data.startswith("setb:"))
async def cb_setb(c: CallbackQuery):
    if not is_admin(c.from_user.id):
        return await c.answer()
    _, uid, bid = c.data.split(":")
    uid, bid = int(uid), int(bid)
    if not get_building(bid):
        return await c.answer("Bino topilmadi", show_alert=True)
    db.execute("UPDATE teachers SET building_id=? WHERE user_id=?", (bid, uid))
    db.commit()
    await safe_send(uid, f"🏫 Admin sizni <b>{bname(bid)}</b> binosiga biriktirdi. "
                         f"Endi kelish-ketish shu bino bo'yicha qayd etiladi.")
    text, kb = teacher_card(uid)
    await c.message.edit_text(text, reply_markup=kb)
    await c.answer("Bino o'zgartirildi")


@router.callback_query(F.data.startswith("schedreset:"))
async def cb_sched_reset(c: CallbackQuery):
    if not is_admin(c.from_user.id):
        return await c.answer()
    uid = int(c.data.split(":")[1])
    db.execute("UPDATE teachers SET schedule=NULL WHERE user_id=?", (uid,))
    db.commit()
    text, kb = teacher_card(uid)
    await c.message.edit_text(text, reply_markup=kb)
    await c.answer("Umumiy jadvalga qaytarildi")


@router.callback_query(F.data.startswith("sched:"))
async def cb_sched(c: CallbackQuery, state: FSMContext):
    if not is_admin(c.from_user.id):
        return await c.answer()
    uid = int(c.data.split(":")[1])
    t = get_teacher(uid)
    await state.set_state(Adm.schedule)
    await state.update_data(uid=uid)
    await c.message.answer(
        f"🗓 <b>{t['full_name']}</b> uchun ish jadvalini yuboring (dars yuklamasiga qarab).\n\n"
        f"Har kun alohida qatorda:\n"
        f"<code>Du 08:00-13:00\nSe 08:00-12:30\nCh -\nPa 13:00-17:00\nJu-Sh 08:00-11:00</code>\n\n"
        f"• <code>-</code> yoki <code>dam</code> — dam olish kuni\n"
        f"• Yozilmagan kun ham dam olish kuni hisoblanadi\n"
        f"• Hamma kun bir xil bo'lsa, faqat vaqtni yozing: <code>08:00-13:00</code>\n"
        f"• Kunlar: Du, Se, Ch, Pa, Ju, Sh, Ya", reply_markup=cancel_kb)
    await c.answer()


@router.message(Adm.schedule, F.text)
async def set_schedule(m: Message, state: FSMContext):
    sched, err = parse_schedule(m.text)
    if err:
        return await m.answer(f"❗ {err}\nQaytadan yuboring yoki {BTN_CANCEL}.")
    uid = (await state.get_data())["uid"]
    db.execute("UPDATE teachers SET schedule=? WHERE user_id=?", (json.dumps(sched), uid))
    db.commit()
    await state.clear()
    t = get_teacher(uid)
    await m.answer(f"✅ <b>{t['full_name']}</b> jadvali saqlandi:\n{format_schedule(sched)}", reply_markup=admin_kb)
    await safe_send(uid, f"🗓 Admin ish jadvalingizni yangiladi:\n{format_schedule(sched)}")


# ----------------------------- ADMIN: KELDI-KETDINI TAHRIRLASH -----------------------------
@router.callback_query(F.data == "edpick")
async def cb_edpick(c: CallbackQuery):
    if not is_admin(c.from_user.id):
        return await c.answer()
    ts = active_teachers()
    if not ts:
        return await c.answer("Xodimlar yo'q", show_alert=True)
    await c.message.answer("✏️ Qaysi xodimning keldi-ketdisini tahrirlaysiz?",
                           reply_markup=ikb([[(who(t), f"edatt:{t['user_id']}")] for t in ts[:95]]))
    await c.answer()


@router.callback_query(F.data.startswith("edatt:"))
async def cb_edatt(c: CallbackQuery, state: FSMContext):
    if not is_admin(c.from_user.id):
        return await c.answer()
    uid = int(c.data.split(":")[1])
    t = get_teacher(uid)
    rows = db.execute("SELECT * FROM attendance WHERE user_id=? ORDER BY day DESC LIMIT 5", (uid,)).fetchall()
    recent = "\n".join(f"{date.fromisoformat(r['day']):%d.%m.%Y}: "
                       f"{r['check_in'][:5] if r['check_in'] else '—'} → {r['check_out'][:5] if r['check_out'] else '—'}"
                       for r in rows) or "yozuvlar yo'q"
    await state.set_state(Adm.edit_att)
    await state.update_data(uid=uid)
    await c.message.answer(
        f"✏️ <b>{t['full_name']}</b> — keldi-ketdini tahrirlash\n\n"
        f"Oxirgi yozuvlar:\n{recent}\n\n"
        f"Yangi qiymatni yuboring:\n"
        f"<code>{now():%d.%m.%Y} 08:05-16:10</code> — kelish va ketish\n"
        f"<code>{now():%d.%m.%Y} 08:05</code> — faqat kelish\n"
        f"<code>{now():%d.%m.%Y} -</code> — shu kungi yozuvni o'chirish\n"
        f"Sana yozilmasa — bugungi kun.", reply_markup=cancel_kb)
    await c.answer()


@router.message(Adm.edit_att, F.text)
async def set_att(m: Message, state: FSMContext):
    parsed = parse_att_edit(m.text)
    if not parsed:
        return await m.answer("❗ Format noto'g'ri (kelajak sana ham mumkin emas).\n"
                              f"Masalan: <code>{now():%d.%m.%Y} 08:05-16:10</code>")
    uid = (await state.get_data())["uid"]
    d, cin, cout = parsed
    day = d.isoformat()
    t = get_teacher(uid)
    await state.clear()
    if cin == "delete":
        db.execute("DELETE FROM attendance WHERE user_id=? AND day=?", (uid, day))
        db.execute("DELETE FROM zone_events WHERE user_id=? AND day=?", (uid, day))
        db.commit()
        await m.answer(f"🗑 {t['full_name']} — {d:%d.%m.%Y} yozuvi o'chirildi.", reply_markup=admin_kb)
        return await safe_send(uid, f"ℹ️ Admin {d:%d.%m.%Y} kungi davomat yozuvingizni o'chirdi.")
    h = hours_for(uid, d)
    early = 1 if cout and h and hm_to_minutes(cout) < hm_to_minutes(h[1]) else 0
    db.execute("INSERT INTO attendance(user_id,day,check_in,check_out,early_exit,edited) VALUES(?,?,?,?,?,1) "
               "ON CONFLICT(user_id,day) DO UPDATE SET check_in=excluded.check_in, check_out=excluded.check_out, "
               "early_exit=excluded.early_exit, edited=1",
               (uid, day, f"{cin}:00", f"{cout}:00" if cout else None, early))
    db.commit()
    txt = f"{d:%d.%m.%Y}: {cin} → {cout or '—'}"
    await m.answer(f"✅ {t['full_name']} — tahrirlandi\n{txt}", reply_markup=admin_kb)
    await safe_send(uid, f"✏️ Admin davomatingizni tahrirladi:\n{txt}")


# ----------------------------- ADMIN: HISOBOTLAR -----------------------------
@router.message(StateFilter(None), F.text == BTN_TODAY)
async def today_report(m: Message):
    if not is_admin(m.from_user.id):
        return
    n = now()
    day = n.date().isoformat()
    tot = {"came": 0, "late": 0, "absent": 0, "off": 0, "left": 0}
    blocks = []
    for b in all_buildings():
        ts = active_teachers(b["id"])
        if not ts:
            continue
        cnt = {"came": 0, "absent": 0}
        lines = []
        for t in ts:
            uid = t["user_id"]
            h = hours_for(uid, n.date())
            r = get_att(uid, day)
            if not r:
                if h:
                    cnt["absent"] += 1
                    tot["absent"] += 1
                    lines.append(f"❌ {t['full_name']} ({fmt_hours(h)}) — kelmadi")
                else:
                    tot["off"] += 1
                    lines.append(f"💤 {t['full_name']} — dam olish kuni")
                continue
            cnt["came"] += 1
            tot["came"] += 1
            late = late_minutes(r["check_in"], h[0] if h else None)
            tot["late"] += 1 if late else 0
            zc = zone_count(uid, day)
            tot["left"] += 1 if zc else 0
            outside = open_zone_event(uid, day) is not None
            icon = "🔴" if outside else ("⏰" if late else "🟢")
            out = r["check_out"][:5] if r["check_out"] else ("hududdan tashqarida" if outside else "ishda")
            lines.append(f"{icon} {t['full_name']}: {r['check_in'][:5]} → {out}"
                         + (f" (kech. {late} daq)" if late else "") + (" ⚠️erta" if r["early_exit"] else "")
                         + (f" 🚶{zc}x" if zc else "") + (" 📡" if r["live"] else "")
                         + (" ✏️" if r["edited"] == 1 else "") + (" 🤖" if r["edited"] == 2 else ""))
        blocks.append(f"\n🏫 <b>{b['name']}</b> — keldi {cnt['came']}, kelmadi {cnt['absent']}\n" + "\n".join(lines))
    head = (f"📋 <b>Bugungi davomat — {n:%d.%m.%Y}</b>\n"
            f"✅ Kelgan: {tot['came']}  •  ⏰ Kechikkan: {tot['late']}  •  ❌ Kelmagan: {tot['absent']}\n"
            f"🚶 Hududdan chiqqan: {tot['left']}  •  💤 Dam olishda: {tot['off']}\n")
    legend = "\n\n<i>🚶 hududdan chiqish • 📡 jonli kuzatuv • ✏️ admin tahriri • 🤖 avtomatik chiqish</i>"
    parts = split_text(head + "\n".join(blocks or ["\nXodimlar yo'q."]) + legend)
    for i, part in enumerate(parts):
        kb = ikb([[("✏️ Keldi-ketdini tahrirlash", "edpick")]]) if i == len(parts) - 1 else None
        await m.answer(part, reply_markup=kb)


@router.message(StateFilter(None), F.text == BTN_EXCEL)
async def excel_menu(m: Message):
    if not is_admin(m.from_user.id):
        return
    await m.answer("📅 Hisobot davrini tanlang:", reply_markup=ikb([
        [("Bugun", "rep:today"), ("Bu hafta", "rep:week")],
        [("Bu oy", "rep:month"), ("O'tgan oy", "rep:prev")],
        [("✍️ Boshqa davr", "rep:custom")]]))


@router.callback_query(F.data.startswith("rep:"))
async def cb_report(c: CallbackQuery, state: FSMContext):
    if not is_admin(c.from_user.id):
        return await c.answer()
    today = now().date()
    kind = c.data.split(":")[1]
    if kind == "custom":
        await state.set_state(Adm.period)
        await c.message.answer("Davrni yozing: <code>01.12.2026-07.12.2026</code>", reply_markup=cancel_kb)
        return await c.answer()
    if kind == "today":
        d1 = d2 = today
    elif kind == "week":
        d1, d2 = today - timedelta(days=today.weekday()), today
    elif kind == "month":
        d1, d2 = today.replace(day=1), today
    else:
        d2 = today.replace(day=1) - timedelta(days=1)
        d1 = d2.replace(day=1)
    await c.answer("Tayyorlanmoqda...")
    await send_excel(c.message, d1, d2)


@router.message(Adm.period, F.text)
async def custom_period(m: Message, state: FSMContext):
    found = re.findall(r"(\d{1,2})\.(\d{1,2})\.(\d{4})", m.text)
    try:
        assert len(found) >= 2
        d1, d2 = [date(int(y), int(mo), int(d)) for d, mo, y in found[:2]]
        assert d1 <= d2
    except Exception:
        return await m.answer("Format: <code>01.12.2026-07.12.2026</code>")
    await state.clear()
    await m.answer("Tayyorlanmoqda...", reply_markup=admin_kb)
    await send_excel(m, d1, d2)


def build_excel(d1: date, d2: date) -> bytes:
    today = now().date()
    bnames = {b["id"]: b["name"] for b in all_buildings()}
    teachers = db.execute("SELECT * FROM teachers WHERE status IN ('active','blocked') "
                          "ORDER BY building_id, full_name").fetchall()
    recs = {(r["user_id"], r["day"]): r for r in db.execute(
        "SELECT * FROM attendance WHERE day BETWEEN ? AND ?", (d1.isoformat(), d2.isoformat()))}
    zones = db.execute("SELECT z.*, t.full_name, t.building_id FROM zone_events z JOIN teachers t ON t.user_id=z.user_id "
                       "WHERE z.day BETWEEN ? AND ? ORDER BY z.day, t.building_id, t.full_name, z.left_at",
                       (d1.isoformat(), d2.isoformat())).fetchall()
    zstat = {}
    for z in zones:
        mins = (hm_to_minutes(z["back_at"]) - hm_to_minutes(z["left_at"])) if z["back_at"] else 0
        s = zstat.setdefault((z["user_id"], z["day"]), [0, 0])
        s[0] += 1
        s[1] += max(0, mins)
    days = [d1 + timedelta(i) for i in range((d2 - d1).days + 1)]

    wb = Workbook()
    ws = wb.active
    ws.title = "Batafsil"
    head_font, head_fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="2F5597")
    red, yellow, green = (PatternFill("solid", fgColor=c) for c in ("F8CBAD", "FFE699", "C6EFCE"))
    ws.append(["Sana", "Bino", "F.I.Sh", "Jadval", "Kelgan", "Ketgan", "Ishlagan (soat:daq)", "Kechikish (daq)",
               "Hududdan chiqish (marta)", "Tashqarida (daq)", "Jonli kuzatuv", "Holat"])
    summary = {}
    for day in days:
        for t in teachers:
            uid = t["user_id"]
            r = recs.get((uid, day.isoformat()))
            if t["status"] != "active" and not r:
                continue
            bn = bnames.get(t["building_id"], "—")
            h = hours_for(uid, day)
            zs = zstat.get((uid, day.isoformat()), [0, 0])
            s = summary.setdefault((t["building_id"] or 0, bn, t["full_name"]), [0, 0, 0, 0, 0, 0])
            if r and r["check_in"]:
                late = late_minutes(r["check_in"], h[0] if h else None)
                status = ("Kechikdi" if late else "Keldi") + ("; erta ketdi" if r["early_exit"] else "") \
                    + ("" if r["check_out"] else "; chiqish qayd etilmagan") \
                    + ("; admin tahriri" if r["edited"] == 1 else "") + ("; avtomatik chiqish" if r["edited"] == 2 else "")
                ws.append([day.strftime("%d.%m.%Y"), bn, t["full_name"], fmt_hours(h), r["check_in"][:5],
                           r["check_out"][:5] if r["check_out"] else "", worked(r["check_in"], r["check_out"]),
                           late or "", zs[0] or "", zs[1] or "", "Ha" if r["live"] else "Yo'q", status])
                s[0] += 1
                s[2] += 1 if late else 0
                s[3] += r["early_exit"]
                s[5] += zs[0]
                if r["check_out"]:
                    s[4] += max(0, hm_to_minutes(r["check_out"]) - hm_to_minutes(r["check_in"]))
                ws.cell(ws.max_row, 12).fill = yellow if (late or r["early_exit"] or zs[0]) else green
            elif h and day <= today:
                ws.append([day.strftime("%d.%m.%Y"), bn, t["full_name"], fmt_hours(h),
                           "", "", "", "", "", "", "", "Kelmadi"])
                ws.cell(ws.max_row, 12).fill = red
                s[1] += 1

    ws2 = wb.create_sheet("Umumiy")
    ws2.append([f"Davr: {d1:%d.%m.%Y} – {d2:%d.%m.%Y}"])
    ws2.append(["Bino", "F.I.Sh", "Kelgan kunlar", "Kelmagan kunlar", "Kechikishlar", "Erta ketishlar",
                "Hududdan chiqishlar", "Jami ishlagan (soat)"])
    for (_, bn, name), s in sorted(summary.items()):
        ws2.append([bn, name, s[0], s[1], s[2], s[3], s[5], round(s[4] / 60, 1)])

    ws3 = wb.create_sheet("Hududdan chiqishlar")
    ws3.append(["Sana", "Bino", "F.I.Sh", "Chiqdi", "Qaytdi", "Tashqarida (daq)", "Eng uzoq masofa (m)"])
    for z in zones:
        mins = (hm_to_minutes(z["back_at"]) - hm_to_minutes(z["left_at"])) if z["back_at"] else ""
        ws3.append([date.fromisoformat(z["day"]).strftime("%d.%m.%Y"), bnames.get(z["building_id"], "—"),
                    z["full_name"], z["left_at"][:5], z["back_at"][:5] if z["back_at"] else "qaytmagan",
                    mins, round(z["max_dist"] or 0)])

    for sheet, hrow in ((ws, 1), (ws2, 2), (ws3, 1)):
        for cell in sheet[hrow]:
            cell.font, cell.fill = head_font, head_fill
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for col in sheet.columns:
            width = max(len(str(c.value or "")) for c in col[hrow - 1:])
            sheet.column_dimensions[col[0].column_letter].width = min(max(12, width + 2), 45)
        sheet.freeze_panes = sheet.cell(hrow + 1, 1)
    ws2["A1"].font = Font(bold=True)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


async def send_excel(m: Message, d1: date, d2: date):
    data = build_excel(d1, d2)
    name = f"davomat_{d1:%d.%m.%Y}-{d2:%d.%m.%Y}.xlsx"
    await m.answer_document(BufferedInputFile(data, filename=name),
                            caption=f"📅 Davomat hisoboti: {d1:%d.%m.%Y} – {d2:%d.%m.%Y}")


# ----------------------------- ESLATMA: CHIQISHNI UNUTGANLAR -----------------------------
async def reminder_loop():
    """Har bir xodimning o'z ish vaqti tugagach 15 daqiqa o'tib, chiqishni qayd etmaganlarga eslatma."""
    reminded = set()
    while True:
        try:
            n = now()
            day = n.date().isoformat()
            reminded = {x for x in reminded if x[1] == day}
            rows = db.execute("SELECT a.user_id FROM attendance a JOIN teachers t ON t.user_id=a.user_id "
                              "WHERE a.day=? AND a.check_out IS NULL AND t.status='active'", (day,)).fetchall()
            for r in rows:
                uid = r["user_id"]
                h = hours_for(uid, n.date())
                if not h or (uid, day) in reminded:
                    continue
                if now_minutes() >= hm_to_minutes(h[1]) + 15:
                    reminded.add((uid, day))
                    await safe_send(uid, f"🔔 Ish vaqtingiz ({h[1]}) tugadi. Binodan chiqishda "
                                         f"<b>{BTN_LOC}</b> tugmasini bosib, chiqishni tasdiqlang.",
                                    reply_markup=teacher_kb)
        except Exception as e:
            log.warning("Eslatma xatosi: %s", e)
        await asyncio.sleep(60)


@router.message(StateFilter(None))
async def fallback(m: Message):
    if is_admin(m.from_user.id):
        await m.answer("Menyudan tanlang 👇", reply_markup=admin_kb)
    elif (t := get_teacher(m.from_user.id)) and t["status"] == "active":
        await m.answer(f"Kirish/chiqish uchun <b>{BTN_LOC}</b> tugmasini bosing 👇", reply_markup=teacher_kb)
    else:
        await m.answer("Boshlash uchun /start ni bosing.")


async def main():
    global bot
    if not BOT_TOKEN or not ADMIN_IDS:
        raise SystemExit("❗ BOT_TOKEN va ADMIN_IDS ni to'ldiring (.env yoki Railway Variables).")
    bot = Bot(BOT_TOKEN, default=DefaultBotProperties(parse_mode="HTML"))
    dp = Dispatcher()
    dp.include_router(router)
    asyncio.create_task(reminder_loop())
    log.info("Bot ishga tushdi")
    await dp.start_polling(bot, allowed_updates=dp.resolve_used_update_types())


if __name__ == "__main__":
    asyncio.run(main())
