"""
O'qituvchilar davomati Telegram boti (geo joylashuv asosida).

- O'qituvchi tugma orqali joylashuv yuboradi -> bot maktab binosigacha masofani hisoblaydi.
- Radius ichida (standart 30 m): 🟢 "Siz bino ichidasiz" + tasdiqlash tugmasi.
- Radiusdan tashqarida: 🔴 "Siz bino ichida emassiz".
- Admin: bino joylashuvi (avtomatik yoki qo'lda), radius, ish vaqti, bugungi hisobot, Excel hisobot.
"""
import asyncio
import io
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
                           ReplyKeyboardMarkup)
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

# ----------------------------- SOZLAMALAR -----------------------------
load_dotenv()
BOT_TOKEN = os.getenv("BOT_TOKEN", "")
ADMIN_IDS = {int(x) for x in os.getenv("ADMIN_IDS", "").replace(" ", "").split(",") if x}
DB_PATH = os.getenv("DB_PATH", "davomat.db")
TZ = ZoneInfo(os.getenv("TZ_NAME", "Asia/Tashkent"))
CONFIRM_TIMEOUT = 120          # joylashuvdan keyin tasdiqlash uchun soniya
NOTIFY_ADMINS = os.getenv("NOTIFY_ADMINS", "0") == "1"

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
""")
db.commit()


def get_setting(key):
    row = db.execute("SELECT value FROM settings WHERE key=?", (key,)).fetchone()
    return row["value"] if row else DEFAULTS.get(key)


def set_setting(key, value):
    db.execute("INSERT INTO settings(key,value) VALUES(?,?) "
               "ON CONFLICT(key) DO UPDATE SET value=excluded.value", (key, str(value)))
    db.commit()


def get_school():
    lat, lon = get_setting("school_lat"), get_setting("school_lon")
    return (float(lat), float(lon)) if lat and lon else None


def get_teacher(uid):
    return db.execute("SELECT * FROM teachers WHERE user_id=?", (uid,)).fetchone()


def active_teachers():
    return db.execute("SELECT * FROM teachers WHERE status='active' ORDER BY full_name").fetchall()


def get_att(uid, day):
    return db.execute("SELECT * FROM attendance WHERE user_id=? AND day=?", (uid, day)).fetchone()


# ----------------------------- YORDAMCHI FUNKSIYALAR -----------------------------
def now():
    return datetime.now(TZ)


def hm_to_minutes(hm):
    h, m = hm.split(":")[:2]
    return int(h) * 60 + int(m)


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
    m = re.search(r"(\d{1,2}):(\d{2})\s*[-–—]\s*(\d{1,2}):(\d{2})", text or "")
    if not m:
        return None
    h1, m1, h2, m2 = map(int, m.groups())
    if not (0 <= h1 < 24 and 0 <= h2 < 24 and m1 < 60 and m2 < 60) or h1 * 60 + m1 >= h2 * 60 + m2:
        return None
    return f"{h1:02d}:{m1:02d}", f"{h2:02d}:{m2:02d}"


def late_minutes(check_in):
    """Kechikkan daqiqalar (ruxsat etilgan vaqtdan oshsa), aks holda 0."""
    diff = hm_to_minutes(check_in) - hm_to_minutes(get_setting("work_start"))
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


# ----------------------------- KLAVIATURALAR -----------------------------
BTN_LOC = "📍 Joylashuvni yuborish"
BTN_MY = "📊 Mening davomatim"
BTN_TODAY = "📋 Bugungi hisobot"
BTN_EXCEL = "📅 Excel hisobot"
BTN_SCHOOL = "🏫 Bino joylashuvi"
BTN_SETTINGS = "⚙️ Sozlamalar"
BTN_TEACHERS = "👥 O'qituvchilar"
BTN_CANCEL = "❌ Bekor qilish"

teacher_kb = ReplyKeyboardMarkup(resize_keyboard=True, keyboard=[
    [KeyboardButton(text=BTN_LOC, request_location=True)],
    [KeyboardButton(text=BTN_MY)],
])
admin_kb = ReplyKeyboardMarkup(resize_keyboard=True, keyboard=[
    [KeyboardButton(text=BTN_TODAY), KeyboardButton(text=BTN_EXCEL)],
    [KeyboardButton(text=BTN_SCHOOL), KeyboardButton(text=BTN_SETTINGS)],
    [KeyboardButton(text=BTN_TEACHERS)],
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


class Adm(StatesGroup):
    school_loc = State()
    school_manual = State()
    radius = State()
    hours = State()
    period = State()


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


# ----------------------------- START VA RO'YXATDAN O'TISH -----------------------------
@router.message(CommandStart())
async def cmd_start(m: Message, state: FSMContext):
    await state.clear()
    uid = m.from_user.id
    if is_admin(uid):
        school = get_school()
        warn = "" if school else "\n\n⚠️ Avval <b>🏫 Bino joylashuvi</b> ni kiriting."
        return await m.answer(f"👋 Admin paneli.{warn}", reply_markup=admin_kb)
    t = get_teacher(uid)
    if t and t["status"] == "active":
        return await m.answer(f"👋 Assalomu alaykum, {t['full_name']}!\n"
                              f"Maktabga kelganda va ketishda <b>{BTN_LOC}</b> tugmasini bosing.",
                              reply_markup=teacher_kb)
    if t and t["status"] == "pending":
        return await m.answer("⏳ Arizangiz admin tasdig'ini kutmoqda.")
    if t and t["status"] == "blocked":
        return await m.answer("⛔ Siz tizimdan chiqarilgansiz. Admin bilan bog'laning.")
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


@router.message(Reg.phone, F.contact)
async def reg_phone(m: Message, state: FSMContext):
    if m.contact.user_id != m.from_user.id:
        return await m.answer("Faqat o'z raqamingizni tugma orqali yuboring.")
    data = await state.get_data()
    await state.clear()
    uid = m.from_user.id
    db.execute("INSERT OR REPLACE INTO teachers(user_id,full_name,phone,status,created_at) VALUES(?,?,?,?,?)",
               (uid, data["name"], m.contact.phone_number, "pending", now().isoformat()))
    db.commit()
    await m.answer("✅ Ariza yuborildi. Admin tasdiqlagach xabar olasiz.",
                   reply_markup=ReplyKeyboardMarkup(keyboard=[[KeyboardButton(text="/start")]], resize_keyboard=True))
    await notify_admins(f"🆕 Yangi o'qituvchi arizasi:\n<b>{data['name']}</b>\n📱 {m.contact.phone_number}",
                        ikb([[("✅ Tasdiqlash", f"approve:{uid}"), ("❌ Rad etish", f"reject:{uid}")]]))


@router.message(Reg.phone)
async def reg_phone_wrong(m: Message):
    await m.answer("Iltimos, pastdagi <b>📱 Telefon raqamni yuborish</b> tugmasini bosing.", reply_markup=contact_kb)


@router.callback_query(F.data.startswith(("approve:", "reject:", "block:")))
async def cb_teacher_status(c: CallbackQuery):
    if not is_admin(c.from_user.id):
        return await c.answer("Ruxsat yo'q", show_alert=True)
    action, uid = c.data.split(":")
    uid = int(uid)
    t = get_teacher(uid)
    if not t:
        return await c.answer("Topilmadi", show_alert=True)
    status = {"approve": "active", "reject": "blocked", "block": "blocked"}[action]
    db.execute("UPDATE teachers SET status=? WHERE user_id=?", (status, uid))
    db.commit()
    if action == "approve":
        await c.message.edit_text(f"✅ Tasdiqlandi: <b>{t['full_name']}</b>")
        try:
            await bot.send_message(uid, "🎉 Siz tasdiqlandingiz! Maktabga kelganda va ketishda "
                                        f"<b>{BTN_LOC}</b> tugmasini bosing.", reply_markup=teacher_kb)
        except Exception:
            pass
    elif action == "reject":
        await c.message.edit_text(f"❌ Rad etildi: <b>{t['full_name']}</b>")
    else:
        await c.answer(f"{t['full_name']} tizimdan chiqarildi", show_alert=True)
        await show_teachers(c.message, edit=True)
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
    school = get_school()
    if not school:
        return await m.answer("⚠️ Maktab binosi joylashuvi hali admin tomonidan kiritilmagan.")

    d = distance_m(m.location.latitude, m.location.longitude, *school)
    radius = float(get_setting("radius"))
    n = now()
    rec = get_att(uid, n.date().isoformat())

    if rec and rec["check_out"]:
        return await m.answer(f"ℹ️ Bugungi davomat yakunlangan.\n"
                              f"Kirish: {rec['check_in'][:5]}  •  Chiqish: {rec['check_out'][:5]}")
    action = "out" if rec and rec["check_in"] else "in"

    if d > radius:
        return await m.answer(f"🔴 <b>Siz bino ichida emassiz!</b>\n\n"
                              f"📏 Maktabgacha masofa: <b>{d:.0f} m</b> (ruxsat: {radius:.0f} m)\n"
                              f"Bino ichiga kirib, qaytadan joylashuv yuboring.\n\n"
                              f"<i>Maslahat: telefonda GPS yoqilganini tekshiring.</i>")

    PENDING[uid] = {"action": action, "dist": d, "ts": time.time()}
    head = f"🟢 <b>Siz bino ichidasiz</b>\n📏 Masofa: {d:.0f} m\n🕐 Vaqt: {n:%H:%M}\n\n"
    if action == "in":
        await m.answer(head + "Kirishni tasdiqlang 👇", reply_markup=ikb([[("✅ Kirishni tasdiqlash", "confirm:in")]]))
    else:
        end = get_setting("work_end")
        if n.hour * 60 + n.minute < hm_to_minutes(end):
            await m.answer(head + f"⚠️ Ish vaqti hali tugamagan (tugash: {end}).\n"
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

    if action == "in":
        if rec and rec["check_in"]:
            await c.message.edit_text(f"ℹ️ Kirish allaqachon qayd etilgan: {rec['check_in'][:5]}")
            return await c.answer()
        db.execute("INSERT INTO attendance(user_id,day,check_in,in_dist) VALUES(?,?,?,?)", (uid, day, hms, p["dist"]))
        db.commit()
        late = late_minutes(hms)
        extra = f"\n⏰ Kechikish: <b>{late} daqiqa</b>" if late else "\n👍 O'z vaqtida"
        await c.message.edit_text(f"✅ <b>Kirish tasdiqlandi</b>\n🕐 {n:%H:%M}  •  📏 {p['dist']:.0f} m{extra}")
        if NOTIFY_ADMINS:
            await notify_admins(f"🟢 {t['full_name']} keldi — {n:%H:%M}" + (f" (⏰ {late} daq kechikdi)" if late else ""))
    else:
        if not rec or not rec["check_in"] or rec["check_out"]:
            await c.message.edit_text("ℹ️ Chiqishni qayd etib bo'lmadi. Joylashuvni qayta yuboring.")
            return await c.answer()
        early = 1 if n.hour * 60 + n.minute < hm_to_minutes(get_setting("work_end")) else 0
        db.execute("UPDATE attendance SET check_out=?, out_dist=?, early_exit=? WHERE id=?",
                   (hms, p["dist"], early, rec["id"]))
        db.commit()
        await c.message.edit_text(f"✅ <b>Chiqish tasdiqlandi</b>\n🕐 {n:%H:%M}  •  "
                                  f"Ishlagan vaqt: {worked(rec['check_in'], hms)}"
                                  + ("\n⚠️ Erta ketish sifatida belgilandi" if early else "\nXayr, yaxshi dam oling! 👋"))
        if NOTIFY_ADMINS:
            await notify_admins(f"🚪 {t['full_name']} ketdi — {n:%H:%M}" + (" (⚠️ erta)" if early else ""))
    await c.answer("Tasdiqlandi ✅")


@router.message(StateFilter(None), F.text == BTN_MY)
async def my_attendance(m: Message):
    t = get_teacher(m.from_user.id)
    if not t or t["status"] != "active":
        return
    rows = db.execute("SELECT * FROM attendance WHERE user_id=? ORDER BY day DESC LIMIT 10", (m.from_user.id,)).fetchall()
    if not rows:
        return await m.answer("Hali davomat yozuvlari yo'q.")
    lines = ["📊 <b>Oxirgi 10 kun:</b>\n"]
    for r in rows:
        d = datetime.fromisoformat(r["day"]).strftime("%d.%m")
        late = late_minutes(r["check_in"])
        lines.append(f"{d}: {r['check_in'][:5]} → {r['check_out'][:5] if r['check_out'] else '—'}"
                     + (f" ⏰{late}d" if late else "") + (" ⚠️erta" if r["early_exit"] else ""))
    await m.answer("\n".join(lines))


# ----------------------------- ADMIN: BEKOR QILISH -----------------------------
@router.message(F.text == BTN_CANCEL)
async def cancel(m: Message, state: FSMContext):
    await state.clear()
    await m.answer("Bekor qilindi.", reply_markup=admin_kb if is_admin(m.from_user.id) else teacher_kb)


# ----------------------------- ADMIN: BINO JOYLASHUVI -----------------------------
@router.message(StateFilter(None), F.text == BTN_SCHOOL)
async def school_menu(m: Message):
    if not is_admin(m.from_user.id):
        return
    s = get_school()
    cur = (f"Joriy: <code>{s[0]:.6f}, {s[1]:.6f}</code>\n"
           f"<a href='https://maps.google.com/?q={s[0]},{s[1]}'>Xaritada ko'rish</a>") if s else "Hali kiritilmagan."
    await m.answer(f"🏫 <b>Maktab binosi joylashuvi</b>\n{cur}\n\nQanday kiritasiz?",
                   reply_markup=ikb([[("📍 Avtomatik (hozirgi joylashuvim)", "loc:auto")],
                                     [("✍️ Qo'lda kiritish (koordinata)", "loc:manual")]]),
                   disable_web_page_preview=True)


@router.callback_query(F.data.startswith("loc:"))
async def cb_loc(c: CallbackQuery, state: FSMContext):
    if not is_admin(c.from_user.id):
        return await c.answer()
    if c.data == "loc:auto":
        await state.set_state(Adm.school_loc)
        await c.message.answer("Maktab binosi <b>markazida</b> turib, pastdagi tugmani bosing.\n"
                               "<i>Aniqlik uchun GPS yoqilgan bo'lsin va ochiq joyda 10–20 soniya kuting.</i>",
                               reply_markup=admin_loc_kb)
    else:
        await state.set_state(Adm.school_manual)
        await c.message.answer("Koordinatani yuboring, masalan:\n<code>40.123456, 68.654321</code>\n\n"
                               "Google Maps'da binoni bosib turing → koordinata chiqadi, nusxa olib yuboring.\n"
                               "Google Maps havolasini ham yuborishingiz mumkin.", reply_markup=cancel_kb)
    await c.answer()


async def save_school(m: Message, state: FSMContext, lat, lon):
    set_setting("school_lat", lat)
    set_setting("school_lon", lon)
    await state.clear()
    await m.answer(f"✅ Bino joylashuvi saqlandi:\n<code>{lat:.6f}, {lon:.6f}</code>\n"
                   f"Radius: {get_setting('radius')} m", reply_markup=admin_kb)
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
                   f"📏 Radius: <b>{get_setting('radius')} m</b>\n"
                   f"⏰ Ish vaqti: <b>{get_setting('work_start')} – {get_setting('work_end')}</b>\n"
                   f"⏳ Kechikish chegarasi: {get_setting('late_grace')} daqiqa",
                   reply_markup=ikb([[("📏 Radiusni o'zgartirish", "set:radius")],
                                     [("⏰ Ish vaqtini o'zgartirish", "set:hours")]]))


@router.callback_query(F.data.startswith("set:"))
async def cb_set(c: CallbackQuery, state: FSMContext):
    if not is_admin(c.from_user.id):
        return await c.answer()
    if c.data == "set:radius":
        await state.set_state(Adm.radius)
        await c.message.answer("Yangi radiusni metrda yozing (10–500), masalan: <code>30</code>", reply_markup=cancel_kb)
    else:
        await state.set_state(Adm.hours)
        await c.message.answer("Ish vaqtini yozing, masalan: <code>08:00-16:00</code>", reply_markup=cancel_kb)
    await c.answer()


@router.message(Adm.radius, F.text)
async def set_radius(m: Message, state: FSMContext):
    if not m.text.strip().isdigit() or not 10 <= int(m.text) <= 500:
        return await m.answer("10 dan 500 gacha son kiriting.")
    set_setting("radius", int(m.text))
    await state.clear()
    await m.answer(f"✅ Radius: {m.text.strip()} m", reply_markup=admin_kb)


@router.message(Adm.hours, F.text)
async def set_hours(m: Message, state: FSMContext):
    h = parse_hours(m.text)
    if not h:
        return await m.answer("Format: <code>08:00-16:00</code>")
    set_setting("work_start", h[0])
    set_setting("work_end", h[1])
    await state.clear()
    await m.answer(f"✅ Ish vaqti: {h[0]} – {h[1]}", reply_markup=admin_kb)


# ----------------------------- ADMIN: O'QITUVCHILAR -----------------------------
async def show_teachers(m: Message, edit=False):
    ts = active_teachers()
    pend = db.execute("SELECT * FROM teachers WHERE status='pending'").fetchall()
    text = f"👥 <b>Faol o'qituvchilar: {len(ts)}</b>\n" + "\n".join(
        f"{i}. {t['full_name']} — {t['phone']}" for i, t in enumerate(ts, 1))
    if pend:
        text += f"\n\n⏳ Kutilayotgan arizalar: {len(pend)}"
    text += "\n\n<i>Tizimdan chiqarish uchun pastdagi tugmani bosing:</i>" if ts else ""
    kb = ikb([[(f"🗑 {t['full_name']}", f"block:{t['user_id']}")] for t in ts[:90]]) if ts else None
    if edit:
        await m.edit_text(text, reply_markup=kb)
    else:
        await m.answer(text, reply_markup=kb)
    for t in pend:
        await m.answer(f"⏳ <b>{t['full_name']}</b> — {t['phone']}",
                       reply_markup=ikb([[("✅ Tasdiqlash", f"approve:{t['user_id']}"),
                                          ("❌ Rad etish", f"reject:{t['user_id']}")]]))


@router.message(StateFilter(None), F.text == BTN_TEACHERS)
async def teachers_menu(m: Message):
    if is_admin(m.from_user.id):
        await show_teachers(m)


# ----------------------------- ADMIN: HISOBOTLAR -----------------------------
@router.message(StateFilter(None), F.text == BTN_TODAY)
async def today_report(m: Message):
    if not is_admin(m.from_user.id):
        return
    n = now()
    day = n.date().isoformat()
    came, late_c, absent, lines = 0, 0, 0, []
    for t in active_teachers():
        r = get_att(t["user_id"], day)
        if not r:
            absent += 1
            lines.append(f"❌ {t['full_name']} — kelmadi")
            continue
        came += 1
        late = late_minutes(r["check_in"])
        late_c += 1 if late else 0
        icon = "⏰" if late else "🟢"
        out = r["check_out"][:5] if r["check_out"] else "bino ichida"
        lines.append(f"{icon} {t['full_name']}: {r['check_in'][:5]} → {out}"
                     + (f" (kech. {late} daq)" if late else "") + (" ⚠️erta" if r["early_exit"] else ""))
    head = (f"📋 <b>Bugungi davomat — {n:%d.%m.%Y}</b>\n"
            f"Ish vaqti: {get_setting('work_start')}–{get_setting('work_end')}\n"
            f"✅ Kelgan: {came}  •  ⏰ Kechikkan: {late_c}  •  ❌ Kelmagan: {absent}\n\n")
    for part in split_text(head + "\n".join(lines or ["O'qituvchilar yo'q."])):
        await m.answer(part)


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
        d1, d2 = [date(int(y), int(mo), int(d)) for d, mo, y in found[:2]]
        assert len(found) >= 2 and d1 <= d2
    except Exception:
        return await m.answer("Format: <code>01.12.2026-07.12.2026</code>")
    await state.clear()
    await m.answer("Tayyorlanmoqda...", reply_markup=admin_kb)
    await send_excel(m, d1, d2)


def build_excel(d1: date, d2: date) -> bytes:
    today = now().date()
    teachers = db.execute("SELECT * FROM teachers WHERE status IN ('active','blocked') ORDER BY full_name").fetchall()
    recs = {(r["user_id"], r["day"]): r for r in db.execute(
        "SELECT * FROM attendance WHERE day BETWEEN ? AND ?", (d1.isoformat(), d2.isoformat()))}
    wdays = work_days()
    days = [d1 + timedelta(i) for i in range((d2 - d1).days + 1)]

    wb = Workbook()
    ws = wb.active
    ws.title = "Batafsil"
    head_font, head_fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="2F5597")
    red, yellow, green = (PatternFill("solid", fgColor=c) for c in ("F8CBAD", "FFE699", "C6EFCE"))
    ws.append(["Sana", "F.I.Sh", "Kelgan", "Ketgan", "Ishlagan (soat:daq)", "Kechikish (daq)", "Holat"])
    summary = {}
    for day in days:
        for t in teachers:
            r = recs.get((t["user_id"], day.isoformat()))
            if t["status"] != "active" and not r:
                continue
            s = summary.setdefault(t["full_name"], [0, 0, 0, 0, 0])  # kelgan, kelmagan, kech, erta, daqiqa
            if r:
                late = late_minutes(r["check_in"])
                status = ("Kechikdi" if late else "Keldi") + ("; erta ketdi" if r["early_exit"] else "") \
                    + ("" if r["check_out"] else "; chiqish qayd etilmagan")
                ws.append([day.strftime("%d.%m.%Y"), t["full_name"], r["check_in"][:5],
                           r["check_out"][:5] if r["check_out"] else "", worked(r["check_in"], r["check_out"]),
                           late or "", status])
                s[0] += 1
                s[2] += 1 if late else 0
                s[3] += r["early_exit"]
                if r["check_out"]:
                    s[4] += max(0, hm_to_minutes(r["check_out"]) - hm_to_minutes(r["check_in"]))
                ws.cell(ws.max_row, 7).fill = yellow if (late or r["early_exit"]) else green
            elif day.isoweekday() in wdays and day <= today:
                ws.append([day.strftime("%d.%m.%Y"), t["full_name"], "", "", "", "", "Kelmadi"])
                ws.cell(ws.max_row, 7).fill = red
                s[1] += 1

    ws2 = wb.create_sheet("Umumiy")
    ws2.append([f"Davr: {d1:%d.%m.%Y} – {d2:%d.%m.%Y}"])
    ws2.append(["F.I.Sh", "Kelgan kunlar", "Kelmagan kunlar", "Kechikishlar", "Erta ketishlar", "Jami ishlagan (soat)"])
    for name, s in sorted(summary.items()):
        ws2.append([name, s[0], s[1], s[2], s[3], round(s[4] / 60, 1)])

    for sheet, hrow in ((ws, 1), (ws2, 2)):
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
    """Ish vaqti tugagandan 15 daqiqa o'tib, chiqishni qayd etmaganlarga eslatma yuboradi."""
    sent_day = None
    while True:
        try:
            n = now()
            day = n.date().isoformat()
            target = hm_to_minutes(get_setting("work_end")) + 15
            if sent_day != day and n.hour * 60 + n.minute >= target:
                sent_day = day
                rows = db.execute("SELECT a.user_id FROM attendance a JOIN teachers t ON t.user_id=a.user_id "
                                  "WHERE a.day=? AND a.check_out IS NULL AND t.status='active'", (day,)).fetchall()
                for r in rows:
                    try:
                        await bot.send_message(r["user_id"], "🔔 Ish vaqti tugadi. Binodan chiqishda "
                                                             f"<b>{BTN_LOC}</b> tugmasini bosib, chiqishni tasdiqlang.",
                                               reply_markup=teacher_kb)
                    except Exception:
                        pass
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
        raise SystemExit("❗ .env faylida BOT_TOKEN va ADMIN_IDS ni to'ldiring.")
    bot = Bot(BOT_TOKEN, default=DefaultBotProperties(parse_mode="HTML"))
    dp = Dispatcher()
    dp.include_router(router)
    asyncio.create_task(reminder_loop())
    log.info("Bot ishga tushdi")
    await dp.start_polling(bot)


if __name__ == "__main__":
    asyncio.run(main())
