# O'qituvchilar davomati boti (geo joylashuv)

## Ishga tushirish
1. @BotFather → `/newbot` → tokenni oling.
2. @userinfobot orqali o'z Telegram ID raqamingizni bilib oling.
3. `.env.example` faylini `.env` deb nusxalang va `BOT_TOKEN`, `ADMIN_IDS` ni yozing.
4. Python 3.10+ o'rnatilgan kompyuter/serverda:
   ```
   pip install -r requirements.txt
   python main.py
   ```
Bot doimiy ishlashi uchun uni server yoki hostingda (masalan, Railway, VPS) ishga tushiring.

## Admin (birinchi qadamlar)
1. `/start` → **🏫 Bino joylashuvi**:
   - *Avtomatik* — maktab binosi markazida turib, tugmani bosing;
   - *Qo'lda* — `40.123456, 68.654321` ko'rinishida yoki Google Maps havolasini yuboring.
2. **⚙️ Sozlamalar** — radius (standart 30 m), ish vaqti (standart 08:00–16:00).
3. O'qituvchilar botga kirib ro'yxatdan o'tadi → sizga ariza keladi → **✅ Tasdiqlash**.
4. **📋 Bugungi hisobot** — kim keldi, kechikdi, kelmadi.
5. **📅 Excel hisobot** — bugun / hafta / oy / istalgan davr (2 varaq: batafsil va umumiy).

## O'qituvchi
- **📍 Joylashuvni yuborish** tugmasini bosadi:
  - 30 m ichida → 🟢 "Siz bino ichidasiz" + **✅ Kirishni tasdiqlash**;
  - 30 m dan uzoqda → 🔴 "Siz bino ichida emassiz".
- Ketishda yana shu tugma → **✅ Chiqishni tasdiqlash** (ish vaqti tugamasdan bo'lsa, "erta ketdi" deb belgilanadi).
- Ish vaqti tugagach 15 daqiqa o'tgach, chiqishni tasdiqlamaganlarga eslatma keladi.

## Himoya
- Forward qilingan yoki xaritadan tanlangan joylashuv qabul qilinmaydi.
- Tasdiqlash tugmasi faqat 2 daqiqa amal qiladi.
- Telegram "Fake GPS" ilovalarini 100% aniqlay olmaydi — bu cheklovni hisobga oling.
