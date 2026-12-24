# O'qituvchilar davomati boti (Face ID + geo joylashuv, Telegram Mini App)

Xodim kelganda va ketganda botdagi **📸 Face ID** tugmasini bosadi → Mini App ochiladi:
1. **GPS** orqali maktab hududida ekani tekshiriladi (radius — binoning o'z sozlamasi, standart 30 m);
2. **Old kamera** yoqiladi, **jonlilik tekshiruvi** (ko'z qisish + boshni ko'rsatilgan tomonga burish) o'tkaziladi;
3. Yuz saqlangan Face ID bilan solishtiriladi → mos kelsa kirish/chiqish qayd etiladi.

Jonli joylashuv (Live Location) kuzatuvi **olib tashlangan**.

## Ishga tushirish
1. @BotFather → `/newbot` → tokenni oling.
2. @userinfobot orqali o'z Telegram ID raqamingizni bilib oling.
3. Botni **HTTPS** manzilli serverga joylang (Telegram Mini App faqat HTTPS bilan ishlaydi). Eng oson yo'l — Railway:
   loyihani yuklang → Variables → quyidagilarni kiriting → Settings → Networking → *Generate Domain*.
4. `.env.example` ni `.env` deb nusxalang (yoki Railway Variables ga kiriting):
   `BOT_TOKEN`, `ADMIN_IDS`, **`WEBAPP_URL`** (generatsiya qilingan domen, masalan `https://davomat.up.railway.app`).
5. Lokal sinash uchun: `pip install -r requirements.txt && python main.py`; HTTPS uchun `cloudflared tunnel --url http://localhost:8080`
   yoki `ngrok http 8080` bergan manzilni `WEBAPP_URL` ga yozing.

Bot bitta jarayonda ham Telegram botni, ham Mini App veb-serverini ishga tushiradi (`PORT` da). Qo'shimcha server kerak emas.

## Admin (birinchi qadamlar)
1. `/start` → **🏫 Binolar** — bino joylashuvini kiriting (avtomatik yoki qo'lda) va radiusni belgilang.
2. **⚙️ Sozlamalar** — umumiy ish vaqti (standart 08:00–16:00).
3. Xodim botga kirib ro'yxatdan o'tadi → sizga ariza keladi → **✅ Tasdiqlash**.
4. Xodim Face ID ni ro'yxatdan o'tkazadi (maktab hududida) → sizga **rasm** keladi →
   rasmdagi odam shu xodim ekanini ko'rib **✅ Tasdiqlash** yoki **❌ Rad etish**.
5. **👥 Xodimlar** → xodim kartasida **🔄 Face ID ni qayta olish** — yuzi o'zgargan yoki xato olingan bo'lsa tiklash.
6. **📋 Bugungi hisobot**, **📅 Excel hisobot** (bugun / hafta / oy / istalgan davr).

## Xodim
- Birinchi marta: **📸 Face ID** → *Yuzni ro'yxatdan o'tkazish* (maktab hududida bo'ling). Admin tasdiqlagach faollashadi.
- Har kuni: **📸 Face ID** → *Face ID ni boshlash* → kamera va joylashuvga ruxsat → ko'rsatmalar bo'yicha ko'z qisish va boshni burish.
- Ish vaqti tugamasdan chiqilsa, "erta ketdi" deb belgilanadi. Ish vaqti tugagach 15 daqiqa o'tib chiqishni qayd etmaganlarga eslatma keladi.
- Telefonda Telegram'ga **kamera** va **joylashuv** ruxsatini bering (iPhone: Sozlamalar → Telegram).

## Himoya va cheklovlar (halol hisob)
- Mini App ma'lumotlari Telegram imzosi (`initData`) bilan tekshiriladi, har bir urinish uchun bir martalik sessiya (qayta yuborishdan himoya) va tezlik cheklovi bor.
- Yuz **serverda** solishtiriladi (chegara `FACE_THRESHOLD`); 3 marta mos kelmasa adminga xabar boradi.
- Yuzni ro'yxatdan o'tkazish ham faqat maktab hududida va faqat admin tasdig'i bilan.
- ⚠️ Yuzni aniqlash va jonlilik tekshiruvi **brauzerda (xodim telefonida)** bajariladi. Bu oddiy firibgarlikdan
  (do'stning o'rniga bosish, rasm/ekrandagi surat ko'rsatish) himoya qiladi, lekin maxsus tayyorlangan hujumchini
  (o'zgartirilgan klient, virtual kamera, soxta GPS) 100% to'xtata olmaydi. Jiddiy nazorat kerak bo'lsa, admin
  tasdig'idagi rasmlarni va hisobotni tekshirib turing.
- Saqlanadigan ma'lumot: yuz deskriptori (128 ta son) va ro'yxatdan o'tkazish rasmi. Har bir kirish/chiqishda rasm saqlanmaydi.
  Admin Face ID ni tiklasa yoki rad etsa, deskriptor va rasm bazadan o'chiriladi.
- Yuz modellari `webapp/` papkasida (face-api.js, MIT litsenziya), tashqi serverlardan yuklanmaydi.

v2

