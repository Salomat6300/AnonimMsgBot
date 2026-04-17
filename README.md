# 🤖 Anonim Murojaat Boti

Telegram orqali tashkilotga anonim murojaat yuborish uchun bot. Foydalanuvchilar shaxsiy ma'lumotlarini oshkor qilmasdan murojaat yuborishlari mumkin.

## ✨ Xususiyatlar

- **Anonim murojaatlar**: Foydalanuvchilar murojaat yuborishda shaxsiy ma'lumotlarini yashiradi
- **Ko'p tili**: O'zbek, Rus va Ingliz tillarini qo'llab-quvvatlaydi
- **Turli xabar turlari**: Matn, ovozli xabar, rasm, video, hujjat va boshqa media turlari
- **Kanalga yuborish**: Barcha murojaatlar Telegram kanaliga yuboriladi
- **Javob berish tizimi**: Tayinlangan javob beruvchi murojaatlarga javob bera oladi
- **Excel hisoboti**: Barcha murojaatlar va javoblar Excel faylida saqlanadi
- **SQLite ma'lumotlar bazasi**: Sessiyalar va murojaatlar uchun
- **Admin buyruqlari**: Super admin uchun to'liq boshqaruv

## 📁 Fayl Strukturasi

```
anonimmsgbot/
├── main.py                 # Asosiy bot kodi
├── requirements.txt        # Kerakli Python kutubxonalari
├── Procfile                # Heroku deployment uchun
├── README.md               # Ushbu fayl
└── data/
    ├── config.json         # Runtime sozlamalar
    ├── murojaatlar.xlsx    # Murojaatlar jadvali (avtomatik yaratiladi)
    └── bot_database.db     # SQLite ma'lumotlar bazasi (avtomatik yaratiladi)
```

## ⚙️ O'rnatish

### 1. Python muhitini tayyorlash

```bash
# Virtual environment yaratish
python -m venv venv

# Virtual environmentni ishga tushirish
# Windows:
venv\Scripts\activate
# Linux/Mac:
source venv/bin/activate
```

### 2. Kutubxonalarni o'rnatish

```bash
pip install -r requirements.txt
```

### 3. .env faylini yaratish

Loyihaning ildiz papkasida `.env` faylini yarating va quyidagi o'zgaruvchilarni kiriting:

```env
BOT_TOKEN=your_telegram_bot_token_here
SUPER_ADMIN_ID=your_telegram_user_id_here
CHANNEL_ID=@your_channel_username_or_chat_id
RESPONDER_ID=optional_responder_user_id
```

**Muhim:** `.env` faylini hech qachon GitHubga yuklamang!

## 🚀 Ishga tushirish

```bash
python main.py
```

Bot ishga tushganda konsolda quyidagi ma'lumotlar ko'rinadi:
- SUPER_ADMIN_ID
- CHANNEL_ID
- RESPONDER_ID

## 📖 Foydalanish

### Foydalanuvchi uchun

1. Botga `/start` yuboring
2. Tilni tanlang (O'zbek/Rus/Ingliz)
3. "📨 Yangi murojaat" tugmasini bosing
4. Murojaatingizni yuboring (matn, ovoz, rasm, video, hujjat)
5. "✅ Yakunlash" tugmasini bosing
6. Murojaat kanalga yuboriladi va javob kuting

### Admin buyruqlari

Faqat super admin uchun:

- `/setchannel [channel_id]` - Murojaatlar uchun kanal o'rnatish
- `/setresponder [user_id]` - Javob beruvchi tayinlash
- `/getexcel` - Excel hisobotini yuklab olish
- `/getdb` - Ma'lumotlar bazasini yuklab olish
- `/resetdata` - Barcha ma'lumotlarni tozalash
- `/status` - Bot holatini ko'rish

### Javob beruvchi uchun

Tayinlangan javob beruvchi murojaatlarga kanal orqali javob bera oladi.

## 🌐 Til sozlamalari

Bot 3 tilni qo'llab-quvvatlaydi:
- 🇺🇿 O'zbek (uz)
- 🇷🇺 Русский (ru)
- 🇺🇸 English (en)

Tilni o'zgartirish uchun `/lan uz|ru|en` yuboring yoki `/start` da tanlang.

## 📊 Ma'lumotlar

- **Excel fayl**: `data/murojaatlar.xlsx` - Barcha murojaatlar va javoblar
- **SQLite DB**: `data/bot_database.db` - Sessiyalar va murojaatlar
- **Config**: `data/config.json` - Runtime sozlamalar

## 🚀 Deployment

### Heroku

1. Heroku app yarating
2. Environment variables qo'shing (.env dagi o'zgaruvchilar)
3. Kodni GitHubga yuklang
4. Heroku'da deploy qiling

Procfile allaqachon mavjud: `worker: python main.py`

### Boshqa platformalar

Botni istalgan serverda ishga tushirishingiz mumkin, faqat environment variablesni to'g'ri sozlang.

## 🔧 Konfiguratsiya

### Environment Variables

- `BOT_TOKEN`: Telegram Bot Token (@BotFather dan oling)
- `SUPER_ADMIN_ID`: Sizning Telegram user ID (faqat raqam)
- `CHANNEL_ID`: Murojaatlar uchun kanal username (@channel) yoki chat ID
- `RESPONDER_ID`: Javob beruvchi user ID (ixtiyoriy)

### Runtime Config

`data/config.json` faylida:
- `channel_id`: Kanal ID
- `responder_id`: Javob beruvchi ID
- `user_langs`: Foydalanuvchi tillari

## 🛠️ Texnik tafsilotlar

- **Til**: Python 3.7+
- **Framework**: pyTelegramBotAPI
- **Ma'lumotlar bazasi**: SQLite
- **Excel**: openpyxl
- **Deployment**: Heroku-ready

## 📝 Litsenziya

Bu loyiha ochiq kodli. O'zingizning ehtiyojingiz uchun ishlatishingiz mumkin.

## 🤝 Hissa qo'shish

Takliflar va xatoliklar uchun issue oching yoki pull request yuboring.

---

**Muallif:** Anonim Murojaat Bot loyihasi
**Versiya:** 1.0.0

## 🚀 Ishga tushirish

```bash
python main.py
```

Bot ishga tushganda konsolda quyidagi ma'lumotlar ko'rinadi:
- SUPER_ADMIN_ID
- CHANNEL_ID
- RESPONDER_ID

## 👥 Rollar va Buyruqlar

### 🔴 Super Admin
| Buyruq | Vazifa |
|--------|--------|
| `/setresponder 123456789` | Javob beruvchi tayinlash |
| `/setchannel -100xxxxxxxxxx` | Kanal o'rnatish |
| `/getexcel` | Excel faylni yuklab olish |
| `/getdb` | Ma'lumotlar bazasini yuklab olish |
| `/resetdata` | DB va Excel tarixini tozalash |
| `/status` | Bot holatini ko'rish |

### 🟡 Javob beruvchi
- Kanalga tushgan xabarning `💬 Javob berish` tugmasini bosadi
- Bot unga yozishni so'raydi
- Javob yozgach — murojatchiga yuboriladi, kanalga edit qilinadi

### 🟢 Murojatchi (barcha boshqa userlar)
- `/start` — boshlash, til tanlash
- `/lan [uz|ru|en]` — tilni o'zgartirish
- `📨 Yangi murojaat` — murojaat yozishni boshlash
- Xabarlar yuborish (matn, ovoz, media)
- `✅ Yakunlash` — yuborish

---

## 📊 Excel Ustunlari

| UserID | Tel raqam | Username | Sana | Xabar | Javob | Javob vaqti |
|--------|-----------|----------|------|-------|-------|-------------|
| 123456 | | @username | 2024-01-15 14:30:00 | Murojaat matni... | Javob matni... | 2024-01-15 15:00:00 |

---

## 🔐 Anonimlik

- Murojatchi haqida hech qanday ma'lumot kanalda ko'rinmaydi
- Javob beruvchi kim yozganini bilmaydi
- Faqat Excel faylida (super admin uchun) ma'lumotlar saqlanadi

---

## ⚠️ Muhim Eslatmalar

1. **Kanal sozlamasi**: Bot kanalga admin sifatida qo'shilgan bo'lishi kerak
2. **Bot restart bo'lganda** — sessiyalar o'chadi (in-memory storage)
3. **Kanal ID**: odatda `-100xxxxxxxxxx` formatida yoki @username
4. **Til kodlari**: uz (O'zbek), ru (Rus), en (Ingliz)

---

## 🛠 Namuna Media Qo'shish

Agar murojaat yuborishda namuna media ko'rsatmoqchi bo'lsangiz, `main.py` dagi `instruction` xabaridan keyin qo'shing:

```python
# Ko'rsatma xabaridan keyin namuna media yuborish
bot.send_photo(
    user_id,
    photo="bu_yerga_file_id_kiriting",
    caption="📌 Mana shunday xabar yuborishingiz mumkin",
)
```

File ID ni olish uchun botga media yuboring va konsoldan ko'ring.
