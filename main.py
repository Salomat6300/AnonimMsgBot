# -*- coding: utf-8 -*-
import os
import json
import uuid
import logging
import sqlite3
import threading
from datetime import datetime
from dotenv import load_dotenv

import telebot
from telebot.types import (
    InlineKeyboardMarkup, InlineKeyboardButton,
    ReplyKeyboardMarkup, KeyboardButton, ReplyKeyboardRemove,
)
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

load_dotenv()
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s"
)
logger = logging.getLogger(__name__)

# ═══════════════════════════════════════════════
# SOZLAMALAR
# ═══════════════════════════════════════════════
BOT_TOKEN = os.getenv("BOT_TOKEN", "")
SUPER_ADMIN_ID = int(os.getenv("SUPER_ADMIN_ID", "0"))
EXCEL_FILE = "data/murojaatlar.xlsx"
CONFIG_FILE = "data/config.json"
DB_FILE = "data/bot_database.db"

os.makedirs("data", exist_ok=True)

# ═══════════════════════════════════════════════
# DATABASE (SQLite) INTEGRATSIYASI
# ═══════════════════════════════════════════════
def init_db():
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    # Murojaatlar xaritasi
    c.execute('''CREATE TABLE IF NOT EXISTS murojaatlar
                 (id TEXT PRIMARY KEY, user_id INTEGER, channel_msg_id INTEGER, 
                  excel_row INTEGER, text_summary TEXT, sent_time TEXT, reply_time TEXT)''')
    # Foydalanuvchi sozlamalari (tillar)
    c.execute('''CREATE TABLE IF NOT EXISTS users
                 (user_id INTEGER PRIMARY KEY, lang TEXT)''')
    conn.commit()
    conn.close()

init_db()

def db_save_murojaat(m_id, u_id, msg_id, row, summary, sent_time, reply_time=""):
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute("INSERT OR REPLACE INTO murojaatlar VALUES (?, ?, ?, ?, ?, ?, ?)",
              (m_id, u_id, msg_id, row, summary, sent_time, reply_time))
    conn.commit()
    conn.close()


def db_update_reply(m_id, reply_time):
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute("UPDATE murojaatlar SET reply_time=? WHERE id=?", (reply_time, m_id))
    conn.commit()
    conn.close()


def db_get_murojaat(m_id):
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute("SELECT user_id, channel_msg_id, excel_row, text_summary, sent_time, reply_time FROM murojaatlar WHERE id=?", (m_id,))
    row = c.fetchone()
    conn.close()
    if row:
        return {
            "user_id": row[0],
            "channel_msg_id": row[1],
            "excel_row": row[2],
            "text_summary": row[3],
            "sent_time": row[4],
            "reply_time": row[5],
        }
    return None


def reset_data():
    # DB faylini o'chirish o'rniga jadvallarni tozalaymiz.
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute("DELETE FROM murojaatlar")
    c.execute("DELETE FROM users")
    conn.commit()
    conn.close()

    # Excel faylni qaytadan yozamiz. Fayl o'chirilib ketganda Windows ba'zan band bo'lishi mumkin.
    with excel_lock:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Murojaatlar"
        ws.append(HEADERS)
        header_fill = PatternFill("solid", fgColor="1F4E79")
        header_font = Font(bold=True, color="FFFFFF", name="Calibri", size=11)
        border = Border(
            left=Side(style="thin"), right=Side(style="thin"),
            top=Side(style="thin"), bottom=Side(style="thin")
        )
        for col in range(1, len(HEADERS) + 1):
            cell = ws.cell(row=1, column=col)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = border
        widths = [15, 18, 20, 22, 60, 60, 22]
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
        ws.row_dimensions[1].height = 20
        wb.save(EXCEL_FILE)
        wb.close()

bot = telebot.TeleBot(BOT_TOKEN, parse_mode="HTML")
bot_info = bot.get_me()

# ═══════════════════════════════════════════════
# CONFIG
# ═══════════════════════════════════════════════
def load_config():
    if os.path.exists(CONFIG_FILE):
        with open(CONFIG_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    return {
        "channel_id": os.getenv("CHANNEL_ID", ""),
        "responder_id": int(os.getenv("RESPONDER_ID", "0") or 0),
        "user_langs": {},
    }

def save_config(cfg):
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)

cfg = load_config()

def get_channel_id():
    return cfg.get("channel_id", "")

def set_channel_id(val):
    cfg["channel_id"] = val
    save_config(cfg)

def get_responder_id():
    return int(cfg.get("responder_id", 0) or 0)

def set_responder_id(val):
    cfg["responder_id"] = int(val)
    save_config(cfg)

def get_lang(user_id):
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute("SELECT lang FROM users WHERE user_id=?", (user_id,))
    row = c.fetchone()
    conn.close()
    return row[0] if row else "uz"

def set_lang(user_id, lang):
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute("INSERT OR REPLACE INTO users (user_id, lang) VALUES (?, ?)", (user_id, lang))
    conn.commit()
    conn.close()

# ═══════════════════════════════════════════════
# TILLAR
# ═══════════════════════════════════════════════
TEXTS = {
    "uz": {
        "choose_lang": "🌐 Tilni tanlang:",
        "lang_set": "✅ Til O'zbek tiliga o'zgartirildi!",
        "welcome": "👋 <b>Assalomu alaykum!</b>\n\nUshbu bot orqali tashkilotga <b>anonim murojaat</b> yuborishingiz mumkin.\nShaxsiy ma'lumotlaringiz hech kimga oshkor qilinmaydi.",
        "main_menu_btn": "📨 Yangi murojaat",
        "finish_btn": "✅ Yakunlash",
        "cancel_btn": "❌ Bekor qilish",
        "instruction": (
            "📋 <b>Murojaat yuborish qoidalari:</b>\n\n"
            "✏️ Matn xabarlar yuboring\n"
            "🎤 Ovozli xabar yuborishingiz mumkin\n"
            "🖼 Rasm yoki video yuborishingiz mumkin\n"
            "📎 Hujjat yuborishingiz mumkin\n\n"
            "⚠️ Barcha xabarlarni yuborgach <b>✅ Yakunlash</b> tugmasini bosing!\n"
            "Yakunlash bosilmasa xabaringiz yetib <b>BORMAYDI</b>.\n\n"
            "Endi xabarlaringizni yuboring 👇"
        ),
        "reminder": "⏰ <b>Eslatma!</b>\n\nSiz murojaat yozishni boshlagansiz, lekin hali yakunlamadingiz.\n<b>✅ Yakunlash</b> tugmasini bosing!",
        "no_messages": "❗ Hech qanday xabar yozilmadi. Avval xabar yuboring.",
        "sent_success": "✅ <b>Murojaatingiz qabul qilindi!</b>\n\nTez orada ko'rib chiqiladi. Javob kelsa sizga yuboriladi.",
        "reply_received": "📬 <b>Murojaatingizga javob keldi:</b>\n\n{reply}",
        "not_in_session": "📨 Yangi murojaat yozish uchun quyidagi tugmani bosing:",
        "cancel_done": "❌ Murojaat bekor qilindi.",
        "only_superadmin": "⛔ Bu buyruq faqat super admin uchun.",
        "responder_set": "✅ Javob beruvchi tayinlandi!\nID: <code>{uid}</code>",
        "responder_removed": "ℹ️ Oldingi javob beruvchi ({old}) oddiy foydalanuvchiga aylantirildi.",
        "responder_usage": "❗ Foydalanish: /setresponder [user_id]",
        "responder_invalid": "❗ Noto'g'ri ID.",
        "channel_set": "✅ Kanal o'rnatildi!\nID: <code>{cid}</code>",
        "channel_usage": "❗ Foydalanish: /setchannel [channel_id]",
        "excel_not_found": "❗ Excel fayl topilmadi.",
        "excel_caption": "📊 Murojaatlar jadvali",
        "reply_prompt": "✏️ Ushbu murojaatga javobingizni yozing:",
        "reply_sent": "✅ Javobingiz yuborildi!",
        "reply_error": "❗ Xatolik. Foydalanuvchi botni bloklagan bo'lishi mumkin.",
        "reset_done": "✅ Barcha saqlangan murojaatlar va Excel jadvali tozalandi. Dastlabki holatga qaytarildi.",
        "invalid_lang": "❗ Noto'g'ri til. /lan [uz|ru|en]",
    },
    "ru": {
        "choose_lang": "🌐 Выберите язык:",
        "lang_set": "✅ Язык изменён на Русский!",
        "welcome": "👋 <b>Добро пожаловать!</b>\n\nЧерез этого бота вы можете отправить <b>анонимное обращение</b> в организацию.\nВаши личные данные никому не будут раскрыты.",
        "main_menu_btn": "📨 Новое обращение",
        "finish_btn": "✅ Завершить",
        "cancel_btn": "❌ Отмена",
        "instruction": (
            "📋 <b>Правила отправки обращения:</b>\n\n"
            "✏️ Отправляйте текстовые сообщения\n"
            "🎤 Можно отправить голосовое сообщение\n"
            "🖼 Можно отправить фото или видео\n"
            "📎 Можно отправить документ\n\n"
            "⚠️ После отправки всех сообщений нажмите <b>✅ Завершить</b>!\n"
            "Без нажатия кнопки обращение <b>НЕ БУДЕТ</b> отправлено.\n\n"
            "Теперь отправляйте сообщения 👇"
        ),
        "reminder": "⏰ <b>Напоминание!</b>\n\nВы начали писать обращение, но ещё не завершили.\nНажмите <b>✅ Завершить</b>!",
        "no_messages": "❗ Нет ни одного сообщения. Сначала отправьте сообщение.",
        "sent_success": "✅ <b>Ваше обращение принято!</b>\n\nОно будет рассмотрено в ближайшее время. Если будет ответ — мы напишем.",
        "reply_received": "📬 <b>Получен ответ на ваше обращение:</b>\n\n{reply}",
        "not_in_session": "📨 Нажмите кнопку ниже, чтобы написать новое обращение:",
        "cancel_done": "❌ Обращение отменено.",
        "only_superadmin": "⛔ Эта команда только для супер-администратора.",
        "responder_set": "✅ Ответственный назначен!\nID: <code>{uid}</code>",
        "responder_removed": "ℹ️ Предыдущий ответственный ({old}) переведён в обычные пользователи.",
        "responder_usage": "❗ Использование: /setresponder [user_id]",
        "responder_invalid": "❗ Неверный ID.",
        "channel_set": "✅ Канал установлен!\nID: <code>{cid}</code>",
        "channel_usage": "❗ Использование: /setchannel [channel_id]",
        "excel_not_found": "❗ Файл Excel не найден.",
        "excel_caption": "📊 Таблица обращений",
        "reply_prompt": "✏️ Напишите ваш ответ на это обращение:",
        "reply_sent": "✅ Ваш ответ отправлен!",
        "reply_error": "❗ Ошибка. Возможно, пользователь заблокировал бота.",
        "reset_done": "✅ Все обращения и Excel-файл очищены. Восстановлено состояние по умолчанию.",
        "invalid_lang": "❗ Неверный язык. /lan [uz|ru|en]",
    },
    "en": {
        "choose_lang": "🌐 Choose language:",
        "lang_set": "✅ Language changed to English!",
        "welcome": "👋 <b>Welcome!</b>\n\nThrough this bot, you can send an <b>anonymous appeal</b> to the organization.\nYour personal information will not be disclosed.",
        "main_menu_btn": "📨 New appeal",
        "finish_btn": "✅ Finish",
        "cancel_btn": "❌ Cancel",
        "instruction": (
            " <b>Rules for sending an appeal:</b>\n\n"
            "✏️ Send text messages\n"
            "🎤 You can send voice messages\n"
            "🖼 You can send photos or videos\n"
            "📎 You can send documents\n\n"
            "⚠️ After sending all messages, press <b>✅ Finish</b>!\n"
            "If you don't press finish, your message will <b>NOT</b> be sent.\n\n"
            "Now send your messages 👇"
        ),
        "reminder": "⏰ <b>Reminder!</b>\n\nYou have started an appeal but haven't finished it.\nPress <b>✅ Finish</b>!",
        "no_messages": "❗ No messages recorded. Please send a message first.",
        "sent_success": "✅ <b>Your appeal has been received!</b>\n\nIt will be reviewed soon. Replies will be sent directly to you.",
        "reply_received": "📬 <b>Reply received for your appeal:</b>\n\n{reply}",
        "not_in_session": "📨 To write a new appeal, press the button below:",
        "cancel_done": "❌ Appeal cancelled.",
        "only_superadmin": "⛔ This command is only for the super admin.",
        "responder_set": "✅ Responder assigned!\nID: <code>{uid}</code>",
        "responder_removed": "ℹ️ Previous responder ({old}) reverted to normal user.",
        "responder_usage": "❗ Usage: /setresponder [user_id]",
        "responder_invalid": "❗ Invalid ID.",
        "channel_set": "✅ Channel set!\nID: <code>{cid}</code>",
        "channel_usage": "❗ Usage: /setchannel [channel_id]",
        "excel_not_found": "❗ Excel file not found.",
        "excel_caption": "📊 Appeal list",
        "reply_prompt": "✏️ Write your reply to this appeal:",
        "reply_sent": "✅ Your reply has been sent!",
        "reply_error": "❗ Error. The user might have blocked the bot.",
        "reset_done": "✅ All appeals and Excel file have been cleared. Default initial state restored.",
        "invalid_lang": "❗ Invalid language. /lan [uz|ru|en]",
    },
}

def t(user_id, key, **kwargs):
    lang = get_lang(user_id)
    text = TEXTS.get(lang, TEXTS["uz"]).get(key, TEXTS["uz"].get(key, key))
    if kwargs:
        try:
            text = text.format(**kwargs)
        except Exception:
            pass
    return text

# ═══════════════════════════════════════════════
# TUGMALAR
# ═══════════════════════════════════════════════
def lang_kb():
    kb = InlineKeyboardMarkup()
    kb.row(
        InlineKeyboardButton("🇺🇿 O'zbek", callback_data="lang:uz"),
        InlineKeyboardButton("🇷🇺 Русский", callback_data="lang:ru"),
        InlineKeyboardButton("🇺🇸 English", callback_data="lang:en"),
    )
    return kb

def main_menu_kb(user_id):
    # Admin va Responderlar uchun "Yangi murojaat" tugmasini yashirish
    if is_superadmin(user_id) or is_responder(user_id):
        return ReplyKeyboardRemove()
    kb = ReplyKeyboardMarkup(resize_keyboard=True)
    kb.add(KeyboardButton(t(user_id, "main_menu_btn")))
    return kb

def session_kb(user_id):
    kb = ReplyKeyboardMarkup(resize_keyboard=True)
    kb.add(KeyboardButton(t(user_id, "finish_btn")))
    kb.add(KeyboardButton(t(user_id, "cancel_btn")))
    return kb

def reply_inline_kb(murojaat_id, sent_time=""):
    kb = InlineKeyboardMarkup()
    kb.row(
        InlineKeyboardButton("💬 Javob berish", url=f"https://t.me/{bot_info.username}?start=reply_{murojaat_id}"),
    )
    return kb

# ═══════════════════════════════════════════════
# SESSIYA VA HOLAT XOTIRASI
# ═══════════════════════════════════════════════
sessions = {}       # user_id -> {"messages": [], "timer": Timer}
responder_waiting = {}  # responder_id -> murojaat_id

def create_session(user_id):
    close_session(user_id)
    sessions[user_id] = {"messages": [], "timer": None}

def close_session(user_id):
    if user_id in sessions:
        cancel_timer(user_id)
        del sessions[user_id]

def cancel_timer(user_id):
    sess = sessions.get(user_id)
    if sess and sess.get("timer"):
        sess["timer"].cancel()
        sess["timer"] = None

def set_timer(user_id, timer):
    if user_id in sessions:
        sessions[user_id]["timer"] = timer

def add_msg(user_id, msg_data):
    if user_id in sessions:
        sessions[user_id]["messages"].append(msg_data)

def get_session(user_id):
    return sessions.get(user_id)

# ═══════════════════════════════════════════════
# EXCEL
# ═══════════════════════════════════════════════
excel_lock = threading.Lock()
HEADERS = ["UserID", "Tel raqam", "Username", "Sana", "Xabar", "Javob", "Javob vaqti"]

def ensure_excel():
    if not os.path.exists(EXCEL_FILE):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Murojaatlar"
        ws.append(HEADERS)
        header_fill = PatternFill("solid", fgColor="1F4E79")
        header_font = Font(bold=True, color="FFFFFF", name="Calibri", size=11)
        border = Border(
            left=Side(style="thin"), right=Side(style="thin"),
            top=Side(style="thin"), bottom=Side(style="thin")
        )
        for col in range(1, len(HEADERS) + 1):
            cell = ws.cell(row=1, column=col)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = border
        widths = [15, 18, 20, 22, 60, 60, 22]
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
        ws.row_dimensions[1].height = 20
        wb.save(EXCEL_FILE)
        wb.close()
    else:
        wb = openpyxl.load_workbook(EXCEL_FILE)
        ws = wb.active
        headers = [cell.value for cell in ws[1]]
        if len(headers) < len(HEADERS):
            header_fill = PatternFill("solid", fgColor="1F4E79")
            header_font = Font(bold=True, color="FFFFFF", name="Calibri", size=11)
            border = Border(
                left=Side(style="thin"), right=Side(style="thin"),
                top=Side(style="thin"), bottom=Side(style="thin")
            )
            for col in range(len(headers) + 1, len(HEADERS) + 1):
                cell = ws.cell(row=1, column=col)
                cell.value = HEADERS[col - 1]
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.border = border
            for i, w in enumerate([15, 18, 20, 22, 60, 60, 22], 1):
                ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
            wb.save(EXCEL_FILE)
        wb.close()

def excel_add_row(user_id, phone, username, message_text):
    with excel_lock:
        ensure_excel()
        wb = openpyxl.load_workbook(EXCEL_FILE)
        ws = wb.active
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        border = Border(
            left=Side(style="thin"), right=Side(style="thin"),
            top=Side(style="thin"), bottom=Side(style="thin")
        )
        ws.append([str(user_id), phone or "", username or "", now, message_text, "", ""])
        row_num = ws.max_row
        for col in range(1, len(HEADERS) + 1):
            cell = ws.cell(row=row_num, column=col)
            cell.font = Font(name="Calibri", size=10)
            cell.border = border
            cell.alignment = Alignment(wrap_text=True, vertical="top", horizontal="left")
        ws.row_dimensions[row_num].height = 40
        wb.save(EXCEL_FILE)
        wb.close()
    return row_num

def excel_update_reply(row_num, reply_text):
    with excel_lock:
        ensure_excel()
        wb = openpyxl.load_workbook(EXCEL_FILE)
        ws = wb.active
        reply_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        text_cell = ws.cell(row=row_num, column=6)
        time_cell = ws.cell(row=row_num, column=7)
        text_cell.value = reply_text
        text_cell.font = Font(name="Calibri", size=10)
        text_cell.alignment = Alignment(wrap_text=True, vertical="top", horizontal="left")
        time_cell.value = reply_time
        time_cell.font = Font(name="Calibri", size=10)
        time_cell.alignment = Alignment(wrap_text=True, vertical="top", horizontal="left")
        wb.save(EXCEL_FILE)
        wb.close()
        return reply_time

# ═══════════════════════════════════════════════
# YORDAMCHI
# ═══════════════════════════════════════════════
def is_superadmin(user_id):
    return user_id == SUPER_ADMIN_ID

def is_responder(user_id):
    rid = get_responder_id()
    return rid != 0 and user_id == rid

def is_finish_btn(text, user_id):
    return text == t(user_id, "finish_btn") or text in [
        TEXTS[l]["finish_btn"] for l in TEXTS
    ]

def is_cancel_btn(text, user_id):
    return text == t(user_id, "cancel_btn") or text in [
        TEXTS[l]["cancel_btn"] for l in TEXTS
    ]

def is_new_msg_btn(text, user_id):
    for l in TEXTS:
        if text == TEXTS[l]["main_menu_btn"]:
            return True
    return False

def reminder_func(user_id):
    if get_session(user_id):
        try:
            bot.send_message(user_id, t(user_id, "reminder"), parse_mode="HTML")
        except Exception as e:
            logger.error(f"Reminder error: {e}")

def send_to_channel(messages, murojaat_id, channel_id, sent_time=None):
    text_parts = []
    voice_msgs = []
    media_msgs = []

    for msg in messages:
        mtype = msg.get("type")
        if mtype == "text":
            text_parts.append(msg["text"])
        elif mtype == "voice":
            voice_msgs.append(msg)
        else:
            media_msgs.append(msg)

    combined_text = "\n\n".join(text_parts)
    text_summary = combined_text[:500] if combined_text else "[Media/Ovozli xabar]"
    reply_kb = reply_inline_kb(murojaat_id)
    channel_msg_id = None
    if sent_time is None:
        sent_time = datetime.now().strftime("%Y-%m-%d %H:%M")
    header = f"📩 <b>Yangi anonim murojaat</b> — 🕐 {sent_time}"

    try:
        if not media_msgs and not voice_msgs:
            sent = bot.send_message(
                channel_id,
                f"{header}\n\n{combined_text}",
                parse_mode="HTML",
                reply_markup=reply_kb
            )
            channel_msg_id = sent.message_id

        elif voice_msgs and not media_msgs:
            # Ovoz + matn
            for i, vm in enumerate(voice_msgs):
                is_last = (i == len(voice_msgs) - 1)
                cap = f"{header}\n🎤 Ovozli xabar"
                if combined_text and is_last:
                    cap += f"\n\n{combined_text}"
                sent = bot.send_voice(
                    channel_id,
                    vm["file_id"],
                    caption=cap if i == 0 else None,
                    parse_mode="HTML",
                    reply_markup=reply_kb if is_last else None
                )
                if is_last:
                    channel_msg_id = sent.message_id

        else:
            # Media bor
            for i, mm in enumerate(media_msgs):
                mtype = mm["type"]
                cap = header if i == 0 else None
                if mtype == "photo":
                    bot.send_photo(channel_id, mm["file_id"], caption=cap, parse_mode="HTML")
                elif mtype == "video":
                    bot.send_video(channel_id, mm["file_id"], caption=cap, parse_mode="HTML")
                elif mtype == "document":
                    bot.send_document(channel_id, mm["file_id"], caption=cap, parse_mode="HTML")
                elif mtype == "audio":
                    bot.send_audio(channel_id, mm["file_id"], caption=cap, parse_mode="HTML")
                elif mtype == "video_note":
                    bot.send_video_note(channel_id, mm["file_id"])

            for vm in voice_msgs:
                bot.send_voice(channel_id, vm["file_id"])

            final = header
            if combined_text:
                final += f"\n\n{combined_text}"
            sent = bot.send_message(channel_id, final, parse_mode="HTML", reply_markup=reply_kb)
            channel_msg_id = sent.message_id

    except Exception as e:
        logger.error(f"Channel send error: {e}")
        raise

    return channel_msg_id, text_summary

# ═══════════════════════════════════════════════
# HANDLERLAR
# ═══════════════════════════════════════════════

# /start
@bot.message_handler(commands=["start"])
def cmd_start(message):
    user_id = message.from_user.id
    args = message.text.split()
    logger.info(f"/start from {user_id}, args={args}")

    # Javob beruvchi deep link orqali keldi
    if len(args) > 1 and args[1].startswith("reply_"):
        murojaat_id = args[1][6:]
        if is_responder(user_id):
            murojaat = db_get_murojaat(murojaat_id)
            if not murojaat:
                bot.send_message(user_id, "❗ Murojaat topilmadi yoki eskirgan.")
                return
            responder_waiting[user_id] = murojaat_id
            bot.send_message(user_id, t(user_id, "reply_prompt"), parse_mode="HTML")
        else:
            bot.send_message(user_id, "⛔ Sizda javob berish huquqi yo'q.")
        return

    bot.send_message(user_id, TEXTS["uz"]["choose_lang"], reply_markup=lang_kb())
# /lan
@bot.message_handler(commands=["lan"])
def cmd_lan(message):
    user_id = message.from_user.id
    args = message.text.split()
    if len(args) < 2:
        bot.send_message(user_id, TEXTS["uz"]["choose_lang"], reply_markup=lang_kb())
        return
    lang = args[1].lower()
    if lang not in ("uz", "ru", "en"):
        bot.send_message(user_id, t(user_id, "invalid_lang"))
        return
    set_lang(user_id, lang)
    bot.send_message(user_id, TEXTS[lang]["lang_set"], reply_markup=main_menu_kb(user_id))

# /setresponder
@bot.message_handler(commands=["setresponder"])
def cmd_setresponder(message):
    user_id = message.from_user.id
    if not is_superadmin(user_id):
        bot.send_message(user_id, t(user_id, "only_superadmin"))
        return
    args = message.text.split()
    if len(args) < 2:
        bot.send_message(user_id, t(user_id, "responder_usage"))
        return
    try:
        new_id = int(args[1])
    except ValueError:
        bot.send_message(user_id, t(user_id, "responder_invalid"))
        return
    old_id = get_responder_id()
    reply = ""
    if old_id and old_id != new_id:
        reply += t(user_id, "responder_removed", old=old_id) + "\n"
    set_responder_id(new_id)
    reply += t(user_id, "responder_set", uid=new_id)
    bot.send_message(user_id, reply, parse_mode="HTML")

# /setchannel
@bot.message_handler(commands=["setchannel"])
def cmd_setchannel(message):
    user_id = message.from_user.id
    if not is_superadmin(user_id):
        bot.send_message(user_id, t(user_id, "only_superadmin"))
        return
    args = message.text.split()
    if len(args) < 2:
        bot.send_message(user_id, t(user_id, "channel_usage"))
        return
    set_channel_id(args[1])
    bot.send_message(user_id, t(user_id, "channel_set", cid=args[1]), parse_mode="HTML")

# /getexcel
@bot.message_handler(commands=["getexcel"])
def cmd_getexcel(message):
    user_id = message.from_user.id
    if not is_superadmin(user_id):
        bot.send_message(user_id, t(user_id, "only_superadmin"))
        return
    if not os.path.exists(EXCEL_FILE):
        bot.send_message(user_id, t(user_id, "excel_not_found"))
        return
    with open(EXCEL_FILE, "rb") as f:
        bot.send_document(user_id, f, caption=t(user_id, "excel_caption"),
                          visible_file_name="murojaatlar.xlsx")

# /getdb
@bot.message_handler(commands=["getdb"])
def cmd_getdb(message):
    user_id = message.from_user.id
    if not is_superadmin(user_id):
        bot.send_message(user_id, t(user_id, "only_superadmin"))
        return
    if not os.path.exists(DB_FILE):
        bot.send_message(user_id, "❗ Ma'lumotlar bazasi topilmadi.")
        return
    with open(DB_FILE, "rb") as f:
        bot.send_document(user_id, f, caption="🗄 <b>Bot ma'lumotlar bazasi (SQLite)</b>",
                          visible_file_name="bot_database.db")

# /resetdata
@bot.message_handler(commands=["resetdata"])
def cmd_resetdata(message):
    user_id = message.from_user.id
    if not is_superadmin(user_id):
        bot.send_message(user_id, t(user_id, "only_superadmin"))
        return
    try:
        reset_data()
        bot.send_message(user_id, t(user_id, "reset_done"), parse_mode="HTML")
    except Exception as e:
        logger.error(f"Reset data error: {e}")
        bot.send_message(user_id, f"❗ Reset bajarib bo'lmadi: {e}")

# /status
@bot.message_handler(commands=["status"])
def cmd_status(message):
    user_id = message.from_user.id
    if not is_superadmin(user_id):
        bot.send_message(user_id, t(user_id, "only_superadmin"))
        return
    
    responder_id = get_responder_id()
    channel_id = get_channel_id()
    
    # Kanal turini aniqlash (vizual ma'lumot uchun)
    channel_type = "Public (@)" if str(channel_id).startswith('@') else "Private (ID)"
    if not channel_id: channel_type = "Sozlanmagan"

    active_sessions = len(sessions)
    waiting_replies = len(responder_waiting)
    excel_rows = 0
    if os.path.exists(EXCEL_FILE):
        wb = openpyxl.load_workbook(EXCEL_FILE)
        excel_rows = wb.active.max_row - 1
        wb.close()

    text = (
        f"📊 <b>Bot holati</b>\n\n"
        f"📢 Kanal: <code>{channel_id or 'Sozlanmagan'}</code> ({channel_type})\n"
        f"👤 Javob beruvchi: <code>{responder_id or 'Tayinlanmagan'}</code>\n\n"
        f"🟢 Faol sessiyalar: <b>{active_sessions}</b>\n"
        f"⏳ Javob kutayotgan: <b>{waiting_replies}</b>\n"
        f"📋 Jami murojaatlar: <b>{excel_rows}</b>"
    )
    bot.send_message(user_id, text, parse_mode="HTML")
    
# Callback - til tanlash va javob berish
@bot.callback_query_handler(func=lambda c: True)
def callback_handler(call):
    user_id = call.from_user.id
    data = call.data

    # Til tanlash
    if data.startswith("lang:"):
        lang = data.split(":")[1]
        if lang not in ("uz", "ru", "en"):
            return
        set_lang(user_id, lang)
        try:
            bot.edit_message_text(
                TEXTS[lang]["lang_set"],
                call.message.chat.id,
                call.message.message_id
            )
        except Exception:
            pass
        bot.send_message(user_id, TEXTS[lang]["welcome"],
                         parse_mode="HTML", reply_markup=main_menu_kb(user_id))
        bot.answer_callback_query(call.id)
        return

    # Javob berish
    if data.startswith("reply:"):
        if not is_responder(user_id):
            bot.answer_callback_query(call.id, "⛔ Sizda javob berish huquqi yo'q.", show_alert=True)
            return
        murojaat_id = data.split(":", 1)[1]
        murojaat = db_get_murojaat(murojaat_id)
        if not murojaat:
            bot.answer_callback_query(call.id, "❗ Murojaat topilmadi yoki eskirgan.", show_alert=True)
            return
        responder_waiting[user_id] = murojaat_id
        try:
            bot.send_message(user_id, t(user_id, "reply_prompt"), parse_mode="HTML")
        except Exception as e:
            logger.warning(f"Responderga xabar yuborib bo'lmadi: {e}")
            bot.answer_callback_query(call.id, "❗ Avval botga /start yuboring!", show_alert=True)
            return
        bot.answer_callback_query(call.id)
        return

# Barcha xabarlar
@bot.message_handler(
    content_types=["text", "voice", "photo", "video", "document", "audio", "video_note"]
)
def all_messages(message):
    user_id = message.from_user.id
    text = message.text or ""

    # ── RESPONDER - javob kutmoqda ──
    if is_responder(user_id) and user_id in responder_waiting:
        if message.content_type != "text":
            bot.send_message(user_id, "❗ Faqat matn kiriting.")
            return
        murojaat_id = responder_waiting.pop(user_id)
        murojaat = db_get_murojaat(murojaat_id)
        if not murojaat:
            bot.send_message(user_id, "❗ Murojaat topilmadi.")
            return

        reply_text = message.text
        target_user = murojaat["user_id"]
        channel_msg_id = murojaat["channel_msg_id"]
        excel_row = murojaat["excel_row"]
        text_summary = murojaat.get("text_summary", "")

        # Murojatchiga javob yuborish
        try:
            user_lang = get_lang(target_user)
            reply_msg = TEXTS[user_lang]["reply_received"].format(reply=reply_text)
            bot.send_message(target_user, reply_msg, parse_mode="HTML")
        except Exception as e:
            logger.warning(f"Reply send error: {e}")
            bot.send_message(user_id, t(user_id, "reply_error"))

        # Kanalga edit
        channel_id = get_channel_id()
        if channel_id and channel_msg_id:
            try:
                original = f"📩 <b>Yangi anonim murojaat</b> — 🕐 {murojaat.get('sent_time', '')}"
                if text_summary:
                    original += f"\n\n{text_summary}"
                reply_time = datetime.now().strftime("%Y-%m-%d %H:%M")
                updated = original + f"\n\n─────────────────\n<i>💬 Javob vaqti: {reply_time}\n{reply_text}</i>"
                bot.edit_message_text(updated, channel_id, channel_msg_id,
                                      parse_mode="HTML", reply_markup=None)
            except Exception as e:
                logger.warning(f"Channel edit error: {e}")

        # Excel va DB yangilash
        try:
            reply_time = excel_update_reply(excel_row, reply_text)
            db_update_reply(murojaat_id, reply_time)
        except Exception as e:
            logger.error(f"Excel update error: {e}")

        bot.send_message(user_id, t(user_id, "reply_sent"))
        return

    # ── BUYRUQLARNI TEKSHIRISH (Superadmin uchun) ──
    if text.startswith('/'):
        return # Command handlerlar ishlashi uchun

    # ── ADMIN VA RESPONDERLAR MUROJAAT YUBORA OLMAYDI ──
    if is_superadmin(user_id) or is_responder(user_id):
        return

    logger.info(f"Kelgan matn: {repr(text)}, new_btn={is_new_msg_btn(text, user_id)}, finish={is_finish_btn(text, user_id)}, cancel={is_cancel_btn(text, user_id)}")
    if message.content_type == "text" and is_new_msg_btn(text, user_id) and not get_session(user_id):
        create_session(user_id)
        bot.send_message(user_id, t(user_id, "instruction"),
                         parse_mode="HTML", reply_markup=session_kb(user_id))
        timer = threading.Timer(15 * 60, reminder_func, args=[user_id])
        timer.start()
        set_timer(user_id, timer)
        return

    # ── BEKOR QILISH ──
    if message.content_type == "text" and is_cancel_btn(text, user_id):
        close_session(user_id)
        bot.send_message(user_id, t(user_id, "cancel_done"), reply_markup=main_menu_kb(user_id))
        return

    # ── YAKUNLASH ──
    if message.content_type == "text" and is_finish_btn(text, user_id):
        session = get_session(user_id)
        if not session:
            bot.send_message(user_id, t(user_id, "not_in_session"),
                             reply_markup=main_menu_kb(user_id))
            return
        msgs = session.get("messages", [])
        if not msgs:
            bot.send_message(user_id, t(user_id, "no_messages"), parse_mode="HTML")
            return

        cancel_timer(user_id)
        channel_id = get_channel_id()
        if not channel_id:
            bot.send_message(user_id, "❗ Kanal sozlanmagan. Admin bilan bog'laning.")
            return

        murojaat_id = str(uuid.uuid4())[:8]
        
        # Avval xabarlar yig'indisini tayyorlaymiz (Excel uchun)
        text_parts = [m["text"] for m in msgs if m.get("type") == "text"]
        combined_text = "\n\n".join(text_parts)
        text_summary = combined_text if combined_text else "[Faqat Media/Ovozli xabar]"

        # Excelga yozishni xabar yuborishdan oldinga suramiz (ma'lumot yo'qolmasligi uchun)
        user_obj = message.from_user
        username = f"@{user_obj.username}" if user_obj.username else ""
        excel_row = excel_add_row(user_id, "", username, text_summary)
        logger.info(f"Excelga yangi qator qo'shildi: {excel_row}")

        sent_time = datetime.now().strftime("%Y-%m-%d %H:%M")
        try:
            channel_msg_id, _ = send_to_channel(msgs, murojaat_id, channel_id, sent_time=sent_time)
        except Exception as e:
            logger.error(f"Kanalga yuborishda xato: {e}")
            bot.send_message(user_id, "⚠️ Xabaringiz Excelga saqlandi, lekin kanalga yuborishda xatolik yuz berdi.")
            channel_msg_id = None

        db_save_murojaat(murojaat_id, user_id, channel_msg_id, excel_row, text_summary, sent_time, "")

        close_session(user_id)
        bot.send_message(user_id, t(user_id, "sent_success"),
                         parse_mode="HTML", reply_markup=main_menu_kb(user_id))
        return

    # ── SESSIYAGA XABAR QO'SHISH ──
    session = get_session(user_id)
    if not session:
        bot.send_message(user_id, t(user_id, "not_in_session"),
                         reply_markup=main_menu_kb(user_id))
        return

    msg_data = {}
    ct = message.content_type
    if ct == "text":
        msg_data = {"type": "text", "text": message.text}
    elif ct == "voice":
        msg_data = {"type": "voice", "file_id": message.voice.file_id}
    elif ct == "photo":
        msg_data = {"type": "photo", "file_id": message.photo[-1].file_id}
    elif ct == "video":
        msg_data = {"type": "video", "file_id": message.video.file_id}
    elif ct == "document":
        msg_data = {"type": "document", "file_id": message.document.file_id}
    elif ct == "audio":
        msg_data = {"type": "audio", "file_id": message.audio.file_id}
    elif ct == "video_note":
        msg_data = {"type": "video_note", "file_id": message.video_note.file_id}

    if msg_data:
        add_msg(user_id, msg_data)


# ═══════════════════════════════════════════════
# ISHGA TUSHIRISH
# ═══════════════════════════════════════════════
if __name__ == "__main__":
    logger.info(f"SUPER_ADMIN_ID: {SUPER_ADMIN_ID}")
    logger.info(f"CHANNEL_ID: {get_channel_id()}")
    logger.info(f"RESPONDER_ID: {get_responder_id()}")
    logger.info("Bot ishga tushmoqda (pyTelegramBotAPI)...")
    bot.infinity_polling(logger_level=logging.INFO)
