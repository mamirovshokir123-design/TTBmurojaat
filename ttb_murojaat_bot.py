import os
import re
import sqlite3
import logging
import asyncio
from io import BytesIO
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from telegram import (Update, ReplyKeyboardMarkup, KeyboardButton, ReplyKeyboardRemove,
                     InlineKeyboardMarkup, InlineKeyboardButton)
from telegram.ext import (Application, CommandHandler, MessageHandler, CallbackQueryHandler,
                         ConversationHandler, ContextTypes, filters)


# Railway Variables:
# BOT_TOKEN=... (secret; never share)
# ADMIN_CHAT_IDS=5183129765
# STATS_CHAT_IDS=33001188,1164842587,393545535,685678037,5183129765
# NOTIFY_CHAT_IDS=5183129765
# REVIEWER_CHAT_IDS=33001188,1164842587,393545535,685678037,5183129765

TOKEN = os.environ.get("BOT_TOKEN", "").strip()
def parse_ids(var, default=""):
    return [int(x.strip()) for x in os.environ.get(var, default).split(",") if x.strip()]
ADMIN_IDS = parse_ids("ADMIN_CHAT_IDS", "5183129765")
STATS_IDS = parse_ids("STATS_CHAT_IDS", "33001188,1164842587,393545535,685678037,5183129765")
NOTIFY_IDS = parse_ids("NOTIFY_CHAT_IDS", "5183129765")
REVIEWER_IDS = parse_ids("REVIEWER_CHAT_IDS", "")
DB_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "ttb_murojaatlar.db")

NAME, PHONE, CATEGORY, FACILITY, DETAILS, ATTACHMENT, CONFIRM = range(7)
REVIEW_COMMENT, REVIEW_FILE = range(7, 9)
logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")

ADDRESS = "Sherobod tumani, Galaguzar MFY, Gulzor ko'chasi, 8-uy"
PHONES = ["+998 55 452 72 92", "+998 90 926 30 37", "+998 94 460 08 08"]


def main_menu_for(user_id):
    rows = [["✍️ Murojaat yuborish"], ["🔎 Murojaat holatini tekshirish"], ["☎️ Bog'lanish"]]
    if user_id in ADMIN_IDS or user_id in REVIEWER_IDS:
        rows.append(["📬 Murojaatlar"])
    if user_id in STATS_IDS:
        rows.append(["📊 Statistika", "📥 Excel hisobot"])
    return ReplyKeyboardMarkup(rows, resize_keyboard=True)

CATEGORIES = ReplyKeyboardMarkup([
    ["Tibbiy xizmat sifati", "Shifokor/xodim yuzasidan"],
    ["Shifoxona/poliklinika faoliyati", "Dori-darmon masalasi"],
    ["Taklif", "Shikoyat"], ["Boshqa"]
], resize_keyboard=True, one_time_keyboard=True)


def db_connect():
    conn = sqlite3.connect(DB_PATH)
    conn.execute("""CREATE TABLE IF NOT EXISTS complaints (
        ticket TEXT PRIMARY KEY, owner_id INTEGER NOT NULL, name TEXT NOT NULL,
        phone TEXT NOT NULL, category TEXT NOT NULL, facility TEXT NOT NULL,
        details TEXT NOT NULL, status TEXT NOT NULL, created_at TEXT NOT NULL,
        updated_at TEXT NOT NULL, review_comment TEXT, reviewer_id INTEGER,
        reviewed_at TEXT, reply_file_id TEXT, reply_file_type TEXT
    )""")
    # Safe migration for an existing database created by the older bot.
    existing = {row[1] for row in conn.execute("PRAGMA table_info(complaints)").fetchall()}
    migrations = {
        "review_comment": "TEXT", "reviewer_id": "INTEGER", "reviewed_at": "TEXT",
        "reply_file_id": "TEXT", "reply_file_type": "TEXT"
    }
    for col, typ in migrations.items():
        if col not in existing:
            conn.execute(f"ALTER TABLE complaints ADD COLUMN {col} {typ}")
    conn.commit()
    return conn


def save_complaint(ticket, owner_id, d):
    now = datetime.now().strftime("%d.%m.%Y %H:%M:%S")
    with db_connect() as conn:
        conn.execute("""INSERT INTO complaints
        (ticket,owner_id,name,phone,category,facility,details,status,created_at,updated_at)
        VALUES (?,?,?,?,?,?,?,?,?,?)""",
        (ticket, owner_id, d['name'], d['phone'], d['category'], d['facility'],
         d['details'], "Qabul qilindi", now, now))


def get_complaint(ticket):
    with db_connect() as conn:
        return conn.execute("SELECT ticket,owner_id,status,created_at,updated_at,review_comment,reviewer_id,reviewed_at,reply_file_id,reply_file_type FROM complaints WHERE ticket=?", (ticket,)).fetchone()


def get_full_complaint(ticket):
    with db_connect() as conn:
        return conn.execute("SELECT ticket,owner_id,name,phone,category,facility,details,status,created_at,updated_at,review_comment,reviewer_id,reviewed_at,reply_file_id,reply_file_type FROM complaints WHERE ticket=?", (ticket,)).fetchone()


def get_complaint_page(page=0, page_size=8):
    offset = max(0, page) * page_size
    with db_connect() as conn:
        total = conn.execute("SELECT COUNT(*) FROM complaints").fetchone()[0]
        rows = conn.execute("SELECT ticket,status,created_at,name,category FROM complaints ORDER BY created_at DESC LIMIT ? OFFSET ?", (page_size, offset)).fetchall()
    return total, rows



def update_complaint_status(ticket, new_status):
    now = datetime.now().strftime("%d.%m.%Y %H:%M:%S")
    with db_connect() as conn:
        cur = conn.execute("UPDATE complaints SET status=?, updated_at=? WHERE ticket=?", (new_status, now, ticket))
        return cur.rowcount > 0


def mark_reviewed(ticket, reviewer_id, comment, file_id=None, file_type=None):
    now = datetime.now().strftime("%d.%m.%Y %H:%M:%S")
    with db_connect() as conn:
        cur = conn.execute("""UPDATE complaints SET status=?, updated_at=?,
            review_comment=?, reviewer_id=?, reviewed_at=?, reply_file_id=?, reply_file_type=?
            WHERE ticket=?""", ("Ko'rib chiqildi", now, comment, reviewer_id, now, file_id, file_type, ticket))
        return cur.rowcount > 0


def get_statistics():
    with db_connect() as conn:
        total = conn.execute("SELECT COUNT(*) FROM complaints").fetchone()[0]
        statuses = conn.execute("SELECT status,COUNT(*) FROM complaints GROUP BY status").fetchall()
        categories = conn.execute("SELECT category,COUNT(*) FROM complaints GROUP BY category ORDER BY COUNT(*) DESC").fetchall()
        recent = conn.execute("""SELECT ticket,created_at,name,phone,category,facility,details,status,updated_at,
            review_comment,reviewer_id,reviewed_at,reply_file_id FROM complaints ORDER BY created_at DESC""").fetchall()
    return total, dict(statuses), categories, recent



def build_excel_report():
    total, statuses, categories, records = get_statistics()
    wb = Workbook(); ws = wb.active; ws.title = "Umumiy statistika"
    ws.append(["Ko'rsatkich", "Soni"]); ws.append(["Jami murojaatlar", total])
    for status in ["Qabul qilindi", "Jarayonda", "Hal etildi", "Ko'rib chiqildi"]:
        ws.append([status, statuses.get(status, 0)])
    ws.append([]); ws.append(["Murojaat yo'nalishi", "Soni"])
    for category, count in categories: ws.append([category, count])
    detail = wb.create_sheet("Murojaatlar")
    detail.append(["Murojaat ID", "Sana", "F.I.Sh.", "Telefon", "Yo'nalish", "Muassasa", "Mazmuni", "Holati", "Oxirgi yangilanish", "Mas'ul izohi", "Ko'rib chiqqan ID", "Ko'rib chiqilgan vaqt", "Javob fayli"])
    for row in records:
        detail.append(list(row[:9]) + [row[9] or "", row[10] or "", row[11] or "", "Bor" if row[12] else "Yo'q"])
    for sheet in wb.worksheets:
        sheet.freeze_panes = "A2"; sheet.auto_filter.ref = sheet.dimensions
        for cell in sheet[1]:
            cell.font = Font(bold=True, color="FFFFFF"); cell.fill = PatternFill("solid", fgColor="1F4E78")
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for column in sheet.columns:
            letter = column[0].column_letter
            max_len = max((len(str(c.value or "")) for c in column), default=10)
            sheet.column_dimensions[letter].width = min(max(max_len + 2, 14), 45)
        for row in sheet.iter_rows():
            for cell in row: cell.alignment = Alignment(vertical="top", wrap_text=True)
    output = BytesIO(); wb.save(output); output.seek(0); return output


async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data.pop("awaiting_ticket", None)
    await update.message.reply_text("🏥 Sherobod tuman tibbiyot birlashmasining murojaat botiga xush kelibsiz!\n\nMurojaat yuborish, holatini tekshirish yoki aloqa ma'lumotlarini ko'rish uchun menyudan tanlang.", reply_markup=main_menu_for(update.effective_user.id))
    return ConversationHandler.END


async def begin(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data.clear(); await update.message.reply_text("Ism-familiyangizni kiriting:", reply_markup=ReplyKeyboardRemove()); return NAME
async def name_step(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data['name'] = update.message.text.strip()
    await update.message.reply_text("Telefon raqamingizni kiriting yoki tugma orqali ulashing:", reply_markup=ReplyKeyboardMarkup([[KeyboardButton("📱 Telefon raqamni yuborish", request_contact=True)]], resize_keyboard=True, one_time_keyboard=True)); return PHONE
async def phone_step(update: Update, context: ContextTypes.DEFAULT_TYPE):
    c = update.message.contact
    context.user_data['phone'] = c.phone_number if c and c.phone_number else update.message.text.strip()
    await update.message.reply_text("Murojaat yo'nalishini tanlang:", reply_markup=CATEGORIES); return CATEGORY
async def category_step(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data['category'] = update.message.text.strip()
    await update.message.reply_text("Qaysi tibbiyot muassasasi yoki bo'limga tegishli? (Noma'lum bo'lsa ‘Bilmayman’ deb yozing)", reply_markup=ReplyKeyboardRemove()); return FACILITY
async def facility_step(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data['facility'] = update.message.text.strip(); await update.message.reply_text("Murojaatingiz mazmunini batafsil yozing:"); return DETAILS
async def details_step(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data['details'] = update.message.text.strip()
    await update.message.reply_text("Murojaatingizga foto, hujjat yoki video qo'shishingiz mumkin. Qo'shmasangiz ‘O'tkazib yuborish’ tugmasini bosing.", reply_markup=ReplyKeyboardMarkup([["⏭ O'tkazib yuborish"]], resize_keyboard=True, one_time_keyboard=True)); return ATTACHMENT


async def attachment_step(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if update.message.text and update.message.text.startswith("⏭"): context.user_data['attachment'] = None
    elif update.message.photo: context.user_data['attachment'] = ('photo', update.message.photo[-1].file_id)
    elif update.message.document: context.user_data['attachment'] = ('document', update.message.document.file_id)
    elif update.message.video: context.user_data['attachment'] = ('video', update.message.video.file_id)
    else:
        await update.message.reply_text("Foto, hujjat yoki video yuboring, yoxud ‘O'tkazib yuborish’ni bosing."); return ATTACHMENT
    d = context.user_data
    summary = (f"📋 Murojaat ma'lumotlari:\n\n👤 F.I.Sh.: {d['name']}\n📞 Telefon: {d['phone']}\n📌 Yo'nalish: {d['category']}\n🏥 Muassasa: {d['facility']}\n\n📝 Mazmuni:\n{d['details']}\n\nMa'lumotlarni tekshirib, yuborishni tasdiqlang.")
    await update.message.reply_text(summary, reply_markup=ReplyKeyboardMarkup([["✅ Yuborish", "❌ Bekor qilish"]], resize_keyboard=True, one_time_keyboard=True)); return CONFIRM


async def confirm_step(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if update.message.text == "❌ Bekor qilish":
        context.user_data.clear(); await update.message.reply_text("Murojaat bekor qilindi.", reply_markup=main_menu_for(update.effective_user.id)); return ConversationHandler.END
    if update.message.text != "✅ Yuborish":
        await update.message.reply_text("‘Yuborish’ yoki ‘Bekor qilish’ni tanlang."); return CONFIRM
    d = context.user_data; ticket = "TTB-" + datetime.now().strftime("%Y%m%d-%H%M%S-%f")[:19]
    msg = (f"🆕 YANGI TTB MUROJAATI\n🆔 {ticket}\n\n👤 F.I.Sh.: {d['name']}\n📞 Telefon: {d['phone']}\n📌 Yo'nalish: {d['category']}\n🏥 Muassasa: {d['facility']}\n\n📝 Murojaat:\n{d['details']}\n\n🕒 {datetime.now().strftime('%d.%m.%Y %H:%M')}\n👥 Telegram: @{update.effective_user.username or 'username mavjud emas'}\n🔢 Telegram user ID: {update.effective_user.id}\n\nHolatni o'zgartirish: /jarayonda {ticket} yoki /haletildi {ticket}")
    save_complaint(ticket, update.effective_user.id, d)
    review_markup = InlineKeyboardMarkup([[InlineKeyboardButton("📝 Ko'rib chiqildi / izoh yozish", callback_data=f"review:{ticket}")]])
    async def deliver(cid):
        await context.bot.send_message(chat_id=cid, text=msg, reply_markup=review_markup)
        attachment = d.get('attachment')
        if attachment:
            typ, fid = attachment; cap = f"📎 Ilova — {ticket}"
            if typ == 'photo': await context.bot.send_photo(chat_id=cid, photo=fid, caption=cap)
            elif typ == 'document': await context.bot.send_document(chat_id=cid, document=fid, caption=cap)
            elif typ == 'video': await context.bot.send_video(chat_id=cid, video=fid, caption=cap)
    recipient_ids = list(dict.fromkeys(NOTIFY_IDS + REVIEWER_IDS))
    results = await asyncio.gather(*(deliver(cid) for cid in recipient_ids), return_exceptions=True)
    delivered = sum(not isinstance(r, Exception) for r in results)
    for cid, result in zip(recipient_ids, results):
        if isinstance(result, Exception): logging.error("Delivery failure %s to %s: %r", ticket, cid, result)
    if delivered == 0:
        await update.message.reply_text(f"Murojaatingiz ro'yxatga olindi: {ticket}, ammo mas'ullarga yuborishda texnik xatolik yuz berdi. TTB bilan telefon orqali bog'laning.", reply_markup=main_menu_for(update.effective_user.id))
    else:
        await update.message.reply_text(f"✅ Murojaatingiz ro'yxatga olindi va mas'ullarga yetkazildi.\n\n🆔 Murojaat raqami: {ticket}\nHolatini bot orqali tekshirishingiz mumkin.", reply_markup=main_menu_for(update.effective_user.id))
    context.user_data.clear(); return ConversationHandler.END


async def status_menu(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data['awaiting_ticket'] = True
    await update.message.reply_text("Murojaat holatini tekshirish uchun TTB- bilan boshlanuvchi ID raqamingizni yuboring.", reply_markup=ReplyKeyboardRemove())
async def status_lookup(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not context.user_data.get('awaiting_ticket'): return
    ticket = update.message.text.strip().upper(); context.user_data.pop('awaiting_ticket', None)
    if not re.fullmatch(r"TTB-\d{8}-\d{6}-\d{4}", ticket):
        await update.message.reply_text("ID formati noto'g'ri. Masalan: TTB-20261126-163000-1234", reply_markup=main_menu_for(update.effective_user.id)); return
    r = get_complaint(ticket)
    if not r or r[1] != update.effective_user.id:
        await update.message.reply_text("Bu ID bo'yicha murojaat topilmadi. ID raqamini tekshirib qayta urinib ko'ring.", reply_markup=main_menu_for(update.effective_user.id)); return
    _, _, status, created, updated, comment, reviewer, reviewed, file_id, file_type = r
    text = f"🔎 Murojaat holati\n\n🆔 {ticket}\n📌 Holati: {status}\n🕒 Qabul qilingan: {created}\n🔄 Oxirgi yangilanish: {updated}"
    if comment: text += f"\n\n📝 Mas'ul izohi:\n{comment}\n\n🕓 Ko'rib chiqilgan: {reviewed}"
    await update.message.reply_text(text, reply_markup=main_menu_for(update.effective_user.id))
    if file_id and file_type:
        try: await send_stored_file(context.bot, update.effective_user.id, file_id, file_type, f"📎 Murojaat {ticket} bo'yicha javob fayli")
        except Exception as exc: logging.warning("Unable to send review attachment: %r", exc)


async def set_in_progress(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if update.effective_user.id not in ADMIN_IDS: return
    if not context.args: await update.message.reply_text("Foydalanish: /jarayonda TTB-YYYYMMDD-HHMMSS-XXXX"); return
    ticket = context.args[0].upper()
    if update_complaint_status(ticket, "Jarayonda"):
        await update.message.reply_text(f"{ticket} holati ‘Jarayonda’ deb yangilandi."); await notify_owner(context, ticket, "Jarayonda")
    else: await update.message.reply_text("Bunday murojaat ID topilmadi.")
async def set_resolved(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if update.effective_user.id not in ADMIN_IDS: return
    if not context.args: await update.message.reply_text("Foydalanish: /haletildi TTB-YYYYMMDD-HHMMSS-XXXX"); return
    ticket = context.args[0].upper()
    if update_complaint_status(ticket, "Hal etildi"):
        await update.message.reply_text(f"{ticket} holati ‘Hal etildi’ deb yangilandi."); await notify_owner(context, ticket, "Hal etildi")
    else: await update.message.reply_text("Bunday murojaat ID topilmadi.")
async def notify_owner(context, ticket, new_status):
    record = get_complaint(ticket)
    if record:
        try: await context.bot.send_message(record[1], f"📢 {ticket} murojaatingiz holati yangilandi: {new_status}.")
        except Exception as exc: logging.warning("Owner notification failed: %r", exc)


def staff_allowed(user_id):
    return user_id in ADMIN_IDS or user_id in REVIEWER_IDS



async def complaints_menu(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not staff_allowed(update.effective_user.id):
        await update.message.reply_text("Bu bo'lim faqat admin va mas'ul xodimlar uchun.")
        return
    await show_complaints_page(update, context, 0)



async def show_complaints_page(update, context, page=0, via_callback=False):
    total, rows = get_complaint_page(page)
    if not rows:
        text = "📬 Murojaatlar ro'yxati\n\nHozircha murojaatlar mavjud emas."
        markup = InlineKeyboardMarkup([[InlineKeyboardButton("🔄 Yangilash", callback_data="complaints:0")]])
    else:
        buttons = []
        for ticket, status, created, name, category in rows:
            buttons.append([InlineKeyboardButton(f"{ticket[-14:]} | {status}", callback_data=f"complaint:{ticket}")])
        nav = []
        if page > 0: nav.append(InlineKeyboardButton("⬅️ Oldingi", callback_data=f"complaints:{page-1}"))
        if (page + 1) * 8 < total: nav.append(InlineKeyboardButton("Keyingi ➡️", callback_data=f"complaints:{page+1}"))
        if nav: buttons.append(nav)
        buttons.append([InlineKeyboardButton("🔄 Yangilash", callback_data=f"complaints:{page}")])
        text = f"📬 MUROJAATLAR RO'YXATI\nJami: {total} ta | Sahifa: {page+1}\n\nMurojaatni ochish uchun tugmani tanlang:"
        markup = InlineKeyboardMarkup(buttons)
    if via_callback: await update.callback_query.message.edit_text(text, reply_markup=markup)
    else: await update.message.reply_text(text, reply_markup=markup)



async def complaints_page_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query; await q.answer()
    if not staff_allowed(q.from_user.id):
        await q.answer("Ruxsat yo'q.", show_alert=True); return
    await show_complaints_page(update, context, int(q.data.split(":", 1)[1]), via_callback=True)



async def complaint_detail_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query; await q.answer()
    if not staff_allowed(q.from_user.id):
        await q.answer("Ruxsat yo'q.", show_alert=True); return
    ticket = q.data.split(":", 1)[1]; r = get_full_complaint(ticket)
    if not r:
        await q.message.edit_text("Murojaat topilmadi."); return
    (ticket, owner_id, name, phone, category, facility, details, status, created, updated, comment, reviewer, reviewed, reply_file_id, reply_file_type) = r
    text = (f"📄 MUROJAAT\n🆔 {ticket}\n📌 Holati: {status}\n🕒 Kelib tushgan: {created}\n\n"
            f"👤 F.I.Sh.: {name}\n📞 Telefon: {phone}\n📂 Yo'nalish: {category}\n🏥 Muassasa: {facility}\n\n📝 Mazmuni:\n{details}\n\n🔄 Oxirgi yangilanish: {updated}")
    file_label = "Bor" if reply_file_id else "Yo'q"
    if comment: text += f"\n\nMas'ul izohi:\n{comment}\nKo'rib chiqqan ID: {reviewer}\nKo'rib chiqilgan: {reviewed}\nJavob fayli: {file_label}"
    buttons = []
    if status != "Ko'rib chiqildi": buttons.append([InlineKeyboardButton("📝 Ko'rib chiqildi / izoh yozish", callback_data=f"review:{ticket}")])
    if reply_file_id and reply_file_type: buttons.append([InlineKeyboardButton("📎 Javob faylini qayta yuborish", callback_data=f"replyfile:{ticket}")])
    buttons.append([InlineKeyboardButton("⬅️ Ro'yxatga qaytish", callback_data="complaints:0")])
    await q.message.edit_text(text, reply_markup=InlineKeyboardMarkup(buttons))



async def reply_file_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query; await q.answer()
    if not staff_allowed(q.from_user.id):
        await q.answer("Ruxsat yo'q.", show_alert=True); return
    r = get_full_complaint(q.data.split(":", 1)[1])
    if r and r[13] and r[14]: await send_stored_file(context.bot, q.from_user.id, r[13], r[14], "Javob fayli")
    else: await q.answer("Fayl mavjud emas.", show_alert=True)



async def review_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query; await query.answer()
    uid = query.from_user.id
    if uid not in REVIEWER_IDS and uid not in ADMIN_IDS:
        await query.answer("Sizda murojaatni ko'rib chiqish huquqi yo'q.", show_alert=True); return ConversationHandler.END
    ticket = query.data.split(":", 1)[1]
    r = get_complaint(ticket)
    if not r:
        await query.message.reply_text("Murojaat bazadan topilmadi."); return ConversationHandler.END
    if r[2] == "Ko'rib chiqildi":
        await query.message.reply_text(f"{ticket} allaqachon ko'rib chiqilgan."); return ConversationHandler.END
    context.user_data["review_ticket"] = ticket
    await query.message.reply_text(f"📝 {ticket} murojaati bo'yicha izoh yozing. Izoh majburiy:", reply_markup=ReplyKeyboardMarkup([["❌ Bekor qilish"]], resize_keyboard=True))
    return REVIEW_COMMENT


async def review_comment_step(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if update.message.text == "❌ Bekor qilish":
        context.user_data.pop("review_ticket", None); await update.message.reply_text("Ko'rib chiqish bekor qilindi.", reply_markup=main_menu_for(update.effective_user.id)); return ConversationHandler.END
    comment = update.message.text.strip()
    if not comment:
        await update.message.reply_text("Izoh bo'sh bo'lmasligi kerak. Izoh kiriting:"); return REVIEW_COMMENT
    context.user_data["review_comment"] = comment
    await update.message.reply_text("Javob faylini (PDF, Word, rasm va h.k.) yuborishingiz mumkin. Fayl biriktirish ixtiyoriy. Faylsiz yakunlash uchun ‘⏭ Faylsiz yakunlash’ tugmasini bosing.", reply_markup=ReplyKeyboardMarkup([["⏭ Faylsiz yakunlash"], ["❌ Bekor qilish"]], resize_keyboard=True, one_time_keyboard=True))
    return REVIEW_FILE

async def review_file_step(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if update.message.text == "❌ Bekor qilish":
        context.user_data.pop("review_ticket", None); context.user_data.pop("review_comment", None)
        await update.message.reply_text("Ko'rib chiqish bekor qilindi.", reply_markup=main_menu_for(update.effective_user.id)); return ConversationHandler.END
    file_id = file_type = None
    msg = update.message
    if msg.text and msg.text.startswith("⏭"):
        pass
    elif msg.document:
        file_id, file_type = msg.document.file_id, "document"
    elif msg.photo:
        file_id, file_type = msg.photo[-1].file_id, "photo"
    elif msg.video:
        file_id, file_type = msg.video.file_id, "video"
    else:
        await update.message.reply_text("Fayl yuboring yoki ‘⏭ Faylsiz yakunlash’ tugmasini bosing."); return REVIEW_FILE
    ticket = context.user_data.get("review_ticket"); comment = context.user_data.get("review_comment")
    if not ticket or not comment:
        await update.message.reply_text("Sessiya topilmadi. Qayta /start bosing.", reply_markup=main_menu_for(update.effective_user.id)); context.user_data.clear(); return ConversationHandler.END
    if mark_reviewed(ticket, update.effective_user.id, comment, file_id, file_type):
        await update.message.reply_text(f"✅ {ticket} ko'rib chiqildi. Izoh saqlandi." + (" Javob fayli biriktirildi." if file_id else " Fayl biriktirilmadi."), reply_markup=main_menu_for(update.effective_user.id))
        await notify_owner(context, ticket, "Ko'rib chiqildi")
        # Notify the admin with the review note and optional file.
        for admin_id in ADMIN_IDS:
            try:
                await context.bot.send_message(admin_id, f"✅ MUROJAAT KO'RIB CHIQILDI\n🆔 {ticket}\n👤 Ko'rib chiqqan ID: {update.effective_user.id}\n📝 Izoh:\n{comment}" + ("\n📎 Javob fayli biriktirilgan." if file_id else "\n📎 Javob fayli biriktirilmagan."))
                if file_id: await send_stored_file(context.bot, admin_id, file_id, file_type, f"Javob fayli — {ticket}")
            except Exception as exc: logging.warning("Admin review notice error: %r", exc)
    else: await update.message.reply_text("Murojaatni yangilash amalga oshmadi. IDni tekshiring.")
    context.user_data.clear(); return ConversationHandler.END


async def send_stored_file(bot, chat_id, file_id, file_type, caption=None):
    if file_type == "photo": await bot.send_photo(chat_id=chat_id, photo=file_id, caption=caption)
    elif file_type == "video": await bot.send_video(chat_id=chat_id, video=file_id, caption=caption)
    else: await bot.send_document(chat_id=chat_id, document=file_id, caption=caption)


async def statistics(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if update.effective_user.id not in STATS_IDS:
        await update.message.reply_text("Bu bo'limdan foydalanish uchun ruxsat yo'q."); return
    total, statuses, categories, _ = get_statistics()
    reviewed_count = statuses.get("Ko'rib chiqildi", 0)
    lines = ["📊 MUROJAATLAR STATISTIKASI", "", f"📌 Jami murojaatlar: {total}",
             f"🆕 Qabul qilingan: {statuses.get('Qabul qilindi', 0)}",
             f"⏳ Jarayonda: {statuses.get('Jarayonda', 0)}",
             f"✅ Hal etilgan: {statuses.get('Hal etildi', 0)}",
             f"📝 Ko'rib chiqildi: {reviewed_count}", "", "📂 Yo'nalishlar kesimida:"]
    lines.extend([f"• {c}: {n}" for c, n in categories] if categories else ["Hozircha murojaatlar mavjud emas."])
    await update.message.reply_text("\n".join(lines), reply_markup=main_menu_for(update.effective_user.id))
async def excel_report(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if update.effective_user.id not in STATS_IDS:
        await update.message.reply_text("Bu bo'limdan foydalanish uchun ruxsat yo'q."); return
    f = build_excel_report(); f.name = f"TTB_murojaatlar_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    await update.message.reply_document(document=f, caption="📊 TTB murojaatlari Excel hisoboti.", reply_markup=main_menu_for(update.effective_user.id))
async def contact(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text("☎️ TTB bilan bog'lanish\n\n📍 Manzil: " + ADDRESS + "\n\n📞 Telefon raqamlari:\n" + "\n".join(PHONES), reply_markup=main_menu_for(update.effective_user.id))
async def cancel(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data.clear(); await update.message.reply_text("Jarayon bekor qilindi.", reply_markup=main_menu_for(update.effective_user.id)); return ConversationHandler.END


async def review_cancel(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data.clear(); await update.message.reply_text("Ko'rib chiqish bekor qilindi.", reply_markup=main_menu_for(update.effective_user.id)); return ConversationHandler.END



def main():
    if not TOKEN or not ADMIN_IDS: raise RuntimeError("BOT_TOKEN va ADMIN_CHAT_IDS environment variables kiritilishi shart")
    if len(ADMIN_IDS) != 1 or ADMIN_IDS[0] != 5183129765: raise RuntimeError("ADMIN_CHAT_IDS faqat 5183129765 bo'lishi kerak")
    db_connect().close()
    app = Application.builder().token(TOKEN).build()
    intake_conv = ConversationHandler(entry_points=[MessageHandler(filters.Regex("^✍️ Murojaat yuborish$"), begin)], states={
        NAME: [MessageHandler(filters.TEXT & ~filters.COMMAND, name_step)],
        PHONE: [MessageHandler(filters.CONTACT | (filters.TEXT & ~filters.COMMAND), phone_step)],
        CATEGORY: [MessageHandler(filters.TEXT & ~filters.COMMAND, category_step)],
        FACILITY: [MessageHandler(filters.TEXT & ~filters.COMMAND, facility_step)],
        DETAILS: [MessageHandler(filters.TEXT & ~filters.COMMAND, details_step)],
        ATTACHMENT: [MessageHandler(filters.PHOTO | filters.Document.ALL | filters.VIDEO | (filters.TEXT & ~filters.COMMAND), attachment_step)],
        CONFIRM: [MessageHandler(filters.TEXT & ~filters.COMMAND, confirm_step)],
    }, fallbacks=[CommandHandler("cancel", cancel)], name="intake", persistent=False)
    review_conv = ConversationHandler(entry_points=[CallbackQueryHandler(review_callback, pattern=r"^review:TTB-")], states={
        REVIEW_COMMENT: [MessageHandler(filters.TEXT & ~filters.COMMAND, review_comment_step)],
        REVIEW_FILE: [MessageHandler(filters.PHOTO | filters.Document.ALL | filters.VIDEO | (filters.TEXT & ~filters.COMMAND), review_file_step)],
    }, fallbacks=[CommandHandler("cancel", review_cancel)], name="review", persistent=False)
    app.add_handler(CommandHandler("start", start))
    app.add_handler(CommandHandler("jarayonda", set_in_progress))
    app.add_handler(CommandHandler("haletildi", set_resolved))
    app.add_handler(CommandHandler("statistika", statistics))
    app.add_handler(CommandHandler("excel", excel_report))
    app.add_handler(review_conv)
    app.add_handler(CallbackQueryHandler(complaints_page_callback, pattern=r"^complaints:\d+$"))
    app.add_handler(CallbackQueryHandler(complaint_detail_callback, pattern=r"^complaint:TTB-"))
    app.add_handler(CallbackQueryHandler(reply_file_callback, pattern=r"^replyfile:TTB-"))
    app.add_handler(intake_conv)
    app.add_handler(MessageHandler(filters.Regex("^🔎 Murojaat holatini tekshirish$"), status_menu))
    app.add_handler(MessageHandler(filters.Regex("^☎️ Bog'lanish$"), contact))
    app.add_handler(MessageHandler(filters.Regex("^📊 Statistika$"), statistics))
    app.add_handler(MessageHandler(filters.Regex("^📥 Excel hisobot$"), excel_report))
    app.add_handler(MessageHandler(filters.Regex("^📬 Murojaatlar$"), complaints_menu))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, status_lookup))
    app.run_polling()

if __name__ == "__main__":
    main()
