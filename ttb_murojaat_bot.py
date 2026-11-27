import os
import re
import sqlite3
import logging
import asyncio
from io import BytesIO
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from telegram import Update, ReplyKeyboardMarkup, KeyboardButton, ReplyKeyboardRemove
from telegram.ext import (Application, CommandHandler, MessageHandler, ConversationHandler,
                          ContextTypes, filters)

# Set these in Windows CMD before starting the bot:
# set "BOT_TOKEN=YOUR_NEW_TOKEN"
# Railway Variables:
# BOT_TOKEN=...
# ADMIN_CHAT_IDS=5183129765
# STATS_CHAT_IDS=33001188,1164842587,393545535,685678037,5183129765
# NOTIFY_CHAT_IDS=33001188,1164842587,393545535,685678037,5183129765
TOKEN = os.environ.get("BOT_TOKEN", "").strip()
ADMIN_IDS = [int(x.strip()) for x in os.environ.get("ADMIN_CHAT_IDS", "5183129765").split(",") if x.strip()]
STATS_IDS = [int(x.strip()) for x in os.environ.get(
    "STATS_CHAT_IDS", "33001188,1164842587,393545535,685678037,5183129765"
).split(",") if x.strip()]
NOTIFY_IDS = [int(x.strip()) for x in os.environ.get(
    "NOTIFY_CHAT_IDS", "33001188,1164842587,393545535,685678037,5183129765"
).split(",") if x.strip()]
DB_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "ttb_murojaatlar.db")

NAME, PHONE, CATEGORY, FACILITY, DETAILS, ATTACHMENT, CONFIRM = range(7)
logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")

def main_menu_for(user_id):
    rows = [["✍️ Murojaat yuborish"], ["🔎 Murojaat holatini tekshirish"], ["☎️ Bog'lanish"]]
    if user_id in STATS_IDS:
        rows.append(["📊 Statistika", "📥 Excel hisobot"])
    return ReplyKeyboardMarkup(rows, resize_keyboard=True)

MAIN_MENU = ReplyKeyboardMarkup(
    [["✍️ Murojaat yuborish"], ["🔎 Murojaat holatini tekshirish"], ["☎️ Bog'lanish"]],
    resize_keyboard=True
)
CATEGORIES = ReplyKeyboardMarkup([
    ["Tibbiy xizmat sifati", "Shifokor/xodim yuzasidan"],
    ["Shifoxona/poliklinika faoliyati", "Dori-darmon masalasi"],
    ["Taklif", "Shikoyat"], ["Boshqa"]
], resize_keyboard=True, one_time_keyboard=True)

ADDRESS = "Sherobod tumani, Galaguzar MFY, Gulzor ko'chasi, 8-uy"
PHONES = ["+998 55 452 72 92", "+998 90 926 30 37", "+998 94 460 08 08"]


def db_connect():
    conn = sqlite3.connect(DB_PATH)
    conn.execute("""CREATE TABLE IF NOT EXISTS complaints (
        ticket TEXT PRIMARY KEY,
        owner_id INTEGER NOT NULL,
        name TEXT NOT NULL,
        phone TEXT NOT NULL,
        category TEXT NOT NULL,
        facility TEXT NOT NULL,
        details TEXT NOT NULL,
        status TEXT NOT NULL,
        created_at TEXT NOT NULL,
        updated_at TEXT NOT NULL
    )""")
    conn.commit()
    return conn


def save_complaint(ticket, owner_id, d):
    now = datetime.now().strftime("%d.%m.%Y %H:%M:%S")
    with db_connect() as conn:
        conn.execute("INSERT INTO complaints VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
                     (ticket, owner_id, d['name'], d['phone'], d['category'], d['facility'],
                      d['details'], "Qabul qilindi", now, now))


def get_complaint(ticket):
    with db_connect() as conn:
        return conn.execute("SELECT ticket, owner_id, status, created_at, updated_at FROM complaints WHERE ticket=?",
                            (ticket,)).fetchone()


def update_complaint_status(ticket, new_status):
    now = datetime.now().strftime("%d.%m.%Y %H:%M:%S")
    with db_connect() as conn:
        cur = conn.execute("UPDATE complaints SET status=?, updated_at=? WHERE ticket=?",
                           (new_status, now, ticket))
        return cur.rowcount > 0


def get_statistics():
    with db_connect() as conn:
        total = conn.execute("SELECT COUNT(*) FROM complaints").fetchone()[0]
        statuses = conn.execute("SELECT status, COUNT(*) FROM complaints GROUP BY status").fetchall()
        categories = conn.execute("SELECT category, COUNT(*) FROM complaints GROUP BY category ORDER BY COUNT(*) DESC").fetchall()
        recent = conn.execute("SELECT ticket, created_at, name, phone, category, facility, details, status, updated_at FROM complaints ORDER BY created_at DESC").fetchall()
    return total, dict(statuses), categories, recent


def build_excel_report():
    total, statuses, categories, records = get_statistics()
    wb = Workbook()
    ws = wb.active
    ws.title = "Umumiy statistika"
    ws.append(["Ko'rsatkich", "Soni"])
    ws.append(["Jami murojaatlar", total])
    for status in ["Qabul qilindi", "Jarayonda", "Hal etildi"]:
        ws.append([status, statuses.get(status, 0)])
    ws.append([])
    ws.append(["Murojaat yo'nalishi", "Soni"])
    for category, count in categories:
        ws.append([category, count])
    detail = wb.create_sheet("Murojaatlar")
    headers = ["Murojaat ID", "Sana", "F.I.Sh.", "Telefon", "Yo'nalish", "Muassasa", "Mazmuni", "Holati", "Oxirgi yangilanish"]
    detail.append(headers)
    for row in records:
        detail.append(list(row))
    for sheet in wb.worksheets:
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        for cell in sheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="1F4E78")
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for column in sheet.columns:
            letter = column[0].column_letter
            max_len = max((len(str(c.value or "")) for c in column), default=10)
            sheet.column_dimensions[letter].width = min(max(max_len + 2, 14), 45)
        for row in sheet.iter_rows():
            for cell in row:
                cell.alignment = Alignment(vertical="top", wrap_text=True)
    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output


async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data.pop("awaiting_ticket", None)
    await update.message.reply_text(
        "🏥 Sherobod tuman tibbiyot birlashmasining murojaat botiga xush kelibsiz!\n\n"
        "Murojaat yuborish, murojaat holatini tekshirish yoki aloqa ma'lumotlarini ko'rish uchun menyudan tanlang.",
        reply_markup=main_menu_for(update.effective_user.id))
    return ConversationHandler.END


async def begin(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data.clear()
    await update.message.reply_text("Ism-familiyangizni kiriting:", reply_markup=ReplyKeyboardRemove())
    return NAME


async def name_step(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data['name'] = update.message.text.strip()
    await update.message.reply_text(
        "Telefon raqamingizni kiriting yoki tugma orqali ulashing:",
        reply_markup=ReplyKeyboardMarkup([[KeyboardButton("📱 Telefon raqamni yuborish", request_contact=True)]],
                                         resize_keyboard=True, one_time_keyboard=True))
    return PHONE


async def phone_step(update: Update, context: ContextTypes.DEFAULT_TYPE):
    contact_obj = update.message.contact
    context.user_data['phone'] = contact_obj.phone_number if contact_obj and contact_obj.phone_number else update.message.text.strip()
    await update.message.reply_text("Murojaat yo'nalishini tanlang:", reply_markup=CATEGORIES)
    return CATEGORY


async def category_step(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data['category'] = update.message.text.strip()
    await update.message.reply_text(
        "Qaysi tibbiyot muassasasi yoki bo'limga tegishli? (Noma'lum bo'lsa ‘Bilmayman’ deb yozing)",
        reply_markup=ReplyKeyboardRemove())
    return FACILITY


async def facility_step(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data['facility'] = update.message.text.strip()
    await update.message.reply_text("Murojaatingiz mazmunini batafsil yozing:")
    return DETAILS


async def details_step(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data['details'] = update.message.text.strip()
    await update.message.reply_text(
        "Murojaatingizga foto, hujjat yoki video qo'shishingiz mumkin. Qo'shmasangiz ‘O'tkazib yuborish’ tugmasini bosing.",
        reply_markup=ReplyKeyboardMarkup([["⏭ O'tkazib yuborish"]], resize_keyboard=True, one_time_keyboard=True))
    return ATTACHMENT


async def attachment_step(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if update.message.text and update.message.text.startswith("⏭"):
        context.user_data['attachment'] = None
    elif update.message.photo:
        context.user_data['attachment'] = ('photo', update.message.photo[-1].file_id)
    elif update.message.document:
        context.user_data['attachment'] = ('document', update.message.document.file_id)
    elif update.message.video:
        context.user_data['attachment'] = ('video', update.message.video.file_id)
    else:
        await update.message.reply_text("Foto, hujjat yoki video yuboring, yoxud ‘O'tkazib yuborish’ni bosing.")
        return ATTACHMENT
    d = context.user_data
    summary = ("📋 Murojaat ma'lumotlari:\n\n"
               f"👤 F.I.Sh.: {d['name']}\n📞 Telefon: {d['phone']}\n"
               f"📌 Yo'nalish: {d['category']}\n🏥 Muassasa: {d['facility']}\n\n"
               f"📝 Mazmuni:\n{d['details']}\n\nMa'lumotlarni tekshirib, yuborishni tasdiqlang.")
    await update.message.reply_text(summary, reply_markup=ReplyKeyboardMarkup(
        [["✅ Yuborish", "❌ Bekor qilish"]], resize_keyboard=True, one_time_keyboard=True))
    return CONFIRM


async def confirm_step(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if update.message.text == "❌ Bekor qilish":
        context.user_data.clear()
        await update.message.reply_text("Murojaat bekor qilindi.", reply_markup=main_menu_for(update.effective_user.id))
        return ConversationHandler.END
    if update.message.text != "✅ Yuborish":
        await update.message.reply_text("‘Yuborish’ yoki ‘Bekor qilish’ni tanlang.")
        return CONFIRM

    d = context.user_data
    ticket = "TTB-" + datetime.now().strftime("%Y%m%d-%H%M%S-%f")[:19]
    msg = (f"🆕 YANGI TTB MUROJAATI\n🆔 {ticket}\n\n👤 F.I.Sh.: {d['name']}\n📞 Telefon: {d['phone']}\n"
           f"📌 Yo'nalish: {d['category']}\n🏥 Muassasa: {d['facility']}\n\n📝 Murojaat:\n{d['details']}\n\n"
           f"🕒 {datetime.now().strftime('%d.%m.%Y %H:%M')}\n👥 Telegram: @{update.effective_user.username or 'username mavjud emas'}\n"
           f"🔢 Telegram user ID: {update.effective_user.id}\n\nHolatni o'zgartirish: /jarayonda {ticket} yoki /haletildi {ticket}")

    # Store the complaint before attempting delivery so its reference can be checked later.
    save_complaint(ticket, update.effective_user.id, d)

    async def deliver(admin_id: int):
        await context.bot.send_message(chat_id=admin_id, text=msg)
        att = d.get('attachment')
        if att:
            kind, file_id = att
            caption = f"📎 Ilova — {ticket}"
            if kind == 'photo':
                await context.bot.send_photo(chat_id=admin_id, photo=file_id, caption=caption)
            elif kind == 'document':
                await context.bot.send_document(chat_id=admin_id, document=file_id, caption=caption)
            elif kind == 'video':
                await context.bot.send_video(chat_id=admin_id, video=file_id, caption=caption)

    results = await asyncio.gather(*(deliver(chat_id) for chat_id in NOTIFY_IDS), return_exceptions=True)
    delivered = sum(not isinstance(result, Exception) for result in results)
    for admin_id, result in zip(NOTIFY_IDS, results):
        if isinstance(result, Exception):
            logging.error("Failed to deliver %s to admin %s: %r", ticket, admin_id, result)

    if delivered == 0:
        await update.message.reply_text(
            f"Murojaatingiz ro'yxatga olindi: {ticket}, ammo mas'ullarga yuborishda texnik xatolik yuz berdi. Iltimos, TTB bilan telefon orqali bog'laning.",
            reply_markup=main_menu_for(update.effective_user.id))
    else:
        # Deliberately do not disclose the number of recipient accounts to the applicant.
        await update.message.reply_text(
            f"✅ Murojaatingiz mas'ul xodimlarga yetkazildi va ro'yxatga olindi.\n\n🆔 Murojaat raqami: {ticket}\n"
            "Murojaat holatini istalgan vaqtda bot menyusidan tekshirishingiz mumkin.",
            reply_markup=main_menu_for(update.effective_user.id))
    context.user_data.clear()
    return ConversationHandler.END


async def status_menu(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data['awaiting_ticket'] = True
    await update.message.reply_text("Murojaat holatini tekshirish uchun TTB- bilan boshlanuvchi murojaat ID raqamingizni yuboring.",
                                    reply_markup=ReplyKeyboardRemove())


async def status_lookup(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not context.user_data.get('awaiting_ticket'):
        return
    ticket = update.message.text.strip().upper()
    context.user_data.pop('awaiting_ticket', None)
    if not re.fullmatch(r"TTB-\d{8}-\d{6}-\d{4}", ticket):
        await update.message.reply_text("ID formati noto'g'ri. Masalan: TTB-20261126-163000-1234", reply_markup=main_menu_for(update.effective_user.id))
        return
    record = get_complaint(ticket)
    if not record or record[1] != update.effective_user.id:
        await update.message.reply_text("Bu ID bo'yicha murojaat topilmadi. ID raqamini tekshirib qayta urinib ko'ring.", reply_markup=main_menu_for(update.effective_user.id))
        return
    _, _, status_value, created_at, updated_at = record
    await update.message.reply_text(
        f"🔎 Murojaat holati\n\n🆔 {ticket}\n📌 Holati: {status_value}\n🕒 Qabul qilingan: {created_at}\n🔄 Oxirgi yangilanish: {updated_at}",
        reply_markup=main_menu_for(update.effective_user.id))


async def set_in_progress(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if update.effective_user.id not in ADMIN_IDS:
        return
    if not context.args:
        await update.message.reply_text("Foydalanish: /jarayonda TTB-YYYYMMDD-HHMMSS-XXXX")
        return
    ticket = context.args[0].upper()
    if update_complaint_status(ticket, "Jarayonda"):
        await update.message.reply_text(f"{ticket} holati ‘Jarayonda’ deb yangilandi.")
        await notify_owner(context, ticket, "Jarayonda")
    else:
        await update.message.reply_text("Bunday murojaat ID topilmadi.")


async def set_resolved(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if update.effective_user.id not in ADMIN_IDS:
        return
    if not context.args:
        await update.message.reply_text("Foydalanish: /haletildi TTB-YYYYMMDD-HHMMSS-XXXX")
        return
    ticket = context.args[0].upper()
    if update_complaint_status(ticket, "Hal etildi"):
        await update.message.reply_text(f"{ticket} holati ‘Hal etildi’ deb yangilandi.")
        await notify_owner(context, ticket, "Hal etildi")
    else:
        await update.message.reply_text("Bunday murojaat ID topilmadi.")


async def notify_owner(context, ticket, new_status):
    record = get_complaint(ticket)
    if record:
        try:
            await context.bot.send_message(record[1], f"📢 {ticket} murojaatingiz holati yangilandi: {new_status}.")
        except Exception as exc:
            logging.warning("Could not notify applicant for %s: %r", ticket, exc)


async def statistics(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if update.effective_user.id not in STATS_IDS:
        await update.message.reply_text("Bu bo'limdan foydalanish uchun ruxsat yo'q.")
        return
    total, statuses, categories, _ = get_statistics()
    lines = [
        "📊 MUROJAATLAR STATISTIKASI",
        "",
        f"📌 Jami murojaatlar: {total}",
        f"🆕 Qabul qilingan: {statuses.get('Qabul qilindi', 0)}",
        f"⏳ Jarayonda: {statuses.get('Jarayonda', 0)}",
        f"✅ Hal etilgan: {statuses.get('Hal etildi', 0)}",
        "",
        "📂 Yo'nalishlar kesimida:"
    ]
    if categories:
        lines.extend(f"• {category}: {count}" for category, count in categories)
    else:
        lines.append("Hozircha murojaatlar mavjud emas.")
    await update.message.reply_text("\n".join(lines), reply_markup=main_menu_for(update.effective_user.id))


async def excel_report(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if update.effective_user.id not in STATS_IDS:
        await update.message.reply_text("Bu bo'limdan foydalanish uchun ruxsat yo'q.")
        return
    file_obj = build_excel_report()
    file_obj.name = f"TTB_murojaatlar_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    await update.message.reply_document(document=file_obj, caption="📊 TTB murojaatlari bo'yicha Excel hisoboti.",
                                        reply_markup=main_menu_for(update.effective_user.id))


async def contact(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "☎️ TTB bilan bog'lanish\n\n"
        f"📍 Manzil: {ADDRESS}\n\n"
        "📞 Telefon raqamlari:\n" + "\n".join(PHONES),
        reply_markup=main_menu_for(update.effective_user.id))


async def cancel(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data.clear()
    await update.message.reply_text("Jarayon bekor qilindi.", reply_markup=main_menu_for(update.effective_user.id))
    return ConversationHandler.END


def main():
    if not TOKEN or not ADMIN_IDS:
        raise RuntimeError("BOT_TOKEN va ADMIN_CHAT_IDS environment variables kiritilishi shart")
    if len(ADMIN_IDS) != 1 or ADMIN_IDS[0] != 5183129765:
        raise RuntimeError("ADMIN_CHAT_IDS faqat 5183129765 bo'lishi kerak")
    db_connect().close()
    app = Application.builder().token(TOKEN).build()
    conv = ConversationHandler(
        entry_points=[MessageHandler(filters.Regex("^✍️ Murojaat yuborish$"), begin)],
        states={
            NAME: [MessageHandler(filters.TEXT & ~filters.COMMAND, name_step)],
            PHONE: [MessageHandler(filters.CONTACT | (filters.TEXT & ~filters.COMMAND), phone_step)],
            CATEGORY: [MessageHandler(filters.TEXT & ~filters.COMMAND, category_step)],
            FACILITY: [MessageHandler(filters.TEXT & ~filters.COMMAND, facility_step)],
            DETAILS: [MessageHandler(filters.TEXT & ~filters.COMMAND, details_step)],
            ATTACHMENT: [MessageHandler(filters.PHOTO | filters.Document.ALL | filters.VIDEO | (filters.TEXT & ~filters.COMMAND), attachment_step)],
            CONFIRM: [MessageHandler(filters.TEXT & ~filters.COMMAND, confirm_step)],
        },
        fallbacks=[CommandHandler("cancel", cancel)],
    )
    app.add_handler(CommandHandler("start", start))
    app.add_handler(CommandHandler("jarayonda", set_in_progress))
    app.add_handler(CommandHandler("haletildi", set_resolved))
    app.add_handler(CommandHandler("statistika", statistics))
    app.add_handler(CommandHandler("excel", excel_report))
    app.add_handler(conv)
    app.add_handler(MessageHandler(filters.Regex("^🔎 Murojaat holatini tekshirish$"), status_menu))
    app.add_handler(MessageHandler(filters.Regex("^☎️ Bog'lanish$"), contact))
    app.add_handler(MessageHandler(filters.Regex("^📊 Statistika$"), statistics))
    app.add_handler(MessageHandler(filters.Regex("^📥 Excel hisobot$"), excel_report))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, status_lookup))
    app.run_polling()


if __name__ == "__main__":
    main()
