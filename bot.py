import os
import io
import json
import logging
from datetime import datetime, timedelta

from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup
from telegram.ext import (
    Application, CommandHandler, MessageHandler,
    CallbackQueryHandler, ContextTypes, filters
)

from database import (
    save_data, get_day_status, get_day_data,
    save_journal, get_journal, get_all_days, get_incomplete_days
)
from gemini_engine import generate_journals
from excel_builder import build_excel
from file_parser import parse_file

logging.basicConfig(level=logging.INFO, format="%(asctime)s - %(levelname)s - %(message)s")
logger = logging.getLogger(__name__)

BOT_TOKEN   = os.getenv("BOT_TOKEN",   "8654904250:AAFJt5kO442YJErLIi5s6swT1eVs8BOf36c")

# حالة مؤقتة للمستخدم بين الخطوات
user_state: dict = {}

# ───────────────── /start ─────────────────
async def cmd_start(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "👋 *أهلاً بك في بوت القيود اليومية*\n"
        "مؤسسة باعبدالرحمن للألعاب\n\n"
        "📤 أرسل ملف Excel وسأسألك عن نوعه وتاريخه\n\n"
        "📋 *الأوامر:*\n"
        "`/status 2026-02-05` — حالة يوم\n"
        "`/generate 2026-02-05` — توليد قيود\n"
        "`/days` — كل الأيام المحفوظة\n"
        "`/help` — المساعدة",
        parse_mode="Markdown"
    )

# ───────────────── /help ─────────────────
async def cmd_help(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "📖 *دليل الاستخدام*\n\n"
        "*رفع بيانات:*\n"
        "أرسل ملف Excel → اختر النوع → اختر التاريخ\n\n"
        "*مراجعة يوم:*\n"
        "`/status 2026-02-05`\n\n"
        "*توليد القيود:*\n"
        "`/generate 2026-02-05`\n\n"
        "*كل الأيام:*\n"
        "`/days`\n\n"
        "💡 ترفع مبيعات اليوم، وبعد يومين ترفع المصروفات — البوت يجمعهم تلقائياً!",
        parse_mode="Markdown"
    )

# ───────────────── استقبال ملف ─────────────────
async def handle_document(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    doc = update.message.document
    if not doc.file_name.lower().endswith((".xlsx", ".xls")):
        await update.message.reply_text("❌ أرسل ملف Excel فقط (.xlsx أو .xls)")
        return

    file = await doc.get_file()
    file_bytes = bytes(await file.download_as_bytearray())

    uid = update.effective_user.id
    user_state[uid] = {"file_bytes": file_bytes, "file_name": doc.file_name, "step": "type"}

    kb = [
        [InlineKeyboardButton("📈 مبيعات",   callback_data="type_مبيعات"),
         InlineKeyboardButton("💸 مصروفات", callback_data="type_مصروفات")],
        [InlineKeyboardButton("🏦 كشف بنك", callback_data="type_بنك")]
    ]
    await update.message.reply_text(
        f"✅ استلمت: `{doc.file_name}`\n\nإيش نوع البيانات؟",
        reply_markup=InlineKeyboardMarkup(kb),
        parse_mode="Markdown"
    )

# ───────────────── الأزرار ─────────────────
async def handle_callback(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    uid   = update.effective_user.id
    data  = query.data

    # ── اختيار نوع الملف ──
    if data.startswith("type_"):
        if uid not in user_state:
            await query.edit_message_text("❌ انتهت الجلسة، أعد رفع الملف")
            return
        user_state[uid]["data_type"] = data.replace("type_", "")
        user_state[uid]["step"] = "date"

        today     = datetime.now().strftime("%Y-%m-%d")
        yesterday = (datetime.now() - timedelta(days=1)).strftime("%Y-%m-%d")
        kb = [
            [InlineKeyboardButton(f"اليوم ({today})",    callback_data=f"date_{today}"),
             InlineKeyboardButton(f"أمس ({yesterday})", callback_data=f"date_{yesterday}")],
            [InlineKeyboardButton("✏️ تاريخ آخر",        callback_data="date_custom")]
        ]
        await query.edit_message_text(
            f"النوع: *{user_state[uid]['data_type']}*\n\nما تاريخ هذه البيانات؟",
            reply_markup=InlineKeyboardMarkup(kb),
            parse_mode="Markdown"
        )

    # ── اختيار تاريخ ──
    elif data.startswith("date_"):
        if uid not in user_state:
            await query.edit_message_text("❌ انتهت الجلسة، أعد رفع الملف")
            return
        if data == "date_custom":
            user_state[uid]["step"] = "custom_date"
            await query.edit_message_text("✏️ اكتب التاريخ:\n`YYYY-MM-DD`\nمثال: `2026-02-05`", parse_mode="Markdown")
            return
        await _process_upload(query.message, uid, data.replace("date_", ""))

    # ── توليد مباشر من زر ──
    elif data.startswith("gen_"):
        await _run_generate(query.message, data.replace("gen_", ""))

# ───────────────── نص عادي (تاريخ مخصص) ─────────────────
async def handle_text(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    uid  = update.effective_user.id
    text = update.message.text.strip()

    if uid in user_state and user_state[uid].get("step") == "custom_date":
        try:
            datetime.strptime(text, "%Y-%m-%d")
            await _process_upload(update.message, uid, text)
        except ValueError:
            await update.message.reply_text("❌ صيغة خاطئة، استخدم: `YYYY-MM-DD`", parse_mode="Markdown")
    else:
        await update.message.reply_text("أرسل ملف Excel أو استخدم الأوامر.\n/help للمساعدة")

# ───────────────── معالجة رفع الملف ─────────────────
async def _process_upload(message, uid: int, date_val: str):
    state = user_state.pop(uid, None)
    if not state:
        await message.reply_text("❌ انتهت الجلسة، أعد رفع الملف")
        return

    parsed = parse_file(state["file_bytes"], state["data_type"])
    if parsed.get("error") or parsed.get("count", 0) == 0:
        await message.reply_text(f"❌ خطأ في قراءة الملف:\n{parsed.get('error','الملف فارغ')}")
        return

    save_data(date_val, state["data_type"], state["file_name"], parsed)

    status = get_day_status(date_val)
    status_text = _format_status(date_val, status)

    kb = []
    if len(status) >= 2:
        kb = [[InlineKeyboardButton(f"⚡ توليد قيود {date_val}", callback_data=f"gen_{date_val}")]]

    await message.reply_text(
        f"✅ تم حفظ *{state['data_type']}* بتاريخ `{date_val}`\n"
        f"عدد الصفوف: {parsed['count']}\n\n{status_text}",
        parse_mode="Markdown",
        reply_markup=InlineKeyboardMarkup(kb) if kb else None
    )

# ───────────────── /status ─────────────────
async def cmd_status(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    date_val = ctx.args[0] if ctx.args else (datetime.now() - timedelta(days=1)).strftime("%Y-%m-%d")
    try:
        datetime.strptime(date_val, "%Y-%m-%d")
    except ValueError:
        await update.message.reply_text("❌ مثال: `/status 2026-02-05`", parse_mode="Markdown")
        return

    status = get_day_status(date_val)
    kb = [[InlineKeyboardButton(f"⚡ توليد {date_val}", callback_data=f"gen_{date_val}")]] if status else []
    await update.message.reply_text(
        _format_status(date_val, status),
        parse_mode="Markdown",
        reply_markup=InlineKeyboardMarkup(kb) if kb else None
    )

# ───────────────── /generate ─────────────────
async def cmd_generate(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    date_val = ctx.args[0] if ctx.args else (datetime.now() - timedelta(days=1)).strftime("%Y-%m-%d")
    await _run_generate(update.message, date_val)

async def _run_generate(message, date_val: str):
    try:
        datetime.strptime(date_val, "%Y-%m-%d")
    except ValueError:
        await message.reply_text("❌ تاريخ غير صحيح")
        return

    day_data = get_day_data(date_val)
    if not day_data:
        await message.reply_text(f"❌ لا توجد بيانات لتاريخ `{date_val}`\nارفع ملف Excel أولاً", parse_mode="Markdown")
        return

    wait = await message.reply_text(
        f"⏳ جاري توليد قيود `{date_val}`...\n"
        f"البيانات: {', '.join(day_data.keys())}\nلحظة...",
        parse_mode="Markdown"
    )

    try:
        journals_data = generate_journals(date_val, day_data)
        excel_bytes   = build_excel(journals_data)
        summary       = journals_data.get("summary", "")
        save_journal(date_val, journals_data, summary)

        await wait.delete()
        await message.reply_document(
            document=io.BytesIO(excel_bytes),
            filename=f"{date_val}_قيود_يومية.xlsx",
            caption=(
                f"✅ *قيود {date_val} جاهزة!*\n\n"
                f"📊 عدد القيود: {len(journals_data.get('journals', []))}\n"
                f"📝 {summary}\n\n"
                f"البيانات: {', '.join(day_data.keys())}"
            ),
            parse_mode="Markdown"
        )
    except Exception as e:
        await wait.delete()
        logger.error(f"Generate error: {e}")
        await message.reply_text(f"❌ خطأ في التوليد:\n{e}")

# ───────────────── /days ─────────────────
async def cmd_days(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    days = get_all_days()
    if not days:
        await update.message.reply_text("لا توجد بيانات بعد.\nارفع ملف Excel للبدء")
        return

    lines = ["📅 *الأيام المحفوظة:*\n"]
    for d in days:
        icon  = "✅" if d["generated"] else "⏳"
        types = ", ".join(d["types"])
        lines.append(f"{icon} `{d['date']}` — {types}")
    lines.append("\n✅ تم التوليد | ⏳ لم يتم بعد")
    await update.message.reply_text("\n".join(lines), parse_mode="Markdown")

# ───────────────── تنسيق الحالة ─────────────────
def _format_status(date_val: str, status: dict) -> str:
    lines = [f"📅 *حالة يوم {date_val}:*\n"]
    for t in ["مبيعات", "مصروفات", "بنك"]:
        if t in status:
            lines.append(f"✅ *{t}:* {status[t]['file']}")
        else:
            lines.append(f"⬜ *{t}:* لم يُرفع")
    lines.append(f"\n{'🎯 جاهز للتوليد' if len(status) >= 2 else '⏳ ناقص بيانات'}")
    return "\n".join(lines)

# ───────────────── Main ─────────────────
def main():
    app = Application.builder().token(BOT_TOKEN).build()

    app.add_handler(CommandHandler("start",    cmd_start))
    app.add_handler(CommandHandler("help",     cmd_help))
    app.add_handler(CommandHandler("status",   cmd_status))
    app.add_handler(CommandHandler("generate", cmd_generate))
    app.add_handler(CommandHandler("days",     cmd_days))
    app.add_handler(MessageHandler(filters.Document.ALL, handle_document))
    app.add_handler(CallbackQueryHandler(handle_callback))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_text))

    logger.info("🤖 البوت شغال...")
    app.run_polling(allowed_updates=Update.ALL_TYPES)

if __name__ == "__main__":
    main()
