import os
import io
import logging
from datetime import datetime, timedelta

from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup
from telegram.ext import (
    Application, CommandHandler, MessageHandler,
    CallbackQueryHandler, ContextTypes, filters
)

from database import save_data, get_day_status, get_day_data, save_journal, get_all_days
from gemini_engine import generate_journals, parse_whatsapp_text
from excel_builder import build_excel
from file_parser import parse_file

logging.basicConfig(level=logging.INFO, format="%(asctime)s - %(levelname)s - %(message)s")
logger = logging.getLogger(__name__)

BOT_TOKEN = os.getenv("BOT_TOKEN", "8654904250:AAFJt5kO442YJErLIi5s6swT1eVs8BOf36c")
user_state: dict = {}

async def cmd_start(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "👋 *بوت القيود اليومية*\n"
        "_مؤسسة باعبدالرحمن للألعاب_\n\n"
        "📥 *طريقتان لإدخال البيانات:*\n\n"
        "1️⃣ أرسل ملف Excel مباشرة\n"
        "2️⃣ انسخ نص من واتساب وأرسله بعد الأمر\n\n"
        "📋 *الأوامر:*\n"
        "`/sales` — إدخال مبيعات\n"
        "`/expenses` — إدخال مصروفات\n"
        "`/bank` — إدخال كشف بنك\n"
        "`/status 2026-03-24` — حالة يوم\n"
        "`/generate 2026-03-24` — توليد قيود\n"
        "`/days` — كل الأيام\n"
        "`/help` — المساعدة",
        parse_mode="Markdown"
    )

async def cmd_help(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "📖 *دليل الاستخدام*\n\n"
        "*طريقة 1 — ملف Excel:*\n"
        "أرسل الملف ← اختر النوع ← اختر التاريخ\n\n"
        "*طريقة 2 — نص واتساب:*\n"
        "اكتب الأمر ثم انسخ النص وأرسله\n\n"
        "*مثال مبيعات:*\n"
        "`/sales`\n"
        "الألعاب شبكة 1500 نقدي 300\n"
        "الورد شبكة 800 نقدي 200\n"
        "جدة شبكة 2000 نقدي 500\n\n"
        "*مثال مصروفات:*\n"
        "`/expenses`\n"
        "سهيل كهربا 250 شامل ضريبة\n"
        "أيمن ماية 50\n"
        "خالد قرطاسيه 80\n\n"
        "`/generate 2026-03-24` — توليد القيود",
        parse_mode="Markdown"
    )

async def cmd_sales(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    uid = update.effective_user.id
    user_state[uid] = {"step": "waiting_text", "data_type": "مبيعات"}
    await update.message.reply_text(
        "📈 *إدخال مبيعات*\n\n"
        "انسخ بيانات المبيعات من واتساب وأرسلها الآن\n"
        "أو أرسل ملف Excel مباشرة\n\n"
        "_مثال:_\n"
        "الألعاب شبكة 1500 نقدي 300\n"
        "الورد شبكة 800 نقدي 200\n"
        "التحف شبكة 1200\n"
        "جدة شبكة 2000 نقدي 500 متجر 100\n"
        "الرياض شبكة 3000 نقدي 800",
        parse_mode="Markdown"
    )

async def cmd_expenses(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    uid = update.effective_user.id
    user_state[uid] = {"step": "waiting_text", "data_type": "مصروفات"}
    await update.message.reply_text(
        "💸 *إدخال مصروفات*\n\n"
        "انسخ بيانات المصروفات وأرسلها الآن\n"
        "أو أرسل ملف Excel مباشرة\n\n"
        "_مثال:_\n"
        "سهيل كهربا 250 شامل ضريبة\n"
        "سهيل ماية 50\n"
        "أيمن صيانه سياره 300 شامل\n"
        "خالد قرطاسيه 80\n"
        "خالد نظافه 120 شامل ضريبة",
        parse_mode="Markdown"
    )

async def cmd_bank(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    uid = update.effective_user.id
    user_state[uid] = {"step": "waiting_text", "data_type": "بنك"}
    await update.message.reply_text(
        "🏦 *إدخال كشف بنك*\n\n"
        "انسخ حركات البنك وأرسلها الآن\n"
        "أو أرسل ملف Excel مباشرة\n\n"
        "_مثال:_\n"
        "إيداع 5000 من الألعاب\n"
        "إيداع 3200 من التحف\n"
        "إيداع 2800 من جدة",
        parse_mode="Markdown"
    )

async def handle_text(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    uid  = update.effective_user.id
    text = update.message.text.strip()
    state = user_state.get(uid, {})

    if state.get("step") == "custom_date":
        try:
            datetime.strptime(text, "%Y-%m-%d")
            await _process_upload(update.message, uid, text)
        except ValueError:
            await update.message.reply_text("❌ استخدم الصيغة: `YYYY-MM-DD`\nمثال: `2026-03-24`", parse_mode="Markdown")
        return

    if state.get("step") == "waiting_text":
        data_type = state["data_type"]
        user_state.pop(uid, None)
        wait = await update.message.reply_text(f"⏳ جاري تحليل {data_type}...")
        try:
            parsed = parse_whatsapp_text(text, data_type)
            await wait.delete()
            if not parsed or parsed.get("count", 0) == 0:
                await update.message.reply_text(
                    "❌ ما قدرت أفهم البيانات\n\n"
                    "جرب صيغة أوضح أو أرسل ملف Excel"
                )
                return

            today     = datetime.now().strftime("%Y-%m-%d")
            yesterday = (datetime.now() - timedelta(days=1)).strftime("%Y-%m-%d")
            user_state[uid] = {"step": "date_for_text", "data_type": data_type, "parsed": parsed, "file_name": f"نص_{data_type}"}
            kb = [
                [InlineKeyboardButton(f"اليوم ({today})",    callback_data=f"date_{today}"),
                 InlineKeyboardButton(f"أمس ({yesterday})", callback_data=f"date_{yesterday}")],
                [InlineKeyboardButton("✏️ تاريخ آخر", callback_data="date_custom")]
            ]
            await update.message.reply_text(
                f"✅ تم التحليل\n*{data_type}:* {parsed.get('summary','')}\n\nما تاريخ هذه البيانات؟",
                reply_markup=InlineKeyboardMarkup(kb),
                parse_mode="Markdown"
            )
        except Exception as e:
            await wait.delete()
            logger.error(f"Text parse error: {e}")
            await update.message.reply_text(f"❌ خطأ:\n{e}")
        return

    await update.message.reply_text(
        "💡 استخدم:\n`/sales` — مبيعات\n`/expenses` — مصروفات\n`/bank` — بنك\n\nأو أرسل ملف Excel مباشرة",
        parse_mode="Markdown"
    )

async def handle_document(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    doc = update.message.document
    if not doc.file_name.lower().endswith((".xlsx", ".xls")):
        await update.message.reply_text("❌ أرسل ملف Excel فقط (.xlsx أو .xls)")
        return
    file = await doc.get_file()
    file_bytes = bytes(await file.download_as_bytearray())
    uid = update.effective_user.id
    user_state[uid] = {"step": "type", "file_bytes": file_bytes, "file_name": doc.file_name}
    kb = [
        [InlineKeyboardButton("📈 مبيعات",   callback_data="type_مبيعات"),
         InlineKeyboardButton("💸 مصروفات", callback_data="type_مصروفات")],
        [InlineKeyboardButton("🏦 كشف بنك", callback_data="type_بنك")]
    ]
    await update.message.reply_text(
        f"✅ استلمت: `{doc.file_name}`\n\nإيش نوع البيانات؟",
        reply_markup=InlineKeyboardMarkup(kb), parse_mode="Markdown"
    )

async def handle_callback(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    uid  = update.effective_user.id
    data = query.data

    if data.startswith("type_"):
        if uid not in user_state:
            await query.edit_message_text("❌ انتهت الجلسة، أعد رفع الملف")
            return
        user_state[uid]["data_type"] = data.replace("type_", "")
        today     = datetime.now().strftime("%Y-%m-%d")
        yesterday = (datetime.now() - timedelta(days=1)).strftime("%Y-%m-%d")
        kb = [
            [InlineKeyboardButton(f"اليوم ({today})",    callback_data=f"date_{today}"),
             InlineKeyboardButton(f"أمس ({yesterday})", callback_data=f"date_{yesterday}")],
            [InlineKeyboardButton("✏️ تاريخ آخر", callback_data="date_custom")]
        ]
        await query.edit_message_text(
            f"النوع: *{user_state[uid]['data_type']}*\n\nما تاريخ هذه البيانات؟",
            reply_markup=InlineKeyboardMarkup(kb), parse_mode="Markdown"
        )

    elif data.startswith("date_"):
        if uid not in user_state:
            await query.edit_message_text("❌ انتهت الجلسة")
            return
        if data == "date_custom":
            user_state[uid]["step"] = "custom_date"
            await query.edit_message_text("✏️ اكتب التاريخ:\n`YYYY-MM-DD`\nمثال: `2026-03-24`", parse_mode="Markdown")
            return
        await _process_upload(query.message, uid, data.replace("date_", ""))

    elif data.startswith("gen_"):
        await _run_generate(query.message, data.replace("gen_", ""))

async def _process_upload(message, uid: int, date_val: str):
    state = user_state.pop(uid, None)
    if not state:
        await message.reply_text("❌ انتهت الجلسة")
        return
    data_type = state.get("data_type", "")
    if state.get("parsed"):
        parsed    = state["parsed"]
        file_name = state.get("file_name", f"نص_{data_type}")
    else:
        parsed    = parse_file(state["file_bytes"], data_type)
        file_name = state.get("file_name", "")
        if parsed.get("error") or parsed.get("count", 0) == 0:
            await message.reply_text(f"❌ خطأ في قراءة الملف:\n{parsed.get('error','فارغ')}")
            return

    save_data(date_val, data_type, file_name, parsed)
    status = get_day_status(date_val)
    kb = [[InlineKeyboardButton(f"⚡ توليد قيود {date_val}", callback_data=f"gen_{date_val}")]] if len(status) >= 2 else []
    await message.reply_text(
        f"✅ تم حفظ *{data_type}* بتاريخ `{date_val}`\n"
        f"عدد السجلات: {parsed.get('count','?')}\n\n{_format_status(date_val, status)}",
        parse_mode="Markdown",
        reply_markup=InlineKeyboardMarkup(kb) if kb else None
    )

async def cmd_status(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    date_val = ctx.args[0] if ctx.args else datetime.now().strftime("%Y-%m-%d")
    status = get_day_status(date_val)
    kb = [[InlineKeyboardButton(f"⚡ توليد {date_val}", callback_data=f"gen_{date_val}")]] if status else []
    await update.message.reply_text(
        _format_status(date_val, status), parse_mode="Markdown",
        reply_markup=InlineKeyboardMarkup(kb) if kb else None
    )

async def cmd_generate(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    date_val = ctx.args[0] if ctx.args else datetime.now().strftime("%Y-%m-%d")
    await _run_generate(update.message, date_val)

async def _run_generate(message, date_val: str):
    try:
        datetime.strptime(date_val, "%Y-%m-%d")
    except ValueError:
        await message.reply_text("❌ مثال: `/generate 2026-03-24`", parse_mode="Markdown")
        return
    day_data = get_day_data(date_val)
    if not day_data:
        await message.reply_text(f"❌ لا توجد بيانات لتاريخ `{date_val}`\nأدخل بيانات أولاً", parse_mode="Markdown")
        return
    wait = await message.reply_text(f"⏳ جاري توليد قيود `{date_val}`...\nلحظة...", parse_mode="Markdown")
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
                f"📊 عدد القيود: {len(journals_data.get('journals',[]))}\n"
                f"📝 {summary}\n\n"
                f"البيانات: {', '.join(day_data.keys())}"
            ),
            parse_mode="Markdown"
        )
    except Exception as e:
        await wait.delete()
        logger.error(f"Generate error: {e}")
        await message.reply_text(f"❌ خطأ:\n{e}")

async def cmd_days(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    days = get_all_days()
    if not days:
        await update.message.reply_text("لا توجد بيانات\nاستخدم `/sales` أو أرسل ملف Excel")
        return
    lines = ["📅 *الأيام المحفوظة:*\n"]
    for d in days:
        icon = "✅" if d["generated"] else "⏳"
        lines.append(f"{icon} `{d['date']}` — {', '.join(d['types'])}")
    lines.append("\n✅ تم التوليد  |  ⏳ لم يتم بعد")
    await update.message.reply_text("\n".join(lines), parse_mode="Markdown")

def _format_status(date_val: str, status: dict) -> str:
    lines = [f"📅 *حالة يوم {date_val}:*\n"]
    for t in ["مبيعات", "مصروفات", "بنك"]:
        lines.append(f"{'✅' if t in status else '⬜'} *{t}:* {status[t]['file'] if t in status else 'لم يُدخل بعد'}")
    lines.append(f"\n{'🎯 جاهز للتوليد!' if len(status) >= 2 else '⏳ أدخل المزيد'}")
    return "\n".join(lines)

def main():
    app = Application.builder().token(BOT_TOKEN).build()
    app.add_handler(CommandHandler("start",    cmd_start))
    app.add_handler(CommandHandler("help",     cmd_help))
    app.add_handler(CommandHandler("sales",    cmd_sales))
    app.add_handler(CommandHandler("expenses", cmd_expenses))
    app.add_handler(CommandHandler("bank",     cmd_bank))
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
