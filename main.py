
import os
import logging
from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup
from telegram.ext import (
    Application, CommandHandler, MessageHandler,
    CallbackQueryHandler, ContextTypes, filters
)
from google import genai

logging.basicConfig(level=logging.INFO)

TOKEN = os.environ["BOT_TOKEN"]
GEMINI_KEY = os.environ["GEMINI_API_KEY"]

client = genai.Client(api_key=GEMINI_KEY)

prices = {}

async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    keyboard = [
        [InlineKeyboardButton("📝 Maqola yaratish", callback_data="article")],
        [InlineKeyboardButton("📚 Referat", callback_data="referat")]
    ]
    await update.message.reply_text(
        "Assalomu alaykum! OSON MAQOLA BOTga xush kelibsiz.\n\n"
        "Menga mavzuni yuboring, kerakli hujjatni tayyorlaymiz.",
        reply_markup=InlineKeyboardMarkup(keyboard)
    )

async def choose(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    context.user_data["type"] = query.data
    context.user_data["step"] = "topic"
    await query.message.reply_text("Mavzuni yuboring:")

async def message_handler(update: Update, context: ContextTypes.DEFAULT_TYPE):
    text = update.message.text
    step = context.user_data.get("step")

    if step == "topic":
        context.user_data["topic"] = text
        context.user_data["step"] = "pages"
        await update.message.reply_text("Necha sahifa kerak? (1–50)")
        return

    if step == "pages":
        try:
            pages = int(text)
            if pages < 1 or pages > 50:
                raise ValueError
        except ValueError:
            await update.message.reply_text("1 dan 50 gacha son kiriting.")
            return

        if pages <= 5:
            price = 15000
        elif pages <= 14:
            price = pages * 3000
        elif pages <= 30:
            price = 30000
        else:
            price = 35000

        context.user_data["pages"] = pages
        context.user_data["price"] = price
        context.user_data["step"] = "language"

        keyboard = [[
            InlineKeyboardButton("O‘zbek", callback_data="uz"),
            InlineKeyboardButton("Русский", callback_data="ru"),
            InlineKeyboardButton("English", callback_data="en")
        ]]
        await update.message.reply_text(
            f"Buyurtma: {pages} sahifa\nNarx: {price:,} so‘m\nTilni tanlang:",
            reply_markup=InlineKeyboardMarkup(keyboard)
        )
        return

    await update.message.reply_text("Boshlash uchun /start buyrug‘ini yuboring.")

async def language(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    context.user_data["language"] = query.data
    context.user_data["step"] = "generating"

    await query.message.reply_text("⏳ Buyurtmangiz tayyorlanmoqda...")

    topic = context.user_data["topic"]
    pages = context.user_data["pages"]
    lang = context.user_data["language"]

    prompt = f"""
    Write a detailed academic article about: {topic}.
    Language: {lang}.
    Length: approximately {pages} A4 pages.
    Include title, abstract, keywords, introduction,
    main sections, conclusion and references.
    Use original wording and do not invent references.
    """

    try:
        response = client.models.generate_content(
            model="gemini-3.5-flash-lite",
            contents=prompt
        )
        context.user_data["article"] = response.text
        await query.message.reply_text(
            f"✅ Maqolangiz tayyor!\n"
            f"Sahifalar: {pages}\n"
            f"To‘lov: {context.user_data['price']:,} so‘m\n"
            "To‘lov tasdiqlangach Word va PDF yuboriladi."
        )
    except Exception:
        logging.exception("AI generation error")
        context.user_data["step"] = "error"
        await query.message.reply_text(
            "Maqola yaratishda xatolik yuz berdi. Keyinroq urinib ko‘ring."
        )

def main():
    app = Application.builder().token(TOKEN).build()
    app.add_handler(CommandHandler("start", start))
    app.add_handler(CallbackQueryHandler(choose, pattern="^(article|referat)$"))
    app.add_handler(CallbackQueryHandler(language, pattern="^(uz|ru|en)$"))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, message_handler))
    app.run_polling()

if __name__ == "__main__":
    main()
  
