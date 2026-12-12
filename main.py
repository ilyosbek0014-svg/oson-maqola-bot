
import os
import logging
import sqlite3
import html

from telegram import (
    Update, InlineKeyboardButton, InlineKeyboardMarkup
)
from telegram.ext import (
    Application, CommandHandler, MessageHandler,
    CallbackQueryHandler, ContextTypes, filters
)
from google import genai
from docx import Document
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer
)
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.lib.pagesizes import A4

logging.basicConfig(level=logging.INFO)

TOKEN = os.environ["BOT_TOKEN"]
GEMINI_KEY = os.environ["GEMINI_API_KEY"]
ADMIN_ID = int(os.environ["ADMIN_ID"])
UZCARD_NUMBER = os.environ["UZCARD_NUMBER"]

client = genai.Client(api_key=GEMINI_KEY)

DB_NAME = "orders.db"


# ================= DATABASE =================

def db():
    return sqlite3.connect(DB_NAME)


def init_db():
    con = db()
    con.execute("""
        CREATE TABLE IF NOT EXISTS orders (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id INTEGER,
            topic TEXT,
            pages INTEGER,
            price INTEGER,
            language TEXT,
            article_type TEXT,
            article TEXT,
            status TEXT
        )
    """)
    con.commit()
    con.close()


def create_order(user_id, topic, pages, price,
                 language, article_type, article):
    con = db()
    cur = con.cursor()
    cur.execute("""
        INSERT INTO orders
        (user_id, topic, pages, price, language,
         article_type, article, status)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?)
    """, (
        user_id, topic, pages, price, language,
        article_type, article, "awaiting_payment"
    ))
    order_id = cur.lastrowid
    con.commit()
    con.close()
    return order_id


def get_order(order_id):
    con = db()
    cur = con.cursor()
    cur.execute("SELECT * FROM orders WHERE id=?", (order_id,))
    result = cur.fetchone()
    con.close()
    return result


def update_status(order_id, status):
    con = db()
    con.execute(
        "UPDATE orders SET status=? WHERE id=?",
        (status, order_id)
    )
    con.commit()
    con.close()


def latest_payment_order(user_id):
    con = db()
    cur = con.cursor()
    cur.execute("""
        SELECT * FROM orders
        WHERE user_id=? AND status='awaiting_payment'
        ORDER BY id DESC LIMIT 1
    """, (user_id,))
    result = cur.fetchone()
    con.close()
    return result


# ================= START =================

async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data.clear()

    keyboard = [
        [InlineKeyboardButton(
            "📝 Maqola yaratish", callback_data="article"
        )],
        [InlineKeyboardButton(
            "📚 Referat", callback_data="referat"
        )]
    ]

    await update.message.reply_text(
        "Assalomu alaykum! OSON MAQOLA BOTga xush kelibsiz.\n\n"
        "Kerakli xizmatni tanlang:",
        reply_markup=InlineKeyboardMarkup(keyboard)
    )


async def choose(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()

    context.user_data["type"] = query.data
    context.user_data["step"] = "topic"

    await query.message.reply_text("Mavzuni yuboring:")


# ================= TEXT HANDLER =================

async def message_handler(update: Update, context: ContextTypes.DEFAULT_TYPE):
    text = update.message.text.strip()
    step = context.user_data.get("step")

    if step == "topic":
        context.user_data["topic"] = text
        context.user_data["step"] = "pages"

        await update.message.reply_text(
            "Necha sahifa kerak? (1–50)"
        )
        return

    if step == "pages":
        try:
            pages = int(text)
            if pages < 1 or pages > 50:
                raise ValueError
        except ValueError:
            await update.message.reply_text(
                "Iltimos, 1 dan 50 gacha son kiriting."
            )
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
            f"Buyurtma: {pages} sahifa\n"
            f"Narx: {price:,} so‘m\n\n"
            "Tilni tanlang:",
            reply_markup=InlineKeyboardMarkup(keyboard)
        )
        return

    await update.message.reply_text(
        "Yangi buyurtma boshlash uchun /start yuboring."
    )


# ================= ARTICLE GENERATION =================

async def language(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()

    context.user_data["language"] = query.data
    context.user_data["step"] = "generating"

    await query.message.reply_text(
        "⏳ Buyurtmangiz tayyorlanmoqda. Biroz kuting..."
    )

    topic = context.user_data["topic"]
    pages = context.user_data["pages"]
    lang = context.user_data["language"]
    user_id = query.from_user.id
    article_type = context.user_data["type"]

    prompt = f"""
    Write a detailed academic {article_type} about: {topic}.
    Language: {lang}.
    Length: approximately {pages} A4 pages.
    Include title, abstract, keywords, introduction,
    main sections, conclusion and references.
    Use original wording. Do not invent references.
    """

    try:
        response = client.models.generate_content(
            model="gemini-3.5-flash-lite",
            contents=prompt
        )

        article = response.text

        if not article:
            raise ValueError("AI returned empty text")

        price = context.user_data["price"]

        order_id = create_order(
            user_id, topic, pages, price,
            lang, article_type, article
        )

        context.user_data["step"] = "payment"

        await query.message.reply_text(
            f"✅ Buyurtmangiz tayyor!\n\n"
            f"Buyurtma raqami: #{order_id}\n"
            f"Sahifalar: {pages}\n"
            f"To‘lov: {price:,} so‘m\n\n"
            f"💳 Uzcard: {UZCARD_NUMBER}\n\n"
            "To‘lovni amalga oshirib, chek rasmini shu botga yuboring.\n\n"
            "Chek tekshirilgach, hujjatni Word yoki PDF shaklida olasiz."
        )

    except Exception:
        logging.exception("Article generation error")
        context.user_data["step"] = "error"

        await query.message.reply_text(
            "Maqola yaratishda xatolik yuz berdi. "
            "Keyinroq /start orqali qayta urinib ko‘ring."
        )


# ================= PAYMENT RECEIPT =================

async def receipt_handler(
    update: Update,
    context: ContextTypes.DEFAULT_TYPE
):
    user_id = update.effective_user.id
    order = latest_payment_order(user_id)

    if not order:
        await update.message.reply_text(
            "Faol to‘lov buyurtmangiz topilmadi. /start yuboring."
        )
        return

    order_id = order[0]

    update_status(order_id, "checking")

    keyboard = [[
        InlineKeyboardButton(
            "✅ Tasdiqlash",
            callback_data=f"approve:{order_id}"
        ),
        InlineKeyboardButton(
            "❌ Rad etish",
            callback_data=f"reject:{order_id}"
        )
    ]]

    await context.bot.send_photo(
        chat_id=ADMIN_ID,
        photo=update.message.photo[-1].file_id,
        caption=(
            f"💰 Yangi to‘lov cheki\n\n"
            f"Buyurtma: #{order_id}\n"
            f"Mijoz ID: {user_id}\n"
            f"Mavzu: {order[2]}\n"
            f"Sahifa: {order[3]}\n"
            f"Summa: {order[4]:,} so‘m\n\n"
            "Bank ilovasidan pul tushganini tekshiring."
        ),
        reply_markup=InlineKeyboardMarkup(keyboard)
    )

    await update.message.reply_text(
        "🕒 Chekingiz adminga yuborildi. "
        "To‘lov tekshirilgach sizga xabar beriladi."
    )


# ================= ADMIN APPROVAL =================

async def admin_decision(
    update: Update,
    context: ContextTypes.DEFAULT_TYPE
):
    query = update.callback_query
    await query.answer()

    if query.from_user.id != ADMIN_ID:
        await query.message.reply_text("Sizda ruxsat yo‘q.")
        return

    action, order_id_text = query.data.split(":")
    order_id = int(order_id_text)

    order = get_order(order_id)

    if not order or order[8] != "checking":
        await query.message.reply_text(
            "Bu buyurtma allaqachon ko‘rib chiqilgan."
        )
        return

    user_id = order[1]

    if action == "reject":
        update_status(order_id, "rejected")

        await context.bot.send_message(
            chat_id=user_id,
            text=(
                f"❌ #{order_id} buyurtma to‘lovi tasdiqlanmadi.\n"
                "Iltimos, to‘lovni tekshirib, /start orqali qayta buyurtma bering."
            )
        )

        await query.edit_message_caption(
            caption=f"❌ #{order_id} buyurtma rad etildi."
        )
        return

    update_status(order_id, "approved")

    keyboard = [[
        InlineKeyboardButton(
            "📝 Word", callback_data=f"format:docx:{order_id}"
        ),
        InlineKeyboardButton(
            "📕 PDF", callback_data=f"format:pdf:{order_id}"
        )
    ], [
        InlineKeyboardButton(
            "📚 Word + PDF", callback_data=f"format:both:{order_id}"
        )
    ]]

    await context.bot.send_message(
        chat_id=user_id,
        text=(
            f"✅ #{order_id} to‘lovingiz tasdiqlandi!\n\n"
            "Hujjat formatini tanlang:"
        ),
        reply_markup=InlineKeyboardMarkup(keyboard)
    )

    await query.edit_message_caption(
        caption=f"✅ #{order_id} to‘lov tasdiqlandi."
    )


# ================= DOCUMENT CREATION =================

def make_word(order, filename):
    doc = Document()

    doc.add_heading(
        order[2],
        level=1
    )

    for paragraph in order[7].split("\n"):
        if paragraph.strip():
            doc.add_paragraph(paragraph)

    doc.save(filename)


def make_pdf(order, filename):
    font_path = "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"

    if os.path.exists(font_path):
        if "DejaVu" not in pdfmetrics.getRegisteredFontNames():
            pdfmetrics.registerFont(
                TTFont("DejaVu", font_path)
            )
        font_name = "DejaVu"
    else:
        font_name = "Helvetica"

    styles = getSampleStyleSheet()
    styles["Normal"].fontName = font_name
    styles["Title"].fontName = font_name

    story = [
        Paragraph(html.escape(order[2]), styles["Title"]),
        Spacer(1, 20)
    ]

    for paragraph in order[7].split("\n"):
        if paragraph.strip():
            story.append(
                Paragraph(
                    html.escape(paragraph),
                    styles["Normal"]
                )
            )
            story.append(Spacer(1, 8))

    pdf = SimpleDocTemplate(
        filename,
        pagesize=A4,
        rightMargin=50,
        leftMargin=50,
        topMargin=50,
        bottomMargin=50
    )

    pdf.build(story)


# ================= FORMAT SELECTION =================

async def format_handler(
    update: Update,
    context: ContextTypes.DEFAULT_TYPE
):
    query = update.callback_query
    await query.answer()

    action, file_format, order_id_text = query.data.split(":")
    order_id = int(order_id_text)

    order = get_order(order_id)

    if not order:
        await query.message.reply_text("Buyurtma topilmadi.")
        return

    if order[1] != query.from_user.id:
        await query.message.reply_text("Bu buyurtma sizga tegishli emas.")
        return

    if order[8] != "approved":
        await query.message.reply_text(
            "Buyurtma hali tasdiqlanmagan."
        )
        return

    await query.message.reply_text(
        "📄 Hujjatlar tayyorlanmoqda..."
    )

    os.makedirs("generated", exist_ok=True)

    try:
        if file_format in ("docx", "both"):
            word_path = f"generated/order_{order_id}.docx"
            make_word(order, word_path)

            with open(word_path, "rb") as file:
                await context.bot.send_document(
                    chat_id=query.from_user.id,
                    document=file,
                    filename=f"Maqola_{order_id}.docx"
                )

        if file_format in ("pdf", "both"):
            pdf_path = f"generated/order_{order_id}.pdf"
            make_pdf(order, pdf_path)

            with open(pdf_path, "rb") as file:
                await context.bot.send_document(
                    chat_id=query.from_user.id,
                    document=file,
                    filename=f"Maqola_{order_id}.pdf"
                )

        update_status(order_id, "completed")

        await query.message.reply_text(
            "🎉 Buyurtmangiz muvaffaqiyatli yakunlandi. Rahmat!"
        )

    except Exception:
        logging.exception("Document creation error")
        await query.message.reply_text(
            "Hujjat yaratishda xatolik yuz berdi. "
            "Adminga murojaat qiling."
        )


# ================= MAIN =================

def main():
    init_db()

    app = Application.builder().token(TOKEN).build()

    app.add_handler(CommandHandler("start", start))

    app.add_handler(
        CallbackQueryHandler(
            choose, pattern=r"^(article|referat)$"
        )
    )

    app.add_handler(
        CallbackQueryHandler(
            language, pattern=r"^(uz|ru|en)$"
        )
    )

    app.add_handler(
        CallbackQueryHandler(
            admin_decision, pattern=r"^(approve|reject):\d+$"
        )
    )

    app.add_handler(
        CallbackQueryHandler(
            format_handler, pattern=r"^format:(docx|pdf|both):\d+$"
        )
    )

    app.add_handler(
        MessageHandler(filters.PHOTO, receipt_handler)
    )

    app.add_handler(
        MessageHandler(
            filters.TEXT & ~filters.COMMAND,
            message_handler
        )
    )

    logging.info("OSON MAQOLA BOT ishga tushdi")
    app.run_polling()


if __name__ == "__main__":
    main()
    
