import os
import re
import html
import sqlite3
import logging

from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup
from telegram.ext import (
    Application, CommandHandler, MessageHandler,
    CallbackQueryHandler, ContextTypes, filters
)
from google import genai

from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, PageBreak, Table, TableStyle
)
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY, TA_LEFT, TA_RIGHT
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import cm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont


# ---------------- SETTINGS ----------------

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s %(levelname)s %(message)s"
)

TOKEN = os.environ["BOT_TOKEN"]
GEMINI_KEY = os.environ["GEMINI_API_KEY"]
ADMIN_ID = int(os.environ["ADMIN_ID"])
UZCARD_NUMBER = os.environ["UZCARD_NUMBER"]

client = genai.Client(api_key=GEMINI_KEY)

# If Render Persistent Disk is mounted, set DB_PATH to a file on that disk.
DB_NAME = os.environ.get("DB_PATH", "orders.db")
os.makedirs("generated", exist_ok=True)


# ---------------- DATABASE ----------------

def connect_db():
    return sqlite3.connect(DB_NAME)


def init_db():
    with connect_db() as con:
        con.execute("""
            CREATE TABLE IF NOT EXISTS orders (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER NOT NULL,
                topic TEXT NOT NULL,
                pages INTEGER NOT NULL,
                price INTEGER NOT NULL,
                language TEXT NOT NULL,
                article_type TEXT NOT NULL,
                article TEXT NOT NULL,
                status TEXT NOT NULL
            )
        """)


def create_order(user_id, topic, pages, price, language, article_type, article):
    with connect_db() as con:
        cur = con.execute("""
            INSERT INTO orders
            (user_id, topic, pages, price, language, article_type, article, status)
            VALUES (?, ?, ?, ?, ?, ?, ?, 'awaiting_payment')
        """, (user_id, topic, pages, price, language, article_type, article))
        return cur.lastrowid


def get_order(order_id):
    with connect_db() as con:
        return con.execute(
            "SELECT * FROM orders WHERE id=?", (order_id,)
        ).fetchone()


def update_status(order_id, status):
    with connect_db() as con:
        con.execute(
            "UPDATE orders SET status=? WHERE id=?", (status, order_id)
        )


def latest_payment_order(user_id):
    with connect_db() as con:
        return con.execute("""
            SELECT * FROM orders
            WHERE user_id=? AND status='awaiting_payment'
            ORDER BY id DESC LIMIT 1
        """, (user_id,)).fetchone()


# ---------------- BOT: START AND ORDER ----------------

async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data.clear()
    keyboard = [
        [InlineKeyboardButton("📝 Maqola yaratish", callback_data="article")],
        [InlineKeyboardButton("📚 Referat", callback_data="referat")]
    ]
    await update.message.reply_text(
        "Assalomu alaykum! OSON MAQOLA BOTga xush kelibsiz.\n\n"
        "Kerakli xizmatni tanlang:",
        reply_markup=InlineKeyboardMarkup(keyboard)
    )


async def new_request(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    context.user_data.clear()
    keyboard = [
        [InlineKeyboardButton("📝 Maqola yaratish", callback_data="article")],
        [InlineKeyboardButton("📚 Referat", callback_data="referat")]
    ]
    await query.message.reply_text(
        "Yangi buyurtma uchun xizmatni tanlang:",
        reply_markup=InlineKeyboardMarkup(keyboard)
    )


async def choose(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    context.user_data["type"] = query.data
    context.user_data["step"] = "topic"
    await query.message.reply_text("Mavzuni yuboring:")


async def message_handler(update: Update, context: ContextTypes.DEFAULT_TYPE):
    text = (update.message.text or "").strip()
    step = context.user_data.get("step")

    if step == "topic":
        if not text:
            await update.message.reply_text("Mavzuni matn ko‘rinishida yuboring.")
            return
        context.user_data["topic"] = text
        context.user_data["step"] = "pages"
        await update.message.reply_text("Necha sahifa kerak? (1–50)")
        return

    if step == "pages":
        try:
            pages = int(text)
            if not 1 <= pages <= 50:
                raise ValueError
        except ValueError:
            await update.message.reply_text("1 dan 50 gacha son kiriting.")
            return

        if pages <= 10:
            price = 15000
        elif pages <= 15:
            price = 20000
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
            f"Buyurtma: {pages} sahifa\nNarx: {price:,} so‘m\n\nTilni tanlang:",
            reply_markup=InlineKeyboardMarkup(keyboard)
        )
        return

    await update.message.reply_text("Yangi buyurtma uchun /start yuboring.")


# ---------------- AI CONTENT ----------------

async def language(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()

    if not all(k in context.user_data for k in ("topic", "pages", "price", "type")):
        await query.message.reply_text("Buyurtma ma’lumotlari topilmadi. /start yuboring.")
        return

    context.user_data["language"] = query.data
    context.user_data["step"] = "generating"
    await query.message.reply_text("⏳ Buyurtmangiz tayyorlanmoqda...")

    topic = context.user_data["topic"]
    pages = context.user_data["pages"]
    article_type = context.user_data["type"]
    language_names = {"uz": "Uzbek", "ru": "Russian", "en": "English"}
    lang_name = language_names.get(query.data, "Uzbek")

    prompt = f"""
Write a high-quality academic {article_type} on: {topic}
Language: {lang_name}. Use formal academic language and reliable facts.

MAIN BODY PAGE COUNT IS IMPORTANT: create exactly {pages} separately
marked main-body page sections. Start each section on a new line using
these exact markers, in order: [[BODY_PAGE_1]], [[BODY_PAGE_2]], ...
through [[BODY_PAGE_{pages}]]. Do not omit, repeat, or renumber markers.
Each marked section should contain about 200-230 words, suitable for one
A4 page in Times New Roman 12 pt with 1.5 line spacing. Keep each section
compact enough to fit on one page. Do not put a page marker inside a table.
The markers are technical separators and must not appear as visible text
in the final Word/PDF documents.

For an article, put the title, abstract, and keywords BEFORE the first
BODY_PAGE marker; this front matter is not part of the requested body
page count. The marked body should contain introduction, numbered
sections, and conclusion. Put the complete references/bibliography AFTER
the final BODY_PAGE marker, under a standalone heading [[REFERENCES]].
References are not included in the requested main-body page count.
For a referat, begin the marked body with introduction, then numbered
chapters/sections and conclusion. Its separate cover and contents pages
are not part of the requested body page count.
Do not invent a university, student, teacher, author, publication,
citation, source, statistics, or facts. References must be real and
verifiable; if uncertain, do not invent them.

Use concise meaningful headings and readable connected paragraphs.
Use Markdown tables only when they genuinely improve understanding;
include relevant comparison/statistics tables where useful, but never
invent data. Keep tables compact enough to fit within their body page.
Do not add empty filler. Return document content only, with all {pages}
page markers included exactly once and in order.
"""

    try:
        response = client.models.generate_content(
            model="gemini-3.5-flash-lite",
            contents=prompt
        )
        article = (response.text or "").strip()
        if not article:
            raise ValueError("AI returned empty content")

        page_markers = re.findall(
            r"^\s*\[\[BODY_PAGE_(\d+)\]\]\s*$",
            article, flags=re.MULTILINE
        )
        expected_markers = [str(i) for i in range(1, pages + 1)]
        if page_markers != expected_markers:
            raise ValueError(
                f"AI page markers mismatch: expected {pages}, got {len(page_markers)}"
            )

        order_id = create_order(
            query.from_user.id, topic, pages, context.user_data["price"],
            query.data, article_type, article
        )
        context.user_data["step"] = "payment"

        await query.message.reply_text(
            f"✅ Buyurtmangiz tayyor!\n\n"
            f"Buyurtma raqami: #{order_id}\n"
            f"Sahifalar: {pages}\n"
            f"To‘lov: {context.user_data['price']:,} so‘m\n\n"
            f"💳 Uzcard: {UZCARD_NUMBER}\n\n"
            "To‘lovni amalga oshirib, chek rasmini yoki PDF faylini shu botga yuboring.\n"
            "Chek tekshirilgach Word yoki PDF formatini tanlaysiz."
        )
    except Exception:
        logging.exception("AI generation failed")
        context.user_data["step"] = "error"
        await query.message.reply_text(
            "Maqola yaratishda xatolik yuz berdi. Keyinroq /start orqali qayta urinib ko‘ring."
        )


# ---------------- RECEIPT / ADMIN ----------------

async def receipt_handler(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    order = latest_payment_order(user_id)

    if not order:
        await update.message.reply_text(
            "Faol to‘lov buyurtmangiz topilmadi. Yangi buyurtma uchun /start yuboring."
        )
        return

    order_id = order[0]
    keyboard = [[
        InlineKeyboardButton("✅ Tasdiqlash", callback_data=f"approve:{order_id}"),
        InlineKeyboardButton("❌ Rad etish", callback_data=f"reject:{order_id}")
    ]]

    caption = (
        f"💰 Yangi to‘lov cheki\n\n"
        f"Buyurtma: #{order_id}\n"
        f"Mijoz ID: {user_id}\n"
        f"Mavzu: {order[2][:250]}\n"
        f"Sahifa: {order[3]}\n"
        f"Summa: {order[4]:,} so‘m\n\n"
        "Bank ilovasidan pul tushganini tekshiring."
    )

    try:
        if update.message.photo:
            await context.bot.send_photo(
                ADMIN_ID, update.message.photo[-1].file_id,
                caption=caption, reply_markup=InlineKeyboardMarkup(keyboard)
            )
        elif update.message.document:
            await context.bot.send_document(
                ADMIN_ID, update.message.document.file_id,
                caption=caption, reply_markup=InlineKeyboardMarkup(keyboard)
            )
        else:
            return

        update_status(order_id, "checking")
        await update.message.reply_text(
            "🕒 Chekingiz adminga yuborildi. To‘lov tekshirilgach xabar beriladi."
        )
    except Exception:
        logging.exception("Receipt forwarding failed")
        await update.message.reply_text("Chekni yuborishda xatolik yuz berdi. Qayta urinib ko‘ring.")


async def admin_decision(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()

    if query.from_user.id != ADMIN_ID:
        await query.message.reply_text("Sizda ruxsat yo‘q.")
        return

    action, order_id_text = query.data.split(":")
    order_id = int(order_id_text)
    order = get_order(order_id)

    if not order or order[8] != "checking":
        await query.message.reply_text("Bu buyurtma allaqachon ko‘rib chiqilgan.")
        return

    user_id = order[1]

    if action == "reject":
        update_status(order_id, "rejected")
        await context.bot.send_message(
            user_id,
            f"❌ #{order_id} buyurtma to‘lovi tasdiqlanmadi. "
            "To‘lovni tekshirib, /start orqali qayta buyurtma bering."
        )
        await query.edit_message_caption(caption=f"❌ #{order_id} rad etildi.")
        return

    update_status(order_id, "approved")
    keyboard = [
        [
            InlineKeyboardButton("📝 Word", callback_data=f"format:docx:{order_id}"),
            InlineKeyboardButton("📕 PDF", callback_data=f"format:pdf:{order_id}")
        ],
        [InlineKeyboardButton("📚 Word + PDF", callback_data=f"format:both:{order_id}")]
    ]
    await context.bot.send_message(
        user_id,
        f"✅ #{order_id} to‘lovingiz tasdiqlandi!\n\nHujjat formatini tanlang:",
        reply_markup=InlineKeyboardMarkup(keyboard)
    )
    await query.edit_message_caption(caption=f"✅ #{order_id} to‘lov tasdiqlandi.")


# ---------------- DOCUMENT PARSING ----------------

def clean_markdown(text):
    text = re.sub(r"\*\*(.*?)\*\*", r"\1", text)
    text = re.sub(r"__(.*?)__", r"\1", text)
    text = re.sub(r"(?<!\*)\*(?!\*)(.*?)\*(?!\*)", r"\1", text)
    text = re.sub(r"`([^`]*)`", r"\1", text)
    return text.strip()


def is_heading(line):
    s = line.strip()
    if not s or len(s) > 110:
        return False
    if s.startswith("#"):
        return True
    if re.match(r"^(\d+(\.\d+)*[.)]?\s+|[IVX]+\.\s+)", s):
        return True
    upper = s.upper()
    terms = (
        "KIRISH", "XULOSA", "FOYDALANILGAN ADABIYOTLAR",
        "ASOSIY QISM", "MUNDARIJA", "INTRODUCTION", "CONCLUSION",
        "REFERENCES", "CONTENTS", "ВВЕДЕНИЕ", "ЗАКЛЮЧЕНИЕ",
        "СПИСОК ЛИТЕРАТУРЫ", "FOYDALANILGAN ADABIYOTLAR"
    )
    return upper.startswith(terms)


def parse_content(article):
    """Return ordered paragraph/table blocks from Markdown-like AI text."""
    lines = article.splitlines()
    blocks = []
    paragraph = []
    table_rows = []

    def flush_paragraph():
        if paragraph:
            blocks.append(("p", clean_markdown(" ".join(paragraph))))
            paragraph.clear()

    def flush_table():
        if table_rows:
            rows = []
            for raw in table_rows:
                cells = [clean_markdown(c.strip()) for c in raw.strip().strip("|").split("|")]
                if cells and any(cells):
                    rows.append(cells)
            if rows:
                width = max(len(r) for r in rows)
                rows = [r + [""] * (width - len(r)) for r in rows]
                # Remove Markdown separator rows.
                rows = [r for r in rows if not all(re.fullmatch(r":?-{3,}:?", c or "-") for c in r)]
                if rows:
                    blocks.append(("table", rows))
            table_rows.clear()

    for raw in lines:
        line = raw.strip()
        if line.startswith("|") and "|" in line[1:]:
            flush_paragraph()
            table_rows.append(line)
            continue
        flush_table()
        if not line:
            flush_paragraph()
        elif is_heading(line):
            flush_paragraph()
            blocks.append(("h", clean_markdown(line.lstrip("# ").strip())))
        else:
            paragraph.append(line)

    flush_table()
    flush_paragraph()
    return blocks


def split_body_pages(article, expected_pages):
    """Return front matter, exact marked body sections, and non-counted references."""
    pattern = re.compile(r"^\s*\[\[BODY_PAGE_(\d+)\]\]\s*$", re.MULTILINE)
    matches = list(pattern.finditer(article))
    if not matches:
        raise ValueError("AI output does not contain page markers")

    front_matter = article[:matches[0].start()].strip()
    pages = []
    back_matter = ""
    for index, match in enumerate(matches):
        start = match.end()
        end = matches[index + 1].start() if index + 1 < len(matches) else len(article)
        section = article[start:end].strip()
        if index == len(matches) - 1:
            ref_match = re.search(
                r"(?im)^\s*(?:\[\[REFERENCES\]\]|FOYDALANILGAN ADABIYOTLAR|REFERENCES|СПИСОК ЛИТЕРАТУРЫ)\s*$",
                section
            )
            if ref_match:
                pages.append(section[:ref_match.start()].strip())
                back_matter = section[ref_match.start():].strip()
                back_matter = re.sub(
                    r"(?im)^\s*\[\[REFERENCES\]\]\s*$",
                    "FOYDALANILGAN ADABIYOTLAR", back_matter
                )
                back_matter = re.sub(
                    r"(?im)^(FOYDALANILGAN ADABIYOTLAR)\s*\n\s*\1\b",
                    r"\1", back_matter
                )
            else:
                pages.append(section)
        else:
            pages.append(section)

    if len(pages) != expected_pages:
        raise ValueError(
            f"Expected {expected_pages} body pages, received {len(pages)}"
        )
    if any(not page for page in pages):
        raise ValueError("One or more requested body pages are empty")
    return front_matter, pages, back_matter


def safe_topic_filename(topic, max_length=70):
    """Create a readable, cross-platform filename from the requested topic."""
    value = re.sub(r'[\\/:*?"<>|]+', " ", str(topic))
    value = re.sub(r"\s+", "_", value.strip())
    value = "".join(ch for ch in value if ch.isalnum() or ch in "_-.")
    value = value.strip("._-")[:max_length]
    return value or "Mavzu"


# ---------------- WORD DESIGN ----------------

NAVY = RGBColor(31, 58, 89)
MUTED = RGBColor(100, 112, 128)


def shade_cell(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def set_cell_text(cell, text, bold=False, color=None):
    cell.text = ""
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(3)
    run = p.add_run(text)
    run.font.name = "Times New Roman"
    run.font.size = Pt(10)
    run.bold = bold
    if color:
        run.font.color.rgb = color
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def add_word_page_number(paragraph):
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = paragraph.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    run._r.append(begin)
    run._r.append(instr)
    run._r.append(end)


def setup_word(doc):
    sec = doc.sections[0]
    sec.top_margin = Cm(2.2)
    sec.bottom_margin = Cm(2)
    sec.left_margin = Cm(3)
    sec.right_margin = Cm(1.8)

    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(12)
    normal.font.color.rgb = RGBColor(35, 39, 45)
    normal.paragraph_format.line_spacing = 1.5
    normal.paragraph_format.space_after = Pt(6)

    for name in ("Heading 1", "Heading 2"):
        style = doc.styles[name]
        style.font.name = "Times New Roman"
        style.font.size = Pt(14 if name == "Heading 1" else 12)
        style.font.bold = True
        style.font.color.rgb = NAVY
        style.paragraph_format.space_before = Pt(12)
        style.paragraph_format.space_after = Pt(6)

    header = sec.header.paragraphs[0]
    header.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r = header.add_run("OSON MAQOLA BOT")
    r.font.name = "Arial"
    r.font.size = Pt(8)
    r.font.color.rgb = MUTED

    add_word_page_number(sec.footer.paragraphs[0])


def add_cover_word(doc, topic):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(20)
    r = p.add_run("TA’LIM MUASSASASI")
    r.bold = True
    r.font.size = Pt(16)
    r.font.color.rgb = NAVY

    for label in (
        "Universitet / institut: __________________________________",
        "Fakultet: ______________________________________________",
        "Yo‘nalish: _____________________________________________"
    ):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(8)
        p.add_run(label)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(55)
    r = p.add_run("REFERAT")
    r.bold = True
    r.font.size = Pt(22)
    r.font.color.rgb = NAVY

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(18)
    r = p.add_run("Mavzu: " + topic)
    r.bold = True
    r.font.size = Pt(15)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p.paragraph_format.space_before = Pt(55)
    p.add_run("Bajardi: __________________________\n\n")
    p.add_run("Tekshirdi: _________________________")

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(55)
    p.add_run("Shahar: __________________    2026-yil")

    doc.add_page_break()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("MUNDARIJA")
    r.bold = True
    r.font.size = Pt(16)
    r.font.color.rgb = NAVY
    p = doc.add_paragraph()
    p.add_run("Kirish\nAsosiy qism\nXulosa\nFoydalanilgan adabiyotlar")
    doc.add_page_break()


def make_word(order, filename):
    doc = Document()
    setup_word(doc)
    topic, article_type, article = order[2], order[6], order[7]

    front_matter, body_pages, back_matter = split_body_pages(article, order[3])

    if article_type == "referat":
        add_cover_word(doc, topic)
    else:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(topic.upper())
        r.bold = True
        r.font.size = Pt(16)
        r.font.color.rgb = NAVY
        if front_matter:
            for kind, content in parse_content(front_matter):
                if kind == "h":
                    doc.add_paragraph(content, style="Heading 1")
                elif kind == "p":
                    p = doc.add_paragraph(content)
                    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            doc.add_page_break()

    for page_index, page_text in enumerate(body_pages):
        if page_index:
            doc.add_page_break()
        for kind, content in parse_content(page_text):
            if kind == "h":
                doc.add_paragraph(content, style="Heading 1")
            elif kind == "table":
                table = doc.add_table(rows=0, cols=len(content[0]))
                table.alignment = WD_TABLE_ALIGNMENT.CENTER
                table.style = "Table Grid"
                for ri, row in enumerate(content):
                    cells = table.add_row().cells
                    for ci, value in enumerate(row):
                        set_cell_text(
                            cells[ci], value,
                            bold=(ri == 0),
                            color=RGBColor(255, 255, 255) if ri == 0 else None
                        )
                        if ri == 0:
                            shade_cell(cells[ci], "1F3A59")
                        elif ri % 2 == 0:
                            shade_cell(cells[ci], "F1F4F8")
                doc.add_paragraph()
            else:
                p = doc.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                p.paragraph_format.first_line_indent = Cm(1)
                p.add_run(content)

    if back_matter:
        doc.add_page_break()
        for kind, content in parse_content(back_matter):
            if kind == "h":
                doc.add_paragraph(content, style="Heading 1")
            elif kind == "p":
                p = doc.add_paragraph(content)
                p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            elif kind == "table":
                table = doc.add_table(rows=0, cols=len(content[0]))
                table.alignment = WD_TABLE_ALIGNMENT.CENTER
                table.style = "Table Grid"
                for ri, row in enumerate(content):
                    cells = table.add_row().cells
                    for ci, value in enumerate(row):
                        set_cell_text(cells[ci], value, bold=(ri == 0),
                                      color=RGBColor(255, 255, 255) if ri == 0 else None)
                        if ri == 0:
                            shade_cell(cells[ci], "1F3A59")
                        elif ri % 2 == 0:
                            shade_cell(cells[ci], "F1F4F8")

    doc.save(filename)


# ---------------- PDF DESIGN ----------------

def pdf_fonts():
    regular_paths = [
        "/usr/share/fonts/truetype/dejavu/DejaVuSerif.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"
    ]
    bold_paths = [
        "/usr/share/fonts/truetype/dejavu/DejaVuSerif-Bold.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"
    ]
    regular = next((p for p in regular_paths if os.path.exists(p)), None)
    bold = next((p for p in bold_paths if os.path.exists(p)), None)
    if regular and bold:
        if "Academic" not in pdfmetrics.getRegisteredFontNames():
            pdfmetrics.registerFont(TTFont("Academic", regular))
        if "Academic-Bold" not in pdfmetrics.getRegisteredFontNames():
            pdfmetrics.registerFont(TTFont("Academic-Bold", bold))
        return "Academic", "Academic-Bold"
    return "Helvetica", "Helvetica-Bold"


def pdf_page(canvas, doc):
    canvas.saveState()
    canvas.setStrokeColor(colors.HexColor("#D8DEE8"))
    canvas.setLineWidth(0.5)
    canvas.line(2 * cm, 1.55 * cm, A4[0] - 2 * cm, 1.55 * cm)
    canvas.setFont("Helvetica", 8)
    canvas.setFillColor(colors.HexColor("#667085"))
    canvas.drawCentredString(A4[0] / 2, 1.05 * cm, str(doc.page))
    canvas.restoreState()


def add_cover_pdf(story, topic, styles, font, bold_font):
    story.append(Spacer(1, 1.1 * cm))
    story.append(Paragraph("TA’LIM MUASSASASI", styles["CoverInstitution"]))
    story.append(Spacer(1, 0.7 * cm))
    for label in (
        "Universitet / institut: __________________________________",
        "Fakultet: ______________________________________________",
        "Yo‘nalish: _____________________________________________"
    ):
        story.append(Paragraph(label, styles["CoverLine"]))
        story.append(Spacer(1, 0.25 * cm))

    story.append(Spacer(1, 2.0 * cm))
    story.append(Paragraph("REFERAT", styles["CoverTitle"]))
    story.append(Spacer(1, 0.5 * cm))
    story.append(Paragraph("Mavzu: " + html.escape(topic), styles["CoverTopic"]))
    story.append(Spacer(1, 2.0 * cm))
    story.append(Paragraph("Bajardi: __________________________", styles["CoverRight"]))
    story.append(Paragraph("Tekshirdi: _________________________", styles["CoverRight"]))
    story.append(Spacer(1, 2.0 * cm))
    story.append(Paragraph("Shahar: __________________    2026-yil", styles["CoverCenter"]))
    story.append(PageBreak())
    story.append(Paragraph("MUNDARIJA", styles["CoverTitle"]))
    story.append(Spacer(1, 0.5 * cm))
    story.append(Paragraph(
        "Kirish<br/>Asosiy qism<br/>Xulosa<br/>Foydalanilgan adabiyotlar",
        styles["Body"]
    ))
    story.append(PageBreak())


def make_pdf(order, filename):
    font, bold_font = pdf_fonts()
    base = getSampleStyleSheet()

    title_style = ParagraphStyle(
        "DocTitle", parent=base["Title"], fontName=bold_font,
        fontSize=16, leading=21, alignment=TA_CENTER,
        textColor=colors.HexColor("#1F3A59"), spaceAfter=18
    )
    heading_style = ParagraphStyle(
        "DocHeading", parent=base["Heading2"], fontName=bold_font,
        fontSize=12, leading=16, textColor=colors.HexColor("#1F3A59"),
        spaceBefore=12, spaceAfter=7, keepWithNext=True
    )
    body_style = ParagraphStyle(
        "Body", parent=base["BodyText"], fontName=font,
        fontSize=12, leading=18, alignment=TA_JUSTIFY,
        spaceAfter=6
    )
    cover_institution = ParagraphStyle(
        "CoverInstitution", parent=body_style, fontName=bold_font,
        fontSize=15, leading=20, alignment=TA_CENTER,
        textColor=colors.HexColor("#1F3A59"), spaceAfter=12
    )
    cover_line = ParagraphStyle(
        "CoverLine", parent=body_style, fontSize=10,
        alignment=TA_CENTER, leading=17
    )
    cover_title = ParagraphStyle(
        "CoverTitle", parent=body_style, fontName=bold_font,
        fontSize=21, leading=26, alignment=TA_CENTER,
        textColor=colors.HexColor("#1F3A59"), spaceAfter=12
    )
    cover_topic = ParagraphStyle(
        "CoverTopic", parent=body_style, fontName=bold_font,
        fontSize=13, leading=18, alignment=TA_CENTER
    )
    cover_right = ParagraphStyle(
        "CoverRight", parent=body_style, alignment=TA_RIGHT, leading=20
    )
    cover_center = ParagraphStyle(
        "CoverCenter", parent=body_style, alignment=TA_CENTER
    )

    styles = {
        "Body": body_style,
        "CoverInstitution": cover_institution,
        "CoverLine": cover_line,
        "CoverTitle": cover_title,
        "CoverTopic": cover_topic,
        "CoverRight": cover_right,
        "CoverCenter": cover_center
    }

    story = []
    topic, article_type, article = order[2], order[6], order[7]

    front_matter, body_pages, back_matter = split_body_pages(article, order[3])

    if article_type == "referat":
        add_cover_pdf(story, topic, styles, font, bold_font)
    else:
        story.append(Paragraph(html.escape(topic), title_style))
        if front_matter:
            for kind, content in parse_content(front_matter):
                if kind == "h":
                    story.append(Paragraph(html.escape(content), heading_style))
                elif kind == "p":
                    story.append(Paragraph(html.escape(content), body_style))
            story.append(PageBreak())

    for page_index, page_text in enumerate(body_pages):
        if page_index:
            story.append(PageBreak())
        for kind, content in parse_content(page_text):
            if kind == "h":
                story.append(Paragraph(html.escape(content), heading_style))
            elif kind == "table":
                data = []
                for row in content:
                    data.append([
                        Paragraph(html.escape(cell), body_style)
                        for cell in row
                    ])
                t = Table(data, repeatRows=1, hAlign="CENTER")
                t.setStyle(TableStyle([
                    ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F3A59")),
                    ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                    ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#C8D0DC")),
                    ("ROWBACKGROUNDS", (0, 1), (-1, -1),
                     [colors.white, colors.HexColor("#F1F4F8")]),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 6),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 6),
                    ("TOPPADDING", (0, 0), (-1, -1), 5),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 5)
                ]))
                story.append(t)
                story.append(Spacer(1, 10))
            else:
                safe = html.escape(content).replace("\n", "<br/>")
                story.append(Paragraph(safe, body_style))

    if back_matter:
        story.append(PageBreak())
        for kind, content in parse_content(back_matter):
            if kind == "h":
                story.append(Paragraph(html.escape(content), heading_style))
            elif kind == "p":
                story.append(Paragraph(html.escape(content), body_style))
            elif kind == "table":
                data = [[Paragraph(html.escape(cell), body_style) for cell in row]
                        for row in content]
                t = Table(data, repeatRows=1, hAlign="CENTER")
                t.setStyle(TableStyle([
                    ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F3A59")),
                    ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                    ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#C8D0DC")),
                    ("ROWBACKGROUNDS", (0, 1), (-1, -1),
                     [colors.white, colors.HexColor("#F1F4F8")]),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE")
                ]))
                story.append(t)

    pdf = SimpleDocTemplate(
        filename, pagesize=A4,
        rightMargin=1.8 * cm, leftMargin=3 * cm,
        topMargin=2.2 * cm, bottomMargin=2 * cm
    )
    pdf.build(story, onFirstPage=pdf_page, onLaterPages=pdf_page)


# ---------------- FORMAT DELIVERY ----------------

async def format_handler(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()

    _, file_format, order_id_text = query.data.split(":")
    order_id = int(order_id_text)
    order = get_order(order_id)

    if not order:
        await query.message.reply_text("Buyurtma topilmadi.")
        return

    if order[1] != query.from_user.id:
        await query.message.reply_text("Bu buyurtma sizga tegishli emas.")
        return

    if order[8] not in ("approved", "completed"):
        await query.message.reply_text("Buyurtma hali to‘lov bo‘yicha tasdiqlanmagan.")
        return

    await query.message.reply_text("📄 Hujjatlar tayyorlanmoqda...")

    try:
        topic_slug = safe_topic_filename(order[2])
        if file_format in ("docx", "both"):
            path = f"generated/{topic_slug}_{order_id}.docx"
            make_word(order, path)
            with open(path, "rb") as f:
                await context.bot.send_document(
                    query.from_user.id, document=f,
                    filename=f"{topic_slug}.docx",
                    caption=f"📘 {order[2]} — Word hujjati"
                )

        if file_format in ("pdf", "both"):
            path = f"generated/{topic_slug}_{order_id}.pdf"
            make_pdf(order, path)
            with open(path, "rb") as f:
                await context.bot.send_document(
                    query.from_user.id, document=f,
                    filename=f"{topic_slug}.pdf",
                    caption=f"📕 {order[2]} — PDF hujjati"
                )

        update_status(order_id, "completed")
        keyboard = [[InlineKeyboardButton("🆕 Yangi so‘rov", callback_data="new_request")]]
        await query.message.reply_text(
            "🎉 Hujjatingiz tayyor! OSON MAQOLA BOT xizmatidan foydalanganingiz uchun rahmat.",
            reply_markup=InlineKeyboardMarkup(keyboard)
        )

    except Exception:
        logging.exception("Document generation/delivery failed")
        await query.message.reply_text(
            "Hujjat yaratishda xatolik yuz berdi. Adminga murojaat qiling."
        )


# ---------------- MAIN ----------------

def main():
    init_db()
    app = Application.builder().token(TOKEN).build()

    app.add_handler(CommandHandler("start", start))
    app.add_handler(CallbackQueryHandler(new_request, pattern=r"^new_request$"))
    app.add_handler(CallbackQueryHandler(choose, pattern=r"^(article|referat)$"))
    app.add_handler(CallbackQueryHandler(language, pattern=r"^(uz|ru|en)$"))
    app.add_handler(CallbackQueryHandler(
        admin_decision, pattern=r"^(approve|reject):\d+$"
    ))
    app.add_handler(CallbackQueryHandler(
        format_handler, pattern=r"^format:(docx|pdf|both):\d+$"
    ))

    app.add_handler(MessageHandler(
        filters.PHOTO | filters.Document.ALL, receipt_handler
    ))
    app.add_handler(MessageHandler(
        filters.TEXT & ~filters.COMMAND, message_handler
    ))

    logging.info("OSON MAQOLA BOT started")
    app.run_polling()


if __name__ == "__main__":
    main()
