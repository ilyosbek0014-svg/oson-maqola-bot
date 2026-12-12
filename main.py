import os
import re
import html
import sqlite3
import logging
import asyncio
import time
from pathlib import Path

from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup
from telegram.ext import (
    Application, CommandHandler, MessageHandler, CallbackQueryHandler,
    ContextTypes, filters
)
from telegram.error import Conflict, TelegramError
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
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY, TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import cm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont


# ---------------- SETTINGS ----------------

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s %(levelname)s %(message)s"
)
logger = logging.getLogger(__name__)

TOKEN = os.environ["BOT_TOKEN"]
GEMINI_KEY = os.environ["GEMINI_API_KEY"]
ADMIN_ID = int(os.environ["ADMIN_ID"])
UZCARD_NUMBER = os.environ["UZCARD_NUMBER"]

client = genai.Client(api_key=GEMINI_KEY)
DB_NAME = os.environ.get("DB_PATH", "orders.db")
OUT_DIR = Path("generated")
OUT_DIR.mkdir(exist_ok=True)

NAVY_HEX = "1F3A59"
NAVY = RGBColor(31, 58, 89)
BODY_COLOR = RGBColor(35, 39, 45)


# ---------------- DATABASE ----------------

def connect_db():
    con = sqlite3.connect(DB_NAME, timeout=30)
    con.row_factory = sqlite3.Row
    return con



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

        con.execute("""
            CREATE TABLE IF NOT EXISTS users (
                user_id INTEGER PRIMARY KEY,
                username TEXT,
                first_name TEXT,
                started_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            )
        """)

        con.execute("""
            CREATE TABLE IF NOT EXISTS payment_receipts (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                order_id INTEGER NOT NULL,
                user_id INTEGER NOT NULL,
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            )
        """)

        con.commit()
        


def create_order(user_id, topic, pages, price, language, article_type, article):
    with connect_db() as con:
        cur = con.execute("""
            INSERT INTO orders
            (user_id, topic, pages, price, language, article_type, article, status)
            VALUES (?, ?, ?, ?, ?, ?, ?, 'awaiting_payment')
        """, (user_id, topic, pages, price, language, article_type, article))
        con.commit()
        return cur.lastrowid


def get_order(order_id):
    with connect_db() as con:
        row = con.execute("SELECT * FROM orders WHERE id=?", (order_id,)).fetchone()
        return dict(row) if row else None


def update_status(order_id, status):
    with connect_db() as con:
        con.execute("UPDATE orders SET status=? WHERE id=?", (status, order_id))
        con.commit()


def latest_payment_order(user_id):
    with connect_db() as con:
        row = con.execute("""
            SELECT * FROM orders
            WHERE user_id=? AND status IN ('awaiting_payment','checking')
            ORDER BY id DESC LIMIT 1
        """, (user_id,)).fetchone()
        return dict(row) if row else None


# ---------------- COMMON HELPERS ----------------

def price_for_pages(pages):
    if pages <= 10:
        return 10000
    if pages <= 15:
        return 20000
    if pages <= 30:
        return 30000
    return 35000


def main_menu():
    return InlineKeyboardMarkup([
        [InlineKeyboardButton("📝 Maqola yaratish", callback_data="article")],
        [InlineKeyboardButton("📚 Referat", callback_data="referat")]
    ])


def safe_topic_filename(topic, max_length=70):
    value = re.sub(r'[\\/:*?"<>|]+', " ", str(topic))
    value = re.sub(r"\s+", "_", value.strip())
    value = "".join(ch for ch in value if ch.isalnum() or ch in "_-.")
    value = value.strip("._-")[:max_length]
    return value or "Mavzu"


def clean_markdown(value):
    value = re.sub(r"\*\*(.*?)\*\*", r"\1", value)
    value = re.sub(r"__(.*?)__", r"\1", value)
    value = re.sub(r"(?<!\*)\*(?!\*)(.*?)\*(?!\*)", r"\1", value)
    value = re.sub(r"`([^`]*)`", r"\1", value)
    return value.strip()


def is_heading(line):
    s = line.strip()
    if not s or len(s) > 120:
        return False
    if s.startswith("#"):
        return True
    if re.match(r"^(\d+(\.\d+)*[.)]?\s+|[IVX]+\.\s+)", s):
        return True
    upper = s.upper()
    return upper.startswith((
        "KIRISH", "XULOSA", "FOYDALANILGAN ADABIYOTLAR",
        "ASOSIY QISM", "MUNDARIJA", "INTRODUCTION", "CONCLUSION",
        "REFERENCES", "CONTENTS", "ВВЕДЕНИЕ", "ЗАКЛЮЧЕНИЕ",
        "СПИСОК ЛИТЕРАТУРЫ"
    ))


def parse_content(content):
    blocks, paragraph, table_rows = [], [], []

    def flush_paragraph():
        if paragraph:
            joined = clean_markdown(" ".join(paragraph))
            if joined:
                blocks.append(("p", joined))
            paragraph.clear()

    def flush_table():
        if table_rows:
            rows = []
            for raw in table_rows:
                cells = [clean_markdown(c.strip()) for c in raw.strip().strip("|").split("|")]
                if any(cells):
                    rows.append(cells)
            if rows:
                width = max(map(len, rows))
                rows = [r + [""] * (width - len(r)) for r in rows]
                rows = [
                    r for r in rows
                    if not all(re.fullmatch(r":?-{3,}:?", c or "-") for c in r)
                ]
                if rows:
                    blocks.append(("table", rows))
            table_rows.clear()

    for raw in content.splitlines():
        line = raw.strip()
        if line.startswith("|") and "|" in line[1:]:
            flush_paragraph()
            table_rows.append(line)
        else:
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
    pattern = re.compile(r"^\s*\[\[BODY_PAGE_(\d+)\]\]\s*$", re.MULTILINE)
    matches = list(pattern.finditer(article))
    numbers = [m.group(1) for m in matches]
    if numbers != [str(i) for i in range(1, expected_pages + 1)]:
        raise ValueError("AI sahifa belgilari noto‘g‘ri yoki to‘liq emas.")

    front = article[:matches[0].start()].strip()
    pages = []
    back = ""
    for i, match in enumerate(matches):
        end = matches[i + 1].start() if i + 1 < len(matches) else len(article)
        section = article[match.end():end].strip()
        if i == expected_pages - 1:
            ref = re.search(
                r"(?im)^\s*(?:\[\[REFERENCES\]\]|FOYDALANILGAN ADABIYOTLAR|REFERENCES|СПИСОК ЛИТЕРАТУРЫ)\s*$",
                section
            )
            if ref:
                pages.append(section[:ref.start()].strip())
                back = re.sub(
                    r"(?im)^\s*\[\[REFERENCES\]\]\s*$",
                    "FOYDALANILGAN ADABIYOTLAR", section[ref.start():].strip()
                )
            else:
                pages.append(section)
        else:
            pages.append(section)

    if any(not p for p in pages):
        raise ValueError("AI ayrim sahifalarni bo‘sh qaytardi.")
    return front, pages, back


def build_article_prompt(topic, pages, language, article_type):
    return f"""
Sen professional ilmiy maqola va referatlar yozuvchi mutaxassissan.

Mavzu: {topic}
Asosiy sahifalar soni: {pages}
Til: {language}
Hujjat turi: {article_type}

QAT'IY TALABLAR:
1. Har bir asosiy sahifada 200–250 ta so'z bo'lsin.
2. Har bir sahifani alohida [[BODY_PAGE_1]], [[BODY_PAGE_2]] kabi belgilardan boshlagin.
3. Belgilar tartib raqami bo'yicha ketma-ket bo'lsin.
4. Har bir sahifa mazmunan to'liq, ilmiy va batafsil yozilsin.
5. Bir fikrni takrorlab hajmni sun'iy oshirma.
6. Kirish, asosiy qism va xulosani mantiqiy tartibda joylashtir.
7. Foydalanilgan adabiyotlar asosiy sahifalar so'z hisobiga kirmaydi.
8. Sahifalar orasiga ortiqcha izoh yozma.
9. Mavzuga mos ilmiy terminlar va aniq misollardan foydalan.

Natijani faqat tayyor hujjat matni ko'rinishida qaytar.
"""
                


# ---------------- AI GENERATION ----------------

def generate_with_retry(prompt):
    """
    Gemini vaqtinchalik 503/429/5xx yoki tarmoq xatolarida
    eksponensial kutish bilan qayta urinadi.
    """
    last_error = None
    max_attempts = 5

    for attempt in range(max_attempts):
        try:
            result = client.models.generate_content(
                model=os.environ.get("GEMINI_MODEL", "gemini-3.5-flash-lite"),
                contents=prompt
            )
            generated_text = (result.text or "").strip()
            if not generated_text:
                raise ValueError("AI bo‘sh javob qaytardi.")
            return generated_text

        except Exception as exc:
            last_error = exc
            logger.warning(
                "Gemini so‘rovi bajarilmadi (%s/%s): %s",
                attempt + 1, max_attempts, exc
            )

            if attempt < max_attempts - 1:
                wait_seconds = min(2 ** (attempt + 1), 20)
                logger.info(
                    "Gemini qayta urinishi uchun %s soniya kutilmoqda.",
                    wait_seconds
                )
                time.sleep(wait_seconds)

    logger.error("Gemini barcha qayta urinishlardan keyin ham javob bermadi.")
    raise RuntimeError(
        "Google Gemini hozir vaqtincha band yoki mavjud emas. "
        "Birozdan keyin qayta urinib ko‘ring."
    ) from last_error


# ---------------- WORD DOCUMENT ----------------

def shade_cell(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def set_cell_text(cell, value, bold=False, color=None):
    cell.text = ""
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(2)
    run = p.add_run(str(value))
    run.font.name = "Times New Roman"
    run.font.size = Pt(13)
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
    sec.top_margin, sec.bottom_margin = Cm(2.2), Cm(2)
    sec.left_margin, sec.right_margin = Cm(3), Cm(1.8)

    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(15)
    normal.font.color.rgb = BODY_COLOR
    normal.paragraph_format.line_spacing = 1.5
    normal.paragraph_format.space_after = Pt(6)

    for name in ("Heading 1", "Heading 2"):
        style = doc.styles[name]
        style.font.name = "Times New Roman"
        style.font.size = Pt(14 if name == "Heading 1" else 12)
        style.font.bold = True
        style.font.color.rgb = NAVY
        style.paragraph_format.space_before = Pt(10)
        style.paragraph_format.space_after = Pt(5)

    add_word_page_number(sec.footer.paragraphs[0])


def add_word_blocks(doc, blocks):
    for kind, value in blocks:
        if kind == "h":
            p = doc.add_paragraph(style="Heading 1")
            p.paragraph_format.keep_with_next = True
            p.add_run(value)
        elif kind == "p":
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.add_run(value)
        elif kind == "table":
            rows = value
            table = doc.add_table(rows=len(rows), cols=len(rows[0]))
            table.alignment = WD_TABLE_ALIGNMENT.CENTER
            table.style = "Table Grid"
            for r, row in enumerate(rows):
                for c, item in enumerate(row):
                    cell = table.cell(r, c)
                    set_cell_text(
                        cell, item, bold=(r == 0),
                        color=RGBColor(255, 255, 255) if r == 0 else BODY_COLOR
                    )
                    if r == 0:
                        shade_cell(cell, NAVY_HEX)
            doc.add_paragraph()


def make_docx(order, output_path):
    front, pages, back = split_body_pages(order["article"], order["pages"])
    doc = Document()
    setup_word(doc)

    if order["article_type"] == "referat":
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(70)
        r = p.add_run("REFERAT")
        r.bold = True
        r.font.name = "Times New Roman"
        r.font.size = Pt(20)
        r.font.color.rgb = NAVY
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(35)
        p.add_run(f"Mavzu: {order['topic']}").bold = True
        for line in (
            "\n\nUniversitet: ______________________________",
            "\nFakultet: __________________________________",
            "\nGuruh: _____________________________________",
            "\nTalaba: ____________________________________",
            "\nTekshiruvchi: ______________________________",
            "\n\n\nShahar — 2026"
        ):
            p.add_run(line)
        doc.add_page_break()
        p = doc.add_paragraph("MUNDARIJA", style="Heading 1")
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for title in ("Kirish", "Asosiy boblar", "Xulosa", "Foydalanilgan adabiyotlar"):
            doc.add_paragraph(title)
        doc.add_page_break()
    elif front:
        add_word_blocks(doc, parse_content(front))
        doc.add_page_break()

    for i, page in enumerate(pages):
        if i:
            doc.add_page_break()
        add_word_blocks(doc, parse_content(page))

    if back:
        doc.add_page_break()
        add_word_blocks(doc, parse_content(back))

    doc.save(output_path)


# ---------------- PDF DOCUMENT ----------------

def register_pdf_font():
    candidates = [
        "/usr/share/fonts/truetype/msttcorefonts/times.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSerif.ttf",
        "/usr/share/fonts/truetype/liberation2/LiberationSerif-Regular.ttf"
    ]
    bold_candidates = [
        "/usr/share/fonts/truetype/msttcorefonts/timesbd.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSerif-Bold.ttf",
        "/usr/share/fonts/truetype/liberation2/LiberationSerif-Bold.ttf"
    ]
    regular = next((p for p in candidates if os.path.exists(p)), None)
    bold = next((p for p in bold_candidates if os.path.exists(p)), None)
    if regular and bold:
        if "Academic" not in pdfmetrics.getRegisteredFontNames():
            pdfmetrics.registerFont(TTFont("Academic", regular))
            pdfmetrics.registerFont(TTFont("Academic-Bold", bold))
        return "Academic", "Academic-Bold"
    return "Times-Roman", "Times-Bold"


def make_pdf(order, output_path):
    front, pages, back = split_body_pages(order["article"], order["pages"])
    regular_font, bold_font = register_pdf_font()
    styles = getSampleStyleSheet()
    body = ParagraphStyle(
        "AcademicBody", parent=styles["BodyText"], fontName=regular_font,
        fontSize=10.5, leading=16, alignment=TA_JUSTIFY,
        textColor=colors.HexColor("#23272D"), spaceAfter=7
    )
    heading = ParagraphStyle(
        "AcademicHeading", parent=styles["Heading2"], fontName=bold_font,
        fontSize=13, leading=17, textColor=colors.HexColor("#1F3A59"),
        spaceBefore=9, spaceAfter=6, keepWithNext=True
    )
    centered = ParagraphStyle(
        "AcademicCenter", parent=body, alignment=TA_CENTER
    )

    story = []
    if order["article_type"] == "referat":
        story += [
            Spacer(1, 4 * cm),
            Paragraph("REFERAT", ParagraphStyle(
                "CoverTitle", parent=heading, fontSize=20, alignment=TA_CENTER
            )),
            Spacer(1, 1.2 * cm),
            Paragraph(f"Mavzu: {html.escape(order['topic'])}", centered),
            Spacer(1, 2 * cm),
            Paragraph(
                "Universitet: ______________________________<br/><br/>"
                "Fakultet: __________________________________<br/><br/>"
                "Guruh: _____________________________________<br/><br/>"
                "Talaba: ____________________________________<br/><br/>"
                "Tekshiruvchi: ______________________________<br/><br/><br/>"
                "Shahar       — 20__", body
            ),
            PageBreak(),
            Paragraph("MUNDARIJA", heading),
            Paragraph("Kirish<br/>Asosiy boblar<br/>Xulosa<br/>Foydalanilgan adabiyotlar", body),
            PageBreak()
        ]
    elif front:
        story.extend(pdf_blocks(parse_content(front), body, heading))
        story.append(PageBreak())

    for i, page in enumerate(pages):
        if i:
            story.append(PageBreak())
        story.extend(pdf_blocks(parse_content(page), body, heading))
    if back:
        story.append(PageBreak())
        story.extend(pdf_blocks(parse_content(back), body, heading))

    def footer(canvas, doc):
        canvas.saveState()
        canvas.setFont(regular_font, 9)
        canvas.setFillColor(colors.HexColor("#647080"))
        canvas.drawCentredString(A4[0] / 2, 1.1 * cm, str(doc.page))
        canvas.restoreState()

    pdf = SimpleDocTemplate(
        str(output_path), pagesize=A4,
        rightMargin=1.8 * cm, leftMargin=3 * cm,
        topMargin=2.2 * cm, bottomMargin=2 * cm
    )
    pdf.build(story, onFirstPage=footer, onLaterPages=footer)


def pdf_blocks(blocks, body_style, heading_style):
    result = []
    for kind, value in blocks:
        if kind == "h":
            result.append(Paragraph(html.escape(value), heading_style))
        elif kind == "p":
            result.append(Paragraph(html.escape(value).replace("\n", "<br/>"), body_style))
        elif kind == "table":
            data = [
                [Paragraph(html.escape(str(cell)), body_style) for cell in row]
                for row in value
            ]
            tbl = Table(data, repeatRows=1, hAlign="CENTER")
            tbl.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F3A59")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#AAB2BC")),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), 5),
                ("RIGHTPADDING", (0, 0), (-1, -1), 5),
                ("TOPPADDING", (0, 0), (-1, -1), 4),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 4)
            ]))
            result.extend([tbl, Spacer(1, 8)])
    return result


# ---------------- TELEGRAM HANDLERS ----------------

async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data.clear()
    user = update.effective_user
    with connect_db() as con:
        con.execute("""
            INSERT OR IGNORE INTO users
            (user_id, username, first_name)
            VALUES (?, ?, ?)
        """, (user.id, user.username, user.first_name))
    await update.message.reply_text(
        "Assalomu alaykum! OSON MAQOLA BOTga xush kelibsiz.\n\nKerakli xizmatni tanlang:",
        reply_markup=main_menu()
    )

async def stats(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if update.effective_user.id != ADMIN_ID:
        await update.message.reply_text("Sizda ruxsat yo‘q.")
        return

    with connect_db() as con:
        users = con.execute("SELECT COUNT(*) FROM users").fetchone()[0]
        orders = con.execute("SELECT COUNT(*) FROM orders").fetchone()[0]

        today = con.execute("""
            SELECT COUNT(*) FROM users
            WHERE date(started_at) = date('now', '+5 hours')
        """).fetchone()[0]

    await update.message.reply_text(
        f"📊 BOT STATISTIKASI\n\n"
        f"👥 Jami foydalanuvchilar: {users}\n"
        f"🆕 Bugungi yangi foydalanuvchilar: {today}\n"
        f"📝 Jami buyurtmalar: {orders}"
    )

async def userid(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if update.effective_user.id != ADMIN_ID:
        await update.message.reply_text("Sizda ruxsat yo‘q.")
        return

    with connect_db() as con:
        users = con.execute("""
            SELECT
                u.user_id,
                u.first_name,
                u.username,
                COUNT(r.id) AS receipt_count
            FROM users u
            LEFT JOIN payment_receipts r
                ON u.user_id = r.user_id
            GROUP BY u.user_id
            ORDER BY receipt_count DESC
        """).fetchall()

        total_users = con.execute(
            "SELECT COUNT(*) FROM users"
        ).fetchone()[0]

        total_receipts = con.execute(
            "SELECT COUNT(*) FROM payment_receipts"
        ).fetchone()[0]

    message = "👥 FOYDALANUVCHILAR VA CHEKLAR\n\n"

    for i, user in enumerate(users, 1):
        name = user["first_name"] or "Nomsiz"
        username = f"@{user['username']}" if user["username"] else "Yo‘q"

        message += (
            f"{i}. {name}\n"
            f"🆔 ID: {user['user_id']}\n"
            f"🔗 Username: {username}\n"
            f"🧾 Cheklar soni: {user['receipt_count']}\n\n"
        )

    message += (
        "━━━━━━━━━━━━━━\n"
        f"👥 Jami foydalanuvchilar: {total_users}\n"
        f"🧾 Jami yuborilgan cheklar: {total_receipts}"
    )

    for start in range(0, len(message), 3500):
        await update.message.reply_text(message[start:start + 3500])
        
async def new_request(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    context.user_data.clear()
    await query.message.reply_text(
        "Yangi buyurtma uchun xizmatni tanlang:",
        reply_markup=main_menu()
    )


async def choose(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    context.user_data["type"] = query.data
    context.user_data["step"] = "topic"
    await query.message.reply_text("Mavzuni yuboring:")


async def message_handler(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not update.message or not update.message.text:
        return
    text = update.message.text.strip()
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
        price = price_for_pages(pages)
        context.user_data.update(pages=pages, price=price, step="language")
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


async def language(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    required = ("topic", "pages", "price", "type")
    if not all(k in context.user_data for k in required):
        await query.message.reply_text("Buyurtma ma’lumotlari topilmadi. /start yuboring.")
        return
    if context.user_data.get("step") == "generating":
        await query.message.reply_text("Buyurtmangiz allaqachon tayyorlanmoqda.")
        return

    context.user_data["step"] = "generating"
    await query.message.reply_text("⏳ Buyurtmangiz tayyorlanmoqda...")
    topic = context.user_data["topic"]
    pages = context.user_data["pages"]
    article_type = context.user_data["type"]
    lang_name = {"uz": "Uzbek", "ru": "Russian", "en": "English"}.get(query.data, "Uzbek")

    prompt = f"""
Write a high-quality academic {article_type} on: {topic}
Language: {lang_name}. Use formal academic language and reliable facts.
Create exactly {pages} main-body sections, each beginning on its own line with
[[BODY_PAGE_1]], [[BODY_PAGE_2]], and so on through [[BODY_PAGE_{pages}]].
Each main-body section MUST contain 140-220 words.
Do not write fewer than 140 or more than 220 words per section. The markers must appear exactly
once and in order. Do not place markers inside tables.
For an article, put title, abstract and keywords before the first marker.
For a referat, the cover and contents are generated by the bot, so begin the
marked body with introduction, then chapters and conclusion.
After the final body section, optionally add references under [[REFERENCES]].
Do not fabricate sources, statistics, citations, institutions or people.
Use clear headings and connected academic paragraphs. Use Markdown tables
only where genuinely useful and only with reliable data. Return content only.
"""
    

    try:
        article = None
        front = ""
        body_pages = []
        back = ""

        for attempt in range(3):
            article = await asyncio.to_thread(
                generate_with_retry, prompt
            )

            try:
                front, body_pages, back = split_body_pages(
                    article, pages
                )

                for i, page in enumerate(body_pages, 1):
                    word_count = len(page.split())

                    if not 140 <= word_count <= 220:
                        raise ValueError(
                            f"{i}-sahifada {word_count} ta so'z bor."
                        )

                break

            except ValueError as exc:
                logger.warning(
                    "Sahifa hajmi mos emas (%s/3): %s",
                    attempt + 1, exc
                )

                if attempt == 2:
                    raise ValueError(
                        "AI 3 urinishda ham sahifa hajmini to'g'ri yaratmadi."
                    )

                prompt += (
                    "\n\nREGENERATE THE ENTIRE DOCUMENT. "
                    "Every body page MUST contain 140-220 words. "
                    "Count each page carefully before responding."
                )

        order_id = create_order(
            query.from_user.id, topic, pages, context.user_data["price"],
            query.data, article_type, article
        )
        
    
        context.user_data["step"] = "payment"
        await query.message.reply_text(
            
    
            f"✅ Buyurtmangiz tayyor!\n\nBuyurtma: #{order_id}\n"
            f"Asosiy matn: {pages} sahifa\nTo‘lov: {context.user_data['price']:,} so‘m\n\n"
            f"💳 Uzcard: {UZCARD_NUMBER}\n\n"
            "To‘lovni amalga oshirib, chek rasmini yoki PDF faylini yuboring. "
            "Chek adminga yuboriladi va bank ilovasidan tekshiriladi."
        )
    except Exception:
        logger.exception("AI generation/order creation failed")
        context.user_data["step"] = "error"
        await query.message.reply_text(
            "Google Gemini hozir vaqtincha band. Iltimos, biroz kutib, "
            "/start orqali qayta urinib ko‘ring. Bu xatolik uchun qayta to‘lov qilish shart emas."
        )



async def receipt_handler(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not update.message:
        return

    user = update.effective_user
    user_id = user.id
    order = latest_payment_order(user_id)

    if not order or order["status"] != "awaiting_payment":
        await update.message.reply_text(
            "Faol to‘lov buyurtmangiz topilmadi. Yangi buyurtma uchun /start yuboring."
        )
        return

    order_id = order["id"]

    keyboard = [[
        InlineKeyboardButton("✅ Tasdiqlash", callback_data=f"approve:{order_id}"),
        InlineKeyboardButton("❌ Rad etish", callback_data=f"reject:{order_id}")
    ]]

    name = html.escape(user.first_name or "Ko‘rsatilmagan")
    username = f"@{html.escape(user.username)}" if user.username else "Mavjud emas"

    caption = (
        f"🧾 YANGI TO‘LOV CHEKI\n"
        f"👤 Ism: <a href=\"tg://user?id={user_id}\">{name}</a>\n"
        f"🆔 Telegram ID: {user_id}\n"
        f"🔗 Username: {username}\n"
        f"📦 Buyurtma: #{order_id}\n"
        f"📝 Mavzu: {html.escape(order['topic'][:250])}\n"
        f"📄 Sahifa: {order['pages']}\n"
        f"💰 Summa: {order['price']:,} so‘m\n\n"
        f"Bank ilovasidan pul tushganini tekshiring."
    )

    try:
        if update.message.photo:
            await context.bot.send_photo(
                ADMIN_ID,
                update.message.photo[-1].file_id,
                caption=caption,
                reply_markup=InlineKeyboardMarkup(keyboard),
                parse_mode="HTML"
            )
        elif update.message.document:
            await context.bot.send_document(
                ADMIN_ID,
                update.message.document.file_id,
                caption=caption,
                reply_markup=InlineKeyboardMarkup(keyboard),
                parse_mode="HTML"
           )
        else:
            await update.message.reply_text("Chek rasmini yoki PDF faylini yuboring.")
            return

        with connect_db() as con:
            con.execute(
                "INSERT INTO payment_receipts (order_id, user_id) VALUES (?, ?)",
                (order_id, user_id)
            )
            con.commit()

        update_status(order_id, "checking")

        await update.message.reply_text(
            "🕒 Chekingiz adminga yuborildi. Tekshiruv natijasini kuting."
        )

    except Exception:
        logger.exception("Receipt forwarding failed")
        await update.message.reply_text(
            "Chekni yuborishda xatolik yuz berdi. Qayta urinib ko‘ring."
        )
        

async def admin_decision(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    if query.from_user.id != ADMIN_ID:
        await query.message.reply_text("Sizda ruxsat yo‘q.")
        return

    try:
        action, order_id_text = query.data.split(":")
        order_id = int(order_id_text)
    except (ValueError, TypeError):
        return
    order = get_order(order_id)
    if not order or order["status"] != "checking":
        await query.message.reply_text("Bu buyurtma allaqachon ko‘rib chiqilgan.")
        return

    if action == "reject":
        update_status(order_id, "rejected")
        await context.bot.send_message(
            order["user_id"],
            f"❌ #{order_id} buyurtma to‘lovi tasdiqlanmadi. "
            "To‘lovni tekshirib, /start orqali qayta buyurtma bering."
        )
        await query.edit_message_caption(caption=f"❌ #{order_id} rad etildi.")
        return

    if action != "approve":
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
        order["user_id"],
        f"✅ #{order_id} to‘lovingiz tasdiqlandi!\n\nHujjat formatini tanlang:",
        reply_markup=InlineKeyboardMarkup(keyboard)
    )
    await query.edit_message_caption(caption=f"✅ #{order_id} to‘lov tasdiqlandi.")


async def format_handler(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    try:
        _, fmt, order_id_text = query.data.split(":")
        order_id = int(order_id_text)
    except (ValueError, TypeError):
        await query.message.reply_text("Format tanlovida xatolik. /start yuboring.")
        return

    order = get_order(order_id)
    if not order or order["status"] not in ("approved", "completed"):
        await query.message.reply_text("Tasdiqlangan buyurtma topilmadi.")
        return
    if query.from_user.id != order["user_id"]:
        await query.message.reply_text("Bu buyurtma sizga tegishli emas.")
        return

    await query.edit_message_text("⏳ Hujjat tayyorlanmoqda...")
    base = safe_topic_filename(order["topic"])
    stem = f"{base}_{order_id}"
    docx_path = OUT_DIR / f"{stem}.docx"
    pdf_path = OUT_DIR / f"{stem}.pdf"

    try:
        if fmt in ("docx", "both"):
            await asyncio.to_thread(make_docx, order, docx_path)
        if fmt in ("pdf", "both"):
            await asyncio.to_thread(make_pdf, order, pdf_path)

        if fmt in ("docx", "both"):
            with open(docx_path, "rb") as f:
                await context.bot.send_document(
                    order["user_id"], f, filename=f"{base}.docx",
                    caption="📝 Word hujjatingiz tayyor."
                )
        if fmt in ("pdf", "both"):
            with open(pdf_path, "rb") as f:
                await context.bot.send_document(
                    order["user_id"], f, filename=f"{base}.pdf",
                    caption="📕 PDF hujjatingiz tayyor."
                )

        update_status(order_id, "completed")
        await context.bot.send_message(
            order["user_id"],
            "🎉 Hujjatingiz tayyor!\n\nYana buyurtma berishingiz mumkin:",
            reply_markup=InlineKeyboardMarkup([[
                InlineKeyboardButton("🆕 Yangi so‘rov", callback_data="new_request")
            ]])
        )
    except Exception:
        logger.exception("Document generation/delivery failed")
        await context.bot.send_message(
            order["user_id"],
            "Hujjat tayyorlashda xatolik yuz berdi. Adminga murojaat qiling."
        )


async def error_handler(update: object, context: ContextTypes.DEFAULT_TYPE):
    logger.error("Unhandled bot exception", exc_info=context.error)
    if isinstance(context.error, Conflict):
        logger.critical(
            "Telegram polling conflict: another process is using this bot token. "
            "Stop all other bot instances; only one polling process may run."
        )


def main():
    init_db()
    app = Application.builder().token(TOKEN).build()

    app.add_handler(CommandHandler("start", start))
    app.add_handler(CommandHandler("userid", userid))
    app.add_handler(CommandHandler("stats", stats))
    app.add_handler(CallbackQueryHandler(new_request, pattern=r"^new_request$"))
    app.add_handler(CallbackQueryHandler(choose, pattern=r"^(article|referat)$"))
    app.add_handler(CallbackQueryHandler(language, pattern=r"^(uz|ru|en)$"))
    app.add_handler(CallbackQueryHandler(admin_decision, pattern=r"^(approve|reject):"))
    app.add_handler(CallbackQueryHandler(format_handler, pattern=r"^format:"))
    app.add_handler(MessageHandler(filters.PHOTO | filters.Document.ALL, receipt_handler))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, message_handler))
    app.add_error_handler(error_handler)

    logger.info("OSON MAQOLA BOT started; one polling process should be active.")
    app.run_polling(drop_pending_updates=True, bootstrap_retries=3)


if __name__ == "__main__":
    main()
