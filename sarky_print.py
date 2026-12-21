"""طباعة السركي: ورقة واحدة لكل مستند، بنفس شكل الورقة اللي بيطبعها من Access.

الورقة اللي بعتها المستخدم (`طباعه صادر المركزية.pdf`) هي المرجع:

- فوق: ثلاث خانات — «رقم السركي» و«عنوان السركي» و«تاريخ الارسال الي المركزية» —
  الليبل بخلفية رمادية فاتحة، والقيمة جوه مستطيل بإطار رمادي داخل إطار أسود،
  والقيمة بلون كحلي.
- الجدول: ستة أعمدة بالترتيب ده من اليمين: م، رقم الاداء، الاسم، الوظيفة، المنطقة،
  الموضوع. كل خلية مستطيل لوحده (فيه فراغ بسيط بين الخلايا)، ورأس الجدول بخلفية
  رمادية أغمق، والنص كله في الوسط، والأرقام عربية-هندية (١٢٣).
- تحت: «صفحة ١ من ١» على اليمين وتاريخ الطباعة العربي على الشمال.

الرد وتاريخ الرد مش بيطبعوا (طلب المستخدم): البيانات بتفضل في النظام وشاشة الإدخال.

تاريخ الإرسال = `sarky_docs.doc_date` (date_sarky في Access). لو مش مسجل بنكتب
«غير مسجل» وما بنستبدلوش بتاريخ الإدخال.

تصميم تقرير Access نفسه غير قابل للقراءة من الملف (كائنات ثنائية)، فالمقاسات
(نسب عرض الأعمدة، والخانات) مأخوذة من الورقة المطبوعة اللي بعتها.
"""
import io
import re
from datetime import datetime
from functools import partial

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.pdfgen import canvas as pdfcanvas
from reportlab.platypus import (PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table,
                                TableStyle)

import db
import reports as reports_mod
import textnorm

NO_DATE = "تاريخ الإرسال غير مسجل"
NO_DATE_BOX = "غير مسجل"

# أعمدة الورقة من اليمين لليسار — نفس ترتيب الورقة المطبوعة
ASSIGNMENT_COLUMNS = [("nom", "م"), ("employee_code", "رقم الاداء"),
                      ("employee_name", "الاسم"), ("job_title", "الوظيفة"),
                      ("region", "المنطقة"), ("note", "الموضوع")]

# أوزان عرض الأعمدة (بكسل من الورقة المطبوعة) — بتتحوّل لنسب من عرض الصفحة
COLUMN_WEIGHTS = {"nom": 64, "employee_code": 164, "employee_name": 394,
                  "job_title": 394, "region": 183, "note": 253}

# خانات الهيدر من الشمال لليمين: التاريخ، العنوان، الرقم
HEADER_FIELDS = [("doc_date", "تاريخ الارسال الي المركزية", 353),
                 ("address", "عنوان السركي", 740),
                 ("sarky_no", "رقم السركي", 213)]

CELL_GAP = 2.5          # الفراغ بين خلايا الجدول (نقطة)
HEADER_GAP = 12.0       # الفراغ بين خانات الهيدر
HEADER_PAD = 6.0        # حشو الإطار الأسود حول خانات الهيدر
HEAD_FILL = "#D9D9D9"
LABEL_FILL = "#F2F2F2"
VALUE_INK = "#10253F"
BORDER = 0.6

ARABIC_DIGITS = str.maketrans("0123456789", "٠١٢٣٤٥٦٧٨٩")
ARABIC_MONTHS = ("يناير", "فبراير", "مارس", "أبريل", "مايو", "يونيو", "يوليو",
                 "أغسطس", "سبتمبر", "أكتوبر", "نوفمبر", "ديسمبر")

_TAG = re.compile(r"<[^>]+>")

# ترتيب المناطق في الورقة: المنطقة أبجديًا، وجوّه كل منطقة رقم الأداء من الأصغر للأكبر.
# الترتيب اليدوي القديم (المحلة الكبرى، زفتى، شرق طنطا، غرب طنطا) اتلغى.
REGION_ORDER_SETTING = "sarky_region_order"
DEFAULT_REGION_ORDER = ()          # فاضي = أبجدي


def region_order(conn=None):
    """الترتيب بقى أبجدي دايمًا — أي ترتيب يدوي قديم محفوظ في الإعدادات بيتجاهَل."""
    return DEFAULT_REGION_ORDER


def code_key(value):
    """رقم الأداء كمقارنة رقمية: 999 قبل 1000، والنصوص اللي مش أرقام بعدهم."""
    text = str(value or "").strip()
    digits = "".join(ch for ch in text if ch.isdigit())
    if digits and digits == text:
        return (0, int(digits), "")
    return (1, 0, text)


def sort_rows(rows, order=None):
    """صفوف التكليفات: المنطقة أبجديًا، وجوّه كل منطقة رقم الأداء من الأصغر للأكبر."""
    def key(row):
        return (textnorm.normalize(row.get("region") or ""),
                code_key(row.get("employee_code")),
                textnorm.normalize(row.get("employee_name") or ""))

    return sorted(rows, key=key)


def arabic_digits(value):
    """أرقام عربية-هندية زي الورقة المطبوعة (١٢٣ بدل 123)."""
    if value is None:
        return ""
    return str(value).translate(ARABIC_DIGITS)


def arabic_date(moment):
    """تاريخ عربي زي «١٩ ديسمبر ٢٠٢٦»."""
    return arabic_digits("%d %s %d" % (moment.day, ARABIC_MONTHS[moment.month - 1],
                                       moment.year))


def print_date_markup(value):
    """التاريخ جاهز للرسم: dd/mm/yyyy بخط مضمون فيه الشرطة."""
    return reports_mod.date_markup(print_date(value))


def print_date(value):
    """تاريخ الهيدر في الطباعة: dd/mm/yyyy دايمًا (٢٢/١٢/٢٠٢٦) أرقام عربية-هندية.

    بيقبل المخزَّن (YYYY-MM-DD)، والمكتوب بالإيد (22/12/2026 أو 22-12-2026)،
    والأرقام الملزوقة (22122026) اللي بتيجي من حقل التاريخ اللي بيكتب نفسه.
    """
    return textnorm.display_date(value, arabic=True)


def _wrap_text(text, font, size, max_width):
    """يقسّم النص لسطور بعرض الخانة، بالترتيب الطبيعي (أول النص أول سطر)."""
    from reportlab.pdfbase import pdfmetrics
    words = str(text or "").split()
    if not words:
        return [""]
    lines, current = [], ""
    for word in words:
        candidate = (current + " " + word).strip()
        if current and pdfmetrics.stringWidth(_plain(candidate), font, size) > max_width:
            lines.append(current)
            current = word
        else:
            current = candidate
    if current:
        lines.append(current)
    return lines


def _cell_paragraph(text, style, font, size, max_width):
    """خلية بأسطر ملفوفة: كل سطر بيتشكّل لوحده، فترتيب السطور يفضل من فوق لتحت."""
    lines = _wrap_text(text, font, size, max_width)
    shaped = "<br/>".join(reports_mod.shape(line) for line in lines)
    return Paragraph(shaped, style)


def _plain(text):
    """نص متشكّل من غير وسوم الخط الاحتياطي (الكانفس مش بيفهم الوسوم)."""
    return _TAG.sub("", reports_mod.shape(text))


def _styles():
    info = reports_mod._register_arabic_fonts()
    bold = "Arabic-Bold" if info["bold_available"] else "Arabic"
    return {
        "bold": bold,
        "hlabel": ParagraphStyle("hl", fontName=bold, fontSize=11, alignment=1, leading=15),
        "hvalue": ParagraphStyle("hv", fontName=bold, fontSize=13, alignment=1, leading=18,
                                 textColor=colors.HexColor(VALUE_INK)),
        "head": ParagraphStyle("sh", fontName=bold, fontSize=10.5, alignment=1, leading=14),
        "cell": ParagraphStyle("sc", fontName="Arabic", fontSize=10, alignment=1, leading=13.5),
    }


def _gapped(cells, widths, gap):
    """يحط فراغ بين كل خليتين، عشان كل خلية تطلع مستطيل لوحده زي الورقة."""
    row, cols = [], []
    for index, (cell, width) in enumerate(zip(cells, widths)):
        if index:
            row.append("")
            cols.append(gap)
        row.append(cell)
        cols.append(width)
    return row, cols


def _field_widths(usable):
    """عروض خانات الهيدر الثلاثة من عرض الورقة."""
    weights = [weight for _key, _label, weight in HEADER_FIELDS]
    gaps = HEADER_GAP * (len(weights) - 1)
    inner = usable - 2 * HEADER_PAD - gaps
    total = float(sum(weights))
    return [inner * weight / total for weight in weights]


def _header_block(doc, styles, usable):
    """الليبل الرمادي + مستطيلات القيم (رقم السركي / العنوان / تاريخ الإرسال)."""
    widths = _field_widths(usable)
    labels, values = [], []
    for key, label, _weight in HEADER_FIELDS:
        raw = (doc[key] or "").strip() if doc[key] is not None else ""
        if key == "doc_date":
            raw = print_date(raw)          # ٢٢/١٢/٢٠٢٦ دايمًا، مكتوب أو مخزَّن
            shown = print_date_markup(raw) if raw else reports_mod.shape(NO_DATE_BOX)
        elif key == "sarky_no":
            shown = arabic_digits(raw) if raw else NO_DATE_BOX
        else:
            shown = raw or NO_DATE_BOX
        labels.append(Paragraph(reports_mod.shape(label), styles["hlabel"]))
        if key == "doc_date":
            # التاريخ جاي جاهز بالخط المضمون، فما ينفعش يتشكّل تاني
            values.append(Paragraph(shown, styles["hvalue"]))
        else:
            values.append(_cell_paragraph(shown, styles["hvalue"], styles["bold"], 13,
                                          widths[len(values)] - 8))

    label_row, label_cols = _gapped(labels, widths, HEADER_GAP)
    value_row, value_cols = _gapped(values, widths, HEADER_GAP)

    label_table = Table([label_row], colWidths=label_cols, hAlign="CENTER")
    label_style = [("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                   ("TOPPADDING", (0, 0), (-1, -1), 6),
                   ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
                   ("LEFTPADDING", (0, 0), (-1, -1), 4),
                   ("RIGHTPADDING", (0, 0), (-1, -1), 4)]
    for column in range(0, len(label_cols), 2):
        label_style.append(("BACKGROUND", (column, 0), (column, 0),
                            colors.HexColor(LABEL_FILL)))
    label_table.setStyle(TableStyle(label_style))

    value_table = Table([value_row], colWidths=value_cols, hAlign="CENTER")
    value_style = [("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                   ("BACKGROUND", (0, 0), (-1, -1), colors.white),
                   ("TOPPADDING", (0, 0), (-1, -1), 8),
                   ("BOTTOMPADDING", (0, 0), (-1, -1), 8)]
    for column in range(0, len(value_cols), 2):
        value_style.append(("BOX", (column, 0), (column, 0), 0.5, colors.HexColor("#A6A6A6")))
    value_table.setStyle(TableStyle(value_style))

    frame = Table([[value_table]], colWidths=[usable], hAlign="CENTER")
    frame.setStyle(TableStyle([
        ("BOX", (0, 0), (-1, -1), 0.9, colors.black),
        ("LEFTPADDING", (0, 0), (-1, -1), HEADER_PAD),
        ("RIGHTPADDING", (0, 0), (-1, -1), HEADER_PAD),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]))
    return [label_table, Spacer(1, 2), frame]


def _assignment_table(doc, rows, styles, usable):
    """جدول التكليفات: خلية مستقلة لكل قيمة، ورأس رمادي، والنص في الوسط.

    هيدر المستند (رقم السركي / العنوان / التاريخ) صف فوق رأس الجدول، والاتنين
    بيتكرروا في أول كل صفحة لو المستند طويل — زي ما Access بيعمل.
    """
    drawn = list(reversed(ASSIGNMENT_COLUMNS))          # الرسم من الشمال: «م» آخر عمود
    weights = [COLUMN_WEIGHTS[key] for key, _label in drawn]
    gaps = CELL_GAP * (len(drawn) - 1)
    total = float(sum(weights))
    widths = [(usable - gaps) * weight / total for weight in weights]

    head_cells, cols = _gapped([Paragraph(reports_mod.shape(label), styles["head"])
                                for _key, label in drawn], widths, CELL_GAP)
    doc_header = Table([[cell] for cell in _header_block(doc, styles, usable)],
                       colWidths=[usable], hAlign="CENTER")
    doc_header.setStyle(TableStyle([
        ("LEFTPADDING", (0, 0), (-1, -1), 0), ("RIGHTPADDING", (0, 0), (-1, -1), 0),
        ("TOPPADDING", (0, 0), (-1, -1), 0), ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
    ]))
    data = [[doc_header] + [""] * (len(cols) - 1), head_cells]
    for position, row in enumerate(rows, start=1):
        cells = []
        for key, _label in drawn:
            value = row.get(key)
            if key == "nom":
                value = position          # ترقيم متسلسل بترتيب الورقة زي Access
            text = arabic_digits(reports_mod._clean(value or ""))
            cells.append(_cell_paragraph(text, styles["cell"], "Arabic", 10,
                                         widths[len(cells)] - 6))
        row_cells, _cols = _gapped(cells, widths, CELL_GAP)
        data.append(row_cells)

    table = Table(data, colWidths=cols, repeatRows=2, hAlign="CENTER")
    style = [("SPAN", (0, 0), (-1, 0)),
             ("LEFTPADDING", (0, 0), (-1, 0), 0),
             ("RIGHTPADDING", (0, 0), (-1, 0), 0),
             ("TOPPADDING", (0, 0), (-1, 0), 0),
             ("BOTTOMPADDING", (0, 0), (-1, 0), 8),
             ("VALIGN", (0, 1), (-1, -1), "MIDDLE"),
             ("TOPPADDING", (0, 1), (-1, -1), 5),
             ("BOTTOMPADDING", (0, 1), (-1, -1), 5),
             ("LEFTPADDING", (0, 1), (-1, -1), 3),
             ("RIGHTPADDING", (0, 1), (-1, -1), 3)]
    real_columns = list(range(0, len(cols), 2))
    for row_index in range(1, len(data)):
        for column in real_columns:
            style.append(("BOX", (column, row_index), (column, row_index), BORDER,
                          colors.black))
    for column in real_columns:
        style.append(("BACKGROUND", (column, 1), (column, 1), colors.HexColor(HEAD_FILL)))
    table.setStyle(TableStyle(style))
    return table


def _doc_block(doc, rows, styles, usable):
    """مستند سركي واحد: الهيدر + جدول التكليفات."""
    if not rows:
        return _header_block(doc, styles, usable) + [
            Spacer(1, 6),
            Paragraph(reports_mod.shape("مفيش تكليفات على المستند ده"), styles["cell"])]
    return [_assignment_table(doc, rows, styles, usable)]


class _SheetCanvas(pdfcanvas.Canvas):
    """فوتر كل صفحة: «صفحة ١ من ١» يمين وتاريخ الطباعة شمال، بلون كحلي."""

    def __init__(self, *args, **kwargs):
        self._sheet_date = kwargs.pop("sheet_date", "")
        self._sheet_font = kwargs.pop("sheet_font", "Arabic")
        pdfcanvas.Canvas.__init__(self, *args, **kwargs)
        self._pages = []

    def showPage(self):
        self._pages.append(dict(self.__dict__))
        self._startPage()

    def save(self):
        total = len(self._pages)
        width, _height = A4
        for number, state in enumerate(self._pages, start=1):
            self.__dict__.update(state)
            try:
                self.setViewerPreference("Direction", "R2L")
            except Exception:                       # noqa: BLE001 — نسخة قديمة من reportlab
                pass
            self.setFont(self._sheet_font, 10)
            self.setFillColor(colors.HexColor(VALUE_INK))
            self.drawRightString(width - 6 * mm, 8 * mm,
                                 _plain("صفحة %s من %s" % (arabic_digits(number),
                                                           arabic_digits(total))))
            self.drawCentredString(width * 0.36, 8 * mm, _plain(self._sheet_date))
            pdfcanvas.Canvas.showPage(self)
        pdfcanvas.Canvas.save(self)


def _build(story, styles, printed_at):
    """يبني ملف PDF بالقالب الموحّد: نفس الهيدر والأعمدة والفوتر."""
    buf = io.BytesIO()
    margin = 6 * mm
    doc = SimpleDocTemplate(buf, pagesize=A4, rightMargin=margin, leftMargin=margin,
                            topMargin=6 * mm, bottomMargin=16 * mm, title="طباعة السركي",
                            author="الأرشيف الإلكتروني")
    if not story:
        story = [Paragraph(reports_mod.shape("مفيش بيانات سركي مطابقة"), styles["cell"])]
    doc.build(story, canvasmaker=partial(_SheetCanvas, sheet_date=arabic_date(printed_at),
                                         sheet_font=styles["bold"]))
    buf.seek(0)
    return buf


def sheet_pdf(conn, doc, rows, printed=None):
    """تقرير سركي في ورقة واحدة بالقالب الموحّد (نفس المستند/التاريخ/الأعمدة/الفوتر).

    doc: {"doc_date", "address", "sarky_no"} — نفس خانات هيدر المستند.
    rows: صفوف فيها employee_code / employee_name / job_title / region / note.
    """
    styles = _styles()
    printed_at = printed if isinstance(printed, datetime) else datetime.now()
    usable = A4[0] - 2 * (6 * mm)
    prepared = sort_rows([dict(row) for row in rows], region_order(conn))
    return _build(_doc_block(doc, prepared, styles, usable), styles, printed_at)


def documents_pdf(conn, docs, printed=None):
    """PDF فيه ورقة لكل مستند سركي، كل واحد في صفحته، بنفس التخطيط."""
    styles = _styles()
    printed_at = printed if isinstance(printed, datetime) else datetime.now()
    margin = 6 * mm
    usable = A4[0] - 2 * margin
    order = region_order(conn)
    story = []
    for index, item in enumerate(docs):
        rows = sort_rows([dict(row) for row in conn.execute(
            "SELECT e.employee_code, e.employee_name, e.note, e.nom,"
            " emp.region, emp.job_title FROM sarky_entries e"
            " LEFT JOIN employees emp ON emp.code = e.employee_code"
            " WHERE e.doc_id=? ORDER BY e.nom, e.id", (item["id"],))], order)
        if index:
            story.append(PageBreak())
        story.extend(_doc_block(item, rows, styles, usable))
    return _build(story, styles, printed_at)


def day_key(value):
    """يوم الإرسال كمفتاح مقارنة: بيقبل 2026-12-22 و22/12/2026 و22122026 وأي وقت معاه."""
    return textnorm.date_only(value)


def docs_by_date(conn, dispatch_date):
    """مستندات يوم إرسال واحد — المقارنة باليوم نفسه مش بشكل النص المخزَّن."""
    wanted = day_key(dispatch_date)
    if not wanted:
        return []
    rows = [row for row in conn.execute("SELECT * FROM sarky_docs")
            if day_key(row["doc_date"]) == wanted]
    return sorted(rows, key=lambda row: (code_key(row["sarky_no"]), str(row["sarky_no"]),
                                         row["id"]))


def all_docs(conn):
    return conn.execute("SELECT * FROM sarky_docs ORDER BY substr(COALESCE(doc_date,''),1,10),"
                        " CAST(NULLIF(sarky_no,'') AS INTEGER), sarky_no, id").fetchall()


def dispatch_dates(conn):
    """تواريخ الإرسال (يوم واحد لكل قيمة) بصيغة YYYY-MM-DD، من الأحدث للأقدم."""
    days = set()
    for row in conn.execute("SELECT doc_date FROM sarky_docs"):
        day = day_key(row["doc_date"])
        if day:
            days.add(day)
    return sorted(days, reverse=True)


def missing_dates(conn):
    return sum(1 for row in conn.execute("SELECT doc_date FROM sarky_docs")
               if not day_key(row["doc_date"]))
