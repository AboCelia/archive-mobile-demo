"""تصدير التقارير إلى Excel و PDF.

- Excel: ملف xlsx بترويسة ملوّنة واتجاه من اليمين لليسار وفلاتر.
- PDF: صفحات A4 أفقي بخط عربي مرفق مع البرنامج، مع تشكيل الحروف العربية.
"""
import io
import os
import re
from datetime import date, datetime

import empnames
import textnorm

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
import pdf_fonts  # noqa: E402 — اختيار خط الـPDF (نسخ افتراضيًا، وقابل للتغيير)

FONT_REGULAR, FONT_BOLD, FONT_FAMILY, FONT_FELL_BACK = pdf_fonts.resolve()


_NUMBER_RUN = None

# أعمدة نص طويل: في المطبوع بتفضل من اليمين بدل التوسيط (طلب المستخدم ٢١/١٢)
LONG_TEXT_LABELS = {"الموضوع", "ملاحظات", "ملاحظات_حضور", "الخطأ", "الحقول_فيها_اخطاء",
                    "الوصف", "الحالة", "الملاحظات"}


def _font_markup(text):
    """يغلّف الحروف اللي مش في خط النسخ بخط احتياطي، ويستبدل اللي ليه مقابل عربي.

    العلامات اللي مش في خط النسخ (زي «/» في التاريخ) بتترسم بخط Helvetica المدمج في
    الـPDF — مضمون إنه موجود على أي جهاز، فالفاصل ما يختفيش من الطباعة.
    """
    import pdf_fonts
    cmap = pdf_fonts.primary_cmap()
    if not cmap:
        return text
    fallback = pdf_fonts.FALLBACK_NAME if pdf_fonts.fallback_available() else "Helvetica"
    out = []
    run = []
    for char in text:
        if char in pdf_fonts.SUBSTITUTES:
            if run:
                out.append('<font name="%s">%s</font>' % (fallback, "".join(run)))
                run = []
            out.append(pdf_fonts.SUBSTITUTES[char])
        elif ord(char) in cmap:
            if run:
                out.append('<font name="%s">%s</font>' % (fallback, "".join(run)))
                run = []
            out.append(char)
        else:
            run.append(char)
    if run:
        out.append('<font name="%s">%s</font>' % (fallback, "".join(run)))
    return "".join(out)


def date_markup(text, arabic=True):
    """تاريخ الطباعة بخط فيه علامة «/» مضمونة.

    خط النسخ مفيهوش «/»، فالشرطة كانت بتختفي على بعض الأجهزة. هنا بنرسم التاريخ
    كله بخط واحد فيه الأرقام والشرطة (خط الاحتياطي لو موجود، وإلا Helvetica بأرقام
    لاتينية) — فالشرطة بتظهر على أي جهاز.
    """
    import pdf_fonts
    text = str(text or "")
    if not text:
        return ""
    if not arabic:
        text = text.translate(str.maketrans("٠١٢٣٤٥٦٧٨٩", "0123456789"))
    cmap = pdf_fonts.primary_cmap()
    if cmap and ord("/") in cmap:
        return _font_markup(text)
    # علامات LRM بتخلي التاريخ يتقري من الشمال لليمين جوه نص عربي
    guarded = "\u200e" + text + "\u200e"
    if pdf_fonts.fallback_available():
        return '<font name="%s">%s</font>' % (pdf_fonts.FALLBACK_NAME, guarded)
    return '<font name="Helvetica">%s</font>' % text.translate(
        str.maketrans("٠١٢٣٤٥٦٧٨٩", "0123456789"))


def shape(text):
    """تشكيل النص العربي ليظهر متصلًا وصحيح الاتجاه في PDF.

    الأرقام والتواريخ تُغلَّف بعلامة LRM حتى لا تُعكس داخل النص العربي.
    """
    global _NUMBER_RUN
    if text is None:
        return ""
    text = str(text)
    try:
        import re
        import arabic_reshaper
        from bidi.algorithm import get_display
        if _NUMBER_RUN is None:
            _NUMBER_RUN = re.compile(r"[0-9][0-9\-/:.٫]*[0-9]|[0-9]")
        text = _NUMBER_RUN.sub(lambda m: "\u200e" + m.group(0) + "\u200e", text)
        # علامة LRM بتساعد ترتيب الأرقام قبل القلب، بس خط نسخ بيرسمها مربع فاضي،
        # فبنشيلها بعد get_display (الترتيب بقى مضبوط خلاص).
        shaped = get_display(arabic_reshaper.reshape(text)).replace("\u200e", "")
        return _font_markup(shaped)
    except Exception:
        return text


def _clean(value):
    """قيمة الخلية للتصدير: التواريخ بتطلع يوم كامل من غير وقت."""
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return int(value)
    if isinstance(value, (datetime, date)):
        return textnorm.display_date(value)
    return value


_DATE_TEXT = re.compile(r"^\s*(\d{4}-\d{2}-\d{2}|\d{1,2}/\d{1,2}/\d{4})([ T]\d{1,2}:\d{2}(:\d{2})?)?\s*$")


def _print_cell(value):
    """خلية في الطباعة: أي تاريخ بيطلع dd/mm/yyyy بأرقام عربية-هندية (والوقت لو موجود)."""
    clean = _clean(value)
    if isinstance(value, (datetime, date)):
        shown = textnorm.display_date(value, arabic=True)
        if isinstance(value, datetime) and (value.hour or value.minute):
            shown += " " + textnorm.arabic_digits(value.strftime("%H:%M"))
        return shown
    text = "" if clean is None else str(clean)
    match = _DATE_TEXT.match(text)
    if not match:
        return clean
    shown = textnorm.display_date(match.group(1), arabic=True)
    if match.group(2):
        shown += " " + textnorm.arabic_digits(match.group(2).strip()[1:])
    return shown



# ===== أرقام حقيقية في Excel =====
# الأكواد دي بتفضل نص مهما كان شكلها: الأصفار في الأول أو الحروف بتضيع لو بقت رقم
TEXT_HEADERS = (
    "رقم الاداء", "كود الموظف", "كود", "رقم القرار", "رقم السركي", "الرقم القومي",
    "الموبايل", "موبايل", "تليفون", "هاتف", "رقم البطاقه", "رقم الصندوق", "رقم القيد",
    "رقم الشيك", "الرقم التاميني", "رقم الملف",
)
_LATIN_DIGITS = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹", "01234567890123456789")
_NUMBER_TEXT = re.compile(r"^-?\d{1,15}(\.\d+)?$")


def _norm_ar(text):
    """تطبيع بسيط لمقارنة عناوين الأعمدة (الهمزات والألف المقصورة)."""
    return (str(text or "").replace("أ", "ا").replace("إ", "ا").replace("آ", "ا")
            .replace("ى", "ي").replace("ة", "ه").strip())


def is_text_column(header):
    """عمود كود/رقم تعريفي: يفضل نص في Excel عشان الأصفار والحروف ما تضيعش."""
    label = _norm_ar(header)
    return any(_norm_ar(key) in label for key in TEXT_HEADERS)


def excel_value(header, value):
    """قيمة الخلية في Excel: رقم حقيقي للأرقام، ونص للأكواد والتواريخ.

    الأرقام العربية-الهندية بتتحول لاتينية قبل الكتابة، عشان Excel ما يعتبرهاش نص.
    """
    clean = _clean(value)
    if isinstance(clean, bool):
        return clean
    if isinstance(clean, (int, float)):
        return int(clean) if isinstance(clean, float) and clean.is_integer() else clean
    text = "" if clean is None else str(clean).translate(_LATIN_DIGITS).strip()
    if not text:
        return ""
    shown_date = textnorm.display_date(text)
    if shown_date != text:
        return shown_date                      # التاريخ بيفضل بصيغة العرض (نص)
    if is_text_column(header):
        return text
    if _NUMBER_TEXT.match(text):
        # الأصفار في الأول معناها كود، مش رقم
        if len(text) > 1 and text.startswith("0") and not text.startswith("0."):
            return text
        return float(text) if "." in text else int(text)
    return text


SERIAL_LABEL = "المسلسل"


def xlsx_bytes(title, headers, rows, sheet_name="تقرير", subtitle="", highlight_rows=None,
               serial=True):
    # الاسم الفاضي في أي تصدير بيتكمّل من ملف الموظفين بنفس رقم الأداء
    rows = empnames.fill_table(list(headers), rows)
    if serial and list(headers)[:1] != [SERIAL_LABEL]:
        # المسلسل أول عمود في كل تصدير (طلب المستخدم ٢١/١٢): ١، ٢، ٣ بترتيب الصفوف
        headers = [SERIAL_LABEL] + list(headers)
        rows = [[index + 1] + list(row) for index, row in enumerate(rows)]
    # استيراد مؤجَّل: البرنامج يعمل لشاشات القراءة بدون مكتبة Excel
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = (sheet_name or "تقرير")[:31]
    ws.sheet_view.rightToLeft = True

    title_font = Font(name="Calibri", size=14, bold=True, color="1F3864")
    head_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    head_fill = PatternFill("solid", fgColor="1F3864")
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.cell(row=1, column=1, value=title).font = title_font
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max(len(headers), 1))
    ws.cell(row=1, column=1).alignment = Alignment(horizontal="center")
    ws.cell(row=2, column=1, value="تاريخ التصدير: " + datetime.now().strftime("%d/%m/%Y %H:%M"))
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max(len(headers), 1))
    if subtitle:
        ws.cell(row=3, column=1, value=subtitle)
        ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=max(len(headers), 1))

    head_row = 4
    for col, head in enumerate(headers, start=1):
        cell = ws.cell(row=head_row, column=col, value=head)
        cell.font = head_font
        cell.fill = head_fill
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    from openpyxl.styles import PatternFill as _Fill
    flagged_fill = _Fill("solid", fgColor="FDE2E1")
    for index, row in enumerate(rows):
        marked = bool(highlight_rows) and index in highlight_rows
        for c, value in enumerate(row, start=1):
            header = headers[c - 1] if c - 1 < len(headers) else ""
            # الأرقام بتتكتب أرقام حقيقية (ينفع يجمعها ويرتبها)، والأكواد والتواريخ نص
            shown = excel_value(header, value)
            cell = ws.cell(row=head_row + 1 + index, column=c, value=shown)
            cell.border = border
            cell.alignment = Alignment(horizontal="right", vertical="center", wrap_text=False)
            if isinstance(shown, str) and is_text_column(header):
                cell.number_format = "@"      # الخلية نص صريح: ما يتحولش لرقم لوحده
            if marked:
                cell.fill = flagged_fill
                cell.font = Font(name="Calibri", size=11, bold=True, color="9C0006")

    # عرض الأعمدة في Excel بنفس قاعدة الطباعة: وزن من أطول قيمة، والتاريخ/الرقم وزنهم أقل
    padded = [list(r) + [""] * (len(headers) - len(r)) for r in rows[:400]]
    shares = column_shares(headers, padded)
    total_chars = 110.0
    for col in range(1, len(headers) + 1):
        width = shares[col - 1] * total_chars
        ws.column_dimensions[get_column_letter(col)].width = min(max(width, 8), 48)

    # نفس قاعدة الطباعة: أكتر من ٧ أعمدة = عرضي، وكل الأعمدة تدخل في عرض الصفحة
    ws.page_setup.orientation = "landscape" if len(headers) > 7 else "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    # جداول عريضة جدًا (زي مصفوفة الأيام ٣١ عمود): ما نضغطهاش في صفحة واحدة،
    # عشان تتطبع على أكتر من صفحة بعرض مقروء بدل ما تتصغّر لخط مش مقروء.
    if len(headers) > 20:
        ws.sheet_properties.pageSetUpPr.fitToPage = False
    else:
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
    ws.print_title_rows = "%d:%d" % (head_row, head_row)   # رأس الجدول في كل صفحة
    ws.print_options.horizontalCentered = True
    ws.freeze_panes = ws.cell(row=head_row + 1, column=1)
    if rows:
        ws.auto_filter.ref = "A%d:%s%d" % (head_row, get_column_letter(len(headers)), head_row + len(rows))

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


def import_template_bytes(title, headers, instructions=(), sheet_name="نموذج"):
    """نموذج استيراد بعناوين في الصف الأول.

    يختلف عن تقارير xlsx_bytes التي تضع عنوانًا وتاريخًا فوق العناوين: النموذج يجب أن
    يُقرأ ويُعاد استيراده كما هو، والتعليمات في ورقة منفصلة حتى لا تختلط بالبيانات.
    """
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = (sheet_name or "نموذج")[:31]
    ws.sheet_view.rightToLeft = True
    head_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    head_fill = PatternFill("solid", fgColor="1F3864")
    for col, head in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col, value=head)
        cell.font = head_font
        cell.fill = head_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(col)].width = min(max(len(str(head)) + 3, 12), 30)
    ws.freeze_panes = "A2"
    if instructions:
        sheet = wb.create_sheet("تعليمات")
        sheet.sheet_view.rightToLeft = True
        sheet.cell(row=1, column=1, value=title).font = Font(size=13, bold=True)
        for index, line in enumerate(instructions, start=3):
            sheet.cell(row=index, column=1, value=line)
        sheet.column_dimensions["A"].width = 95
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


def _register_arabic_fonts():
    """يسجّل الخط المختار (نسخ افتراضيًا) — بيتقرا من الإعدادات كل مرة."""
    return pdf_fonts.register()


def employee_pdf_bytes(title, subtitle, photo_path, fields, transactions, decisions,
                       empty_texts=None):
    """PDF استعلام الموظف: A4 رأسي من اليمين لليسار، بصورة الموظف وبياناته وسجلاته.

    يطبع ما تعرضه شاشة الاستعلام لنفس الموظف فقط، مع ترقيم الصفحات.
    """
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.lib.utils import ImageReader
    from reportlab.pdfgen import canvas as pdfcanvas
    from reportlab.platypus import (Image, Paragraph, SimpleDocTemplate, Spacer, Table,
                                    TableStyle)

    info = _register_arabic_fonts()
    bold = "Arabic-Bold" if info["bold_available"] else "Arabic"
    empty_texts = empty_texts or {}

    class NumberedCanvas(pdfcanvas.Canvas):
        """يرسم «صفحة X من Y» في كل صفحة بعد معرفة العدد النهائي."""

        def __init__(self, *args, **kwargs):
            pdfcanvas.Canvas.__init__(self, *args, **kwargs)
            self._pages = []

        def showPage(self):
            self._pages.append(dict(self.__dict__))
            self._startPage()

        def save(self):
            total = len(self._pages)
            for state in self._pages:
                self.__dict__.update(state)
                self.setFont("Arabic", 8)
                self.setFillColor(colors.grey)
                self.drawCentredString(A4[0] / 2.0, 8 * mm,
                                       shape("صفحة %d من %d" % (self._pageNumber, total)))
                pdfcanvas.Canvas.showPage(self)
            pdfcanvas.Canvas.save(self)

    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4, rightMargin=14 * mm, leftMargin=14 * mm,
                            topMargin=12 * mm, bottomMargin=16 * mm, title=title)
    title_style = ParagraphStyle("et", fontName=bold, fontSize=18, alignment=1,
                                 spaceAfter=4, leading=24)
    sub_style = ParagraphStyle("es", fontName="Arabic", fontSize=11, alignment=1,
                               textColor=colors.grey, leading=14)
    section_style = ParagraphStyle("esec", fontName=bold, fontSize=14, alignment=2,
                                   spaceBefore=8, spaceAfter=4, textColor=colors.HexColor("#1F3864"))
    cell_style = ParagraphStyle("ec", fontName="Arabic", fontSize=11, leading=15, alignment=1,
                                splitLongWords=0)
    label_style = ParagraphStyle("el", fontName=bold, fontSize=11, leading=15, alignment=2)
    empty_style = ParagraphStyle("ee", fontName="Arabic", fontSize=11, alignment=2,
                                 textColor=colors.grey)

    def _table(headers, rows):
        data = [[Paragraph(shape(h), ParagraphStyle("h", fontName=bold, fontSize=11,
                                                    leading=14, alignment=1,
                                                    textColor=colors.black))
                 for h in headers]]
        for row in rows:
            data.append([Paragraph(shape(_clean(v)), cell_style) for v in row])
        table = Table(data, repeatRows=1, hAlign="CENTER")
        table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#D9D9D9")),
            ("LINEBELOW", (0, 0), (-1, 0), 1.0, colors.black),
            ("GRID", (0, 0), (-1, -1), 0.5, colors.black),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F5F5F5")]),
            ("LEFTPADDING", (0, 0), (-1, -1), 5),
            ("RIGHTPADDING", (0, 0), (-1, -1), 5),
            ("TOPPADDING", (0, 0), (-1, -1), 5),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
        ]))
        return table

    story = [Paragraph(shape(title), title_style), Paragraph(shape(arabize_dates(subtitle)), sub_style),
             Spacer(1, 6)]

    # الصورة + البيانات في كتلة واحدة أعلى الصفحة
    photo_cell = ""
    if photo_path:
        try:
            reader = ImageReader(photo_path)
            width, height = reader.getSize()
            max_w, max_h = 34 * mm, 44 * mm
            scale = min(max_w / float(width), max_h / float(height))
            photo_cell = Image(photo_path, width=width * scale, height=height * scale)
        except Exception:
            photo_cell = ""

    pairs = [(label, value) for label, value in fields if _clean(value) not in ("", None)]
    rows = []
    for index in range(0, len(pairs), 2):
        chunk = pairs[index:index + 2]
        row = []
        for label, value in chunk:
            row.extend([Paragraph(shape(label), label_style), Paragraph(shape(_clean(value)), cell_style)])
        while len(row) < 4:
            row.extend([Paragraph("", cell_style), Paragraph("", cell_style)])
        rows.append(row)
    # عرض أوسع للتسميات عشان ما تتقطعش كلمة على سطرين
    info = Table(rows, colWidths=[38 * mm, 48 * mm, 38 * mm, 48 * mm], hAlign="CENTER")
    info.setStyle(TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LINEBELOW", (0, 0), (-1, -2), 0.25, colors.HexColor("#E0E0E0")),
        ("TOPPADDING", (0, 0), (-1, -1), 2),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
    ]))
    if photo_cell:
        header_block = Table([[info, photo_cell]], colWidths=[172 * mm, 34 * mm], hAlign="CENTER")
        header_block.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "TOP"),
                                          ("ALIGN", (1, 0), (1, 0), "RIGHT")]))
        story.append(header_block)
    else:
        story.append(info)

    story.append(Paragraph(shape("المعاملات"), section_style))
    if transactions:
        story.append(_table(["النوع", "التاريخ", "البيان", "التفاصيل", "الحالة", "تاريخ الرد",
                             "إلى تاريخ"], transactions))
    else:
        story.append(Paragraph(shape(empty_texts.get("transactions", "لا توجد معاملات.")),
                               empty_style))

    story.append(Paragraph(shape("القرارات"), section_style))
    if decisions:
        story.append(_table(["نوع القرار", "رقم القرار", "من تاريخ", "إلى تاريخ", "ملاحظات"],
                            decisions))
    else:
        story.append(Paragraph(shape(empty_texts.get("decisions", "لا توجد قرارات.")), empty_style))

    doc.build(story, canvasmaker=NumberedCanvas)
    buf.seek(0)
    return buf


# ---------- توزيع عرض الأعمدة ----------
_SHORT_HEAD = ("تاريخ", "المدة", "السنة", "الشهر", "الوقت", "الساعات", "الدقائق", "العدد",
               "رقم", "السن", "العمر", "النسبة")
_TEXT_HEAD = ("الاسم", "الموضوع", "البيان", "ملاحظات", "السبب", "العنوان", "الوظيفة",
              "المنطقة", "الادارة", "الإدارة", "الوصف", "الشرح", "الملاحظة", "الجهة")

_DATE_VALUE = re.compile(r"^\s*\d{1,4}[/.\-]\d{1,2}[/.\-]\d{1,4}\s*$")
_NUMBER_VALUE = re.compile(r"^\s*[\d,.]+\s*$")


def _column_kind(head, values):
    """نوع العمود: قصير (تاريخ/رقم) أو نص طويل أو عادي."""
    text = str(head or "")
    if any(word in text for word in _SHORT_HEAD):
        return "short"
    if any(word in text for word in _TEXT_HEAD):
        return "text"
    sample = [v for v in values if str(v).strip()]
    if sample:
        short = sum(1 for v in sample
                    if _DATE_VALUE.match(str(v)) or _NUMBER_VALUE.match(str(v)))
        if short >= 0.6 * len(sample):
            return "short"
    return "normal"


def _distribute(values, mins, maxs):
    """توزيع نسب بحد أدنى وأقصى لكل عمود، والباقي بيتوزّع على الأعمدة الحرة."""
    count = len(values)
    total = sum(values) or 1
    shares = [value / total for value in values]
    for _ in range(8):
        over = [i for i in range(count) if shares[i] > maxs[i] + 1e-9]
        under = [i for i in range(count) if shares[i] < mins[i] - 1e-9]
        if not over and not under:
            break
        pinned = sorted(set(over) | set(under))
        for index in over:
            shares[index] = maxs[index]
        for index in under:
            shares[index] = mins[index]
        free = [i for i in range(count) if i not in pinned]
        if not free:
            break
        remaining = 1.0 - sum(shares[i] for i in pinned)
        pool = sum(shares[i] for i in free) or 1
        for index in free:
            shares[index] = max(remaining, 0) * shares[index] / pool
    total = sum(shares) or 1
    return [share / total for share in shares]


def column_shares(headers, rows, min_share=0.06):
    """نسبة عرض كل عمود من عرض الصفحة.

    الوزن من أطول قيمة في العمود (ومتوسط طول القيم)، مع معامل لنوع العمود:
    الأعمدة النصية زي الاسم/الموضوع وزنها أكبر، والتواريخ والأرقام وزنها أصغر.
    وفيه حد أدنى لكل عمود يكفي أطول قيمة فيه، وحد أقصى للنوع (التاريخ/الرقم
    ما ياخدش أكتر من ١٤٪ من العرض) عشان عمود التاريخ ما ياخدش مساحة الاسم.
    """
    count = max(len(headers), 1)
    weights, kinds, longest_list = [], [], []
    for index in range(count):
        values = [str(row[index]) for row in rows
                  if index < len(row) and str(row[index]).strip()]
        longest = max([len(str(headers[index]))] + [len(v) for v in values] or [6])
        average = (sum(len(v) for v in values) / len(values)) if values else 0
        kind = _column_kind(headers[index], values)
        factor = {"short": 0.5, "text": 1.4}.get(kind, 1.0)
        weight = max(0.65 * longest + 0.35 * average, 5.0) * factor
        weights.append(weight)
        kinds.append(kind)
        longest_list.append(longest)

    # الحد الأدنى: مساحة تكفي أطول قيمة في العمود
    needed = [longest + 2 for longest in longest_list]
    needed_total = sum(needed) or 1
    mins = [max(min_share, min(0.40, share * 0.98)) for share in
            [value / needed_total for value in needed]]
    caps = {"short": 0.14, "text": 0.45, "normal": 0.32}
    maxs = [max(caps[kinds[index]], mins[index]) for index in range(count)]
    return _distribute(weights, mins, maxs)


def arabize_dates(text):
    """أي تاريخ جوّه نص (زي سطر الفترة) يتحوّل dd/mm/yyyy بأرقام عربية-هندية."""
    text = "" if text is None else str(text)
    text = re.sub(r"\d{4}-\d{2}-\d{2}",
                  lambda m: textnorm.display_date(m.group(0), arabic=True), text)
    text = re.sub(r"(?<![\d/])(\d{1,2}/\d{1,2}/\d{4})(?![\d/])",
                  lambda m: textnorm.arabic_digits(m.group(1)), text)
    return text


def pdf_bytes(title, headers, rows, subtitle="", col_shares=None, arabic_digits=False,
              user="", serial=True):
    """تقرير PDF من اليمين لليسار، بترتيب أعمدة يبدأ من اليمين.

    - العنوان كبير، وتحته سطر باسم التقرير وتاريخ الطباعة.
    - رأس الجدول بيتكرر في كل صفحة، والصفوف بتبادل لون خفيف، والحواف سودا (ينفع أبيض وأسود).
    - العمود الأول (رقم الأداء/الاسم) على اليمين: بنعكس ترتيب الأعمدة قبل الرسم لأن
      ReportLab بيرسم من الشمال.
    - نص الخلايا باراجراف بيلفّ جوّه العمود، فمفيش قص، وعرض الأعمدة بيتوزّع على المساحة.
    - ترقيم «صفحة X من Y» في كل صفحة، وفواصل الصفحات ما بتقطعش صف (كل صف بلوك واحد).
    - لو الأعمدة كتير بنحوّل لعرضي بدل ما نصغّر الخط.
    - `arabic_digits=True` بيطبع الأرقام عربية-هندية زي ورقة السركي.
    """
    # نفس قاعدة الإكسل: الاسم الفاضي بيتكمّل من ملف الموظفين
    rows = empnames.fill_table(list(headers), rows)
    if serial and list(headers)[:1] != [SERIAL_LABEL]:
        # المسلسل أول عمود على الورق كمان (طلب المستخدم ٢١/١٢)
        headers = [SERIAL_LABEL] + list(headers)
        rows = [[index + 1] + list(row) for index, row in enumerate(rows)]
        if col_shares:
            col_shares = [0.5] + list(col_shares)
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.pdfgen import canvas as pdfcanvas
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    info = pdf_fonts.register()
    bold = "Arabic-Bold" if info["bold_available"] else "Arabic"

    # كل تواريخ القالب dd/mm/yyyy بأرقام عربية-هندية (هيدر وفوتر)
    _now = datetime.now()
    printed = "%s %s" % (textnorm.display_date(_now.date().isoformat(), arabic=True),
                         textnorm.arabic_digits(_now.strftime("%H:%M")))
    if not user:
        # اسم المستخدم في الفوتر من غير ما نلمس كل شاشة بتبعت PDF
        try:
            from flask import session
            user = (session.get("user") or {}).get("username") or ""
        except Exception:               # noqa: BLE001 — بره سياق الطلب (اختبارات)
            user = ""
    columns = len(headers)
    # الأعمدة الكتير بتروح عرضي بدل ما الخط يصغر لحد ما يبقى مش مقروء
    wide = columns > 7          # قرار المستخدم: أكتر من ٧ أعمدة = عرضي تلقائي
    pagesize = landscape(A4) if wide else A4
    margin = 10 * mm
    body_size = 13 if columns <= 4 else (12 if columns <= 7 else (10.5 if columns <= 11 else
                                                                 (9 if columns <= 16 else 7.5)))
    head_size = body_size + 1

    class NumberedCanvas(pdfcanvas.Canvas):
        """يضيف «صفحة X من Y» أسفل كل صفحة، ويضبط اتجاه المستند لليمين."""

        def __init__(self, *args, **kwargs):
            pdfcanvas.Canvas.__init__(self, *args, **kwargs)
            self._pages = []

        def showPage(self):
            self._pages.append(dict(self.__dict__))
            self._startPage()

        def save(self):
            total = len(self._pages)
            for number, state in enumerate(self._pages, start=1):
                self.__dict__.update(state)
                try:
                    self.setViewerPreference("Direction", "R2L")
                except Exception:
                    pass
                self.setFont("Arabic", 10)
                self.setFillColor(colors.black)
                from sarky_print import arabic_digits as _ar
                import re as _re
                self.setFillColor(colors.HexColor("#10253F"))
                # نفس تشكيل النص المستخدم في الجداول، من غير وسوم الخطوط (canvas)
                page_text = _re.sub(r"<[^>]+>", "",
                                    shape("صفحة %s من %s" % (_ar(number), _ar(total))))
                self.drawRightString(pagesize[0] - margin, 7 * mm, page_text)
                # الخط العربي مفيهوش الشّرطة «-»، فبنكتب التاريخ بنقط زي الهيدر
                # تاريخ الطباعة باراجراف (مش نص خام) عشان الخط البديل يغطي «/»
                foot_style = ParagraphStyle("foot", fontName="Arabic", fontSize=9,
                                            alignment=0, textColor=colors.HexColor("#10253F"))
                para = Paragraph(shape(printed), foot_style)
                width_used, height_used = para.wrap(90 * mm, 10 * mm)
                para.drawOn(self, margin, 4 * mm)
                self.setStrokeColor(colors.black)
                self.setLineWidth(0.6)
                self.line(margin, 12 * mm, pagesize[0] - margin, 12 * mm)
                pdfcanvas.Canvas.showPage(self)
            pdfcanvas.Canvas.save(self)

    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=pagesize, rightMargin=margin, leftMargin=margin,
                            topMargin=margin, bottomMargin=14 * mm, title=title,
                            author="الأرشيف الإلكتروني")

    title_style = ParagraphStyle("t", fontName=bold, fontSize=20, alignment=2,
                                 spaceAfter=3, leading=27)
    sub_style = ParagraphStyle("s", fontName="Arabic", fontSize=11, alignment=2,
                               textColor=colors.black, leading=15)
    # الجداول العريضة جدًا: نسمح بتقسيم الكلمات الطويلة (رقم قومي مثلًا) عشان ما يخرجش بره الخانة
    # كل الخلايا في النص (طلب المستخدم ٢١/١٢)، وأعمدة النص الطويل بس تفضل من اليمين
    cell_style = ParagraphStyle("c", fontName="Arabic", fontSize=body_size,
                                leading=body_size + 3, alignment=1,
                                splitLongWords=1 if columns > 12 else 0)
    cell_right = ParagraphStyle("cr", parent=cell_style, alignment=2)
    head_style = ParagraphStyle("h", fontName=bold, fontSize=head_size,
                                leading=head_size + 4, alignment=1,
                                textColor=colors.black)
    head_right = ParagraphStyle("hr", parent=head_style, alignment=2)

    # ===== هيدر بقالب ورقة السركي: عنوان + ليبل رمادي فوق مستطيل قيم =====
    import sarky_print as _sarky
    label_style = ParagraphStyle("hl", fontName=bold, fontSize=11, alignment=1, leading=15)
    value_style = ParagraphStyle("hv", fontName=bold, fontSize=12, alignment=1, leading=17,
                                 textColor=colors.HexColor(_sarky.VALUE_INK))
    period_text = arabize_dates(subtitle) or "كل الفترات"
    printed_text = printed + (" · " + user if user else "")
    labels = [Paragraph(shape(text), label_style)
              for text in ("التقرير", "الفترة", "تاريخ الطباعة")]
    values = [Paragraph(shape(text), value_style)
              for text in (title, period_text, printed_text)]
    usable = pagesize[0] - 2 * margin
    weights = [3.0, 3.0, 2.6]
    gaps = _sarky.HEADER_GAP * (len(weights) - 1)
    inner = usable - 2 * _sarky.HEADER_PAD - gaps
    total_w = sum(weights)
    widths_h = [inner * w / total_w for w in weights]

    def _spread(cells, style_fill=None):
        row, cols = [], []
        for index, (cell, width) in enumerate(zip(cells, widths_h)):
            if index:
                row.append("")
                cols.append(_sarky.HEADER_GAP)
            row.append(cell)
            cols.append(width)
        table = Table([row], colWidths=cols, hAlign="CENTER")
        rules = [("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                 ("TOPPADDING", (0, 0), (-1, -1), 6),
                 ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
                 ("LEFTPADDING", (0, 0), (-1, -1), 4),
                 ("RIGHTPADDING", (0, 0), (-1, -1), 4)]
        if style_fill:
            for column in range(0, len(cols), 2):
                rules.append(("BACKGROUND", (column, 0), (column, 0),
                              colors.HexColor(style_fill)))
        table.setStyle(TableStyle(rules))
        return table

    label_table = _spread(labels, _sarky.LABEL_FILL)
    value_table = _spread(values)
    value_rules = [("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                   ("TOPPADDING", (0, 0), (-1, -1), 7),
                   ("BOTTOMPADDING", (0, 0), (-1, -1), 7),
                   ("BACKGROUND", (0, 0), (-1, -1), colors.white)]
    for column in range(0, len(value_table._colWidths), 2):
        value_rules.append(("BOX", (column, 0), (column, 0), 0.5,
                            colors.HexColor("#A6A6A6")))
    value_table.setStyle(TableStyle(value_rules))
    frame = Table([[value_table]], colWidths=[usable], hAlign="CENTER")
    frame.setStyle(TableStyle([
        ("BOX", (0, 0), (-1, -1), 0.9, colors.black),
        ("LEFTPADDING", (0, 0), (-1, -1), _sarky.HEADER_PAD),
        ("RIGHTPADDING", (0, 0), (-1, -1), _sarky.HEADER_PAD),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]))
    story = [label_table, Spacer(1, 2), frame, Spacer(1, 10)]

    # العمود الأول على اليمين: نعكس الترتيب
    ordered_headers = list(reversed(headers))
    keep_right = [str(label or "").strip() in LONG_TEXT_LABELS for label in ordered_headers]
    data = [[Paragraph(shape(h), head_right if keep_right[i] else head_style)
             for i, h in enumerate(ordered_headers)]]
    for row in rows:
        values = list(row)
        values += [""] * (len(headers) - len(values))
        shown = [_print_cell(v) for v in reversed(values)]
        if arabic_digits:
            shown = [textnorm.arabic_digits(text) for text in shown]
        data.append([Paragraph(shape(text), cell_right if keep_right[i] else cell_style)
                     for i, text in enumerate(shown)])

    available = pagesize[0] - 2 * margin
    count = max(len(ordered_headers), 1)
    # عرض الأعمدة: وزن من أطول قيمة في كل عمود، والتاريخ/الرقم وزنهم أقل من الاسم/الموضوع
    ordered_rows = []
    for row in rows:
        values = list(row) + [""] * (len(headers) - len(row))
        ordered_rows.append(list(reversed(values)))
    shares = column_shares(ordered_headers, ordered_rows)
    if serial and ordered_headers and ordered_headers[-1] == SERIAL_LABEL and len(shares) > 1:
        # عمود المسلسل آخر الأعمدة بعد القلب (أول عمود على الورق): عرض كافٍ لرأسه
        shares = list(shares)
        shares[-1] = max(shares[-1], 0.085)
        total = sum(shares) or 1
        shares = [share / total for share in shares]
    if col_shares:
        # نسب جاهزة من الشاشة اللي بتطبع (بتتقلب لأن الرسم من الشمال)، وبنسيب لها الحد الأدنى
        given = list(reversed(col_shares))[:count]
        given += [1.0 / count] * (count - len(given))
        total_share = sum(given) or 1
        given = [share / total_share for share in given]
        mins = [min(share, 0.45) for share in shares]
        shares = _distribute(given, mins, [0.45] * count)
    widths = [available * share for share in shares]
    scale = available / sum(widths)
    widths = [value * scale for value in widths]
    table = Table(data, colWidths=widths, repeatRows=1, hAlign="CENTER")
    table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#D9D9D9")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.black),
        ("GRID", (0, 0), (-1, -1), 0.8, colors.black),
        ("LINEBELOW", (0, 0), (-1, 0), 1.4, colors.black),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F5F5F5")]),
        ("LEFTPADDING", (0, 0), (-1, -1), 4),
        ("RIGHTPADDING", (0, 0), (-1, -1), 4),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]))
    story.append(table)
    doc.build(story, canvasmaker=NumberedCanvas)
    buf.seek(0)
    return buf


# ---------------------------------------------------------------------------
# السيرة الذاتية (CV) بالعربي — عمود جانبي أخضر داكن + عمود رئيسي، A4
# ---------------------------------------------------------------------------

CV_GREEN = "#2e5a52"


def cv_pdf(employee, sections, experience):
    """سيرة ذاتية بالعربي (RTL) على A4: عمود جانبي أخضر داكن + عمود رئيسي.

    مرسومة على canvas مباشرة (مش جداول متداخلة) عشان التخطيط يبقى ثابت ومظبوط.
    """
    from io import BytesIO

    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.utils import ImageReader
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfgen import canvas as pdfcanvas

    info = pdf_fonts.register()
    font = "Arabic"
    bold = "Arabic-Bold" if info["bold_available"] else "Arabic"

    W, H = A4
    green = colors.HexColor(CV_GREEN)
    white = colors.white
    dark = colors.HexColor("#1c2434")
    muted = colors.HexColor("#5a6764")
    head_h = 96
    side_w = 172
    side_x = W - side_w          # العمود الجانبي على اليمين (RTL)
    pad = 16

    buffer = BytesIO()
    pdf = pdfcanvas.Canvas(buffer, pagesize=A4)
    pdf.setTitle("السيرة الذاتية — %s" % (employee.get("name") or ""))

    def plain(text):
        """تشكيل عربي بدون وسوم — وخط النسخ ما فيهوش / - — · • فبنبدلهم بعلامات موجودة."""
        text = str(text or "")
        for bad, good in (("/", "٫"), ("-", "٫"), ("—", "،"), ("–", "،"), ("·", "،"),
                          ("•", ""), ("(", "﴿"), (")", "﴾")):
            text = text.replace(bad, good)
        try:
            import arabic_reshaper
            from bidi.algorithm import get_display
            return get_display(arabic_reshaper.reshape(text))
        except Exception:
            return text

    def wrap(text, width, size, bold_font=False):
        """يقسّم النص لسطور بعرض معيّن (كلمة بكلمة)."""
        face = bold if bold_font else font
        words = str(text or "").split()
        lines, current = [], ""
        for word in words:
            trial = (current + " " + word).strip()
            if pdfmetrics.stringWidth(plain(trial), face, size) <= width or not current:
                current = trial
            else:
                lines.append(current)
                current = word
        if current:
            lines.append(current)
        return lines

    def draw_right(text, x_right, y, size=9, color=dark, bold_font=False):
        face = bold if bold_font else font
        shown = plain(text)
        pdf.setFont(face, size)
        pdf.setFillColor(color)
        pdf.drawString(x_right - pdfmetrics.stringWidth(shown, face, size), y, shown)

    def draw_wrapped(text, x_right, y, width, size=9, color=dark, bold_font=False, leading=None):
        leading = leading or size * 1.55
        for line in wrap(text, width, size, bold_font):
            draw_right(line, x_right, y, size, color, bold_font)
            y -= leading
        return y

    # ---------- الترويسة ----------
    pdf.setFillColor(green)
    pdf.rect(0, H - head_h, W, head_h, stroke=0, fill=1)
    draw_right(employee.get("name") or "—", W - pad, H - 34, 20, white, True)
    sub = employee.get("job_title") or "—"
    if employee.get("department"):
        sub += " — " + str(employee["department"])
    if employee.get("region"):
        sub += " · " + str(employee["region"])
    draw_right(sub, W - pad, H - 54, 10, white)
    y = H - 70
    if sections.get("summary"):
        y = draw_wrapped(sections["summary"], W - pad, y, W - 2 * pad, 9, white, leading=13)

    # ---------- العمود الجانبي: الصورة + بيانات التواصل بس ----------
    top = H - head_h
    pdf.setFillColor(green)
    pdf.rect(side_x, 0, side_w, top, stroke=0, fill=1)
    sx = W - pad
    inner = side_w - 2 * pad
    sy = top - 20

    def side_head(title):
        nonlocal sy
        pdf.setStrokeColor(white)
        pdf.setLineWidth(1)
        pdf.roundRect(side_x + pad, sy - 16, inner, 18, 8, stroke=1, fill=0)
        draw_right(title, sx, sy - 11, 10, white, True)
        sy -= 28

    def side_item(text, size=9.5):
        nonlocal sy
        sy = draw_wrapped(text, sx, sy, inner, size, white, leading=14)

    # الصورة فوق في العمود الجانبي
    photo = employee.get("photo_path")
    if photo:
        try:
            import os
            if os.path.exists(photo):
                pdf.drawImage(ImageReader(photo), side_x + (side_w - 90) / 2.0, sy - 96,
                              90, 90, mask="auto")
                sy -= 106
        except Exception:
            pass

    side_head("بيانات الاتصال")
    contact = []
    if employee.get("mobile"):
        contact.append("هاتف: " + str(employee["mobile"]))
    if employee.get("home_phone"):
        contact.append("تليفون: " + str(employee["home_phone"]))
    if employee.get("address"):
        contact.append(str(employee["address"]))
    if employee.get("city"):
        place = str(employee["city"])
        if employee.get("governorate"):
            place += " — " + str(employee["governorate"])
        contact.append(place)
    for line in (contact or ["مفيش بيانات اتصال مسجلة"]):
        side_item(line)
        sy -= 4

    # ---------- العمود الرئيسي: كل البيانات في أقسام مرتّبة، موزّعة على طول الورقة ----------
    mx = side_x - pad
    main_w = mx - pad
    bottom_limit = 34

    # (١) نبني الأقسام ونقيس ارتفاعها الأول من غير رسم
    blocks = []          # [(title, [(text, size, bold, color, leading), ...])]

    # كل بيان في سطر «تسمية: قيمة» (طلب المستخدم ٢٠/١٢: الوظيفة والتبعية الفنية والمنطقة كمان)
    personal_pairs = [
        ("الاسم", str(employee.get("name") or "")),
        ("رقم الأداء", str(employee.get("code") or "")),
        ("تاريخ الميلاد", _arabic_date(employee.get("birth_date")) or ""),
        ("الرقم القومي", str(employee.get("national_id") or "")),
        ("الموبايل", str(employee.get("mobile") or "")),
        ("تليفون المنزل", str(employee.get("home_phone") or "")),
        ("العنوان", str(employee.get("address") or "")),
        ("المدينة / المحافظة", " — ".join(str(x) for x in (employee.get("city"),
                                                            employee.get("governorate")) if x)),
    ]
    personal_pairs = [(label, value) for label, value in personal_pairs if value.strip()]
    job_pairs = [
        ("رقم الأداء", str(employee.get("code") or "")),
        ("الوظيفة", str(employee.get("job_title") or "")),
        ("التبعية الفنية", str(employee.get("technical_dep") or employee.get("department") or "")),
        ("المنطقة", str(employee.get("region") or "")),
        ("تاريخ التعيين", _arabic_date(employee.get("hire_date")) or ""),
        ("بداية الخبرة", _arabic_date(employee.get("experience_start")) or ""),
        ("آخر ترقية", _arabic_date(employee.get("last_promotion_date")) or ""),
        ("الموقع", str(employee.get("site") or "")),
    ]
    job_pairs = [(label, value) for label, value in job_pairs if value.strip()]
    # الترتيب المطلوب (٢١/١٢): بيانات الموظف ← البيانات الوظيفية ← المؤهل والتعليم ← الخبرة
    blocks.append(("بيانات الموظف", [("__PERSONAL__", 0, False, dark, 0)]))
    blocks.append(("البيانات الوظيفية", [("__FACTS__", 0, False, dark, 0)]))
    edu_lines = [(employee.get("qual") or employee.get("qual_type") or "—", 11, True, dark, 15)]
    edu_meta = " · ".join(str(x) for x in (employee.get("specialization"), employee.get("university"),
                                           _arabic_date(employee.get("grad_year"))) if x)
    if edu_meta:
        edu_lines.append((edu_meta, 10, False, muted, 15))
    blocks.append(("المؤهل والتعليم", edu_lines))

    exp_lines = []
    if experience:
        for item in experience[:10]:
            period = _arabic_date(item.get("start")) or "—"
            finish = _arabic_date(item.get("end")) if item.get("end") else "حتى الآن"
            meta = "%s — %s" % (period, finish)
            if item.get("place"):
                meta += " · " + str(item["place"])
            if item.get("no"):
                meta += " · قرار " + str(item["no"])
            exp_lines.append((item.get("title") or "—", 11, True, dark, 15))
            exp_lines.append((meta, 10, False, muted, 15))
    else:
        exp_lines.append(("مفيش معاملات أو قرارات مسجلة.", 10, False, muted, 15))
    blocks.append(("الخبرة العملية", exp_lines))

    for title, key in (("الدورات", "courses"), ("اللغات", "languages"), ("أبرز المهارات", "skills")):
        items = [line.strip() for line in (sections.get(key) or "").splitlines() if line.strip()]
        if items:
            blocks.append((title, [("•  " + item, 10.5, False, dark, 16) for item in items]))

    # (٢) قياس: عدد السطور × ارتفاع السطر + ارتفاع عنوان القسم
    def facts_height(pairs=None):
        pairs = job_pairs if pairs is None else pairs
        rows = (len(pairs) + 1) // 2
        return rows * 34

    def block_height(block, scale=1.0):
        title, lines = block
        height = 26                                    # عنوان القسم
        for text, size, bold_font, color, leading in lines:
            if text == "__FACTS__":
                height += facts_height(job_pairs)
                continue
            if text == "__PERSONAL__":
                height += facts_height(personal_pairs)
                continue
            height += max(1, len(wrap(text, main_w, size, bold_font))) * leading * scale
        return height

    available = (top - 16) - bottom_limit - 96      # هامش أمان عشان آخر سطر ما يتقطعش
    content = sum(block_height(block) for block in blocks)
    # لو المحتوى أطول من الصفحة: بنقلّل المسافات بين السطور شوية بدل ما الكلام يتقطع
    scale = 1.0
    minimum_gap = 8
    if blocks and content + minimum_gap * (len(blocks) + 1) > available * 0.98:
        scale = max(0.72, (available - minimum_gap * (len(blocks) + 1)) / float(content))
    gap = max(4, (available - content * scale) / (len(blocks) + 1)) if blocks else 6

    # (٣) الرسم بالتوزيع
    my = top - 16 - gap
    for title, lines in blocks:
        pdf.setFillColor(green)
        pdf.roundRect(pad, my - 20, main_w, 22, 8, stroke=0, fill=1)
        draw_right(title, mx, my - 15, 12.5, white, True)
        my -= 32
        for text, size, bold_font, color, leading in lines:
            if text in ("__FACTS__", "__PERSONAL__"):
                pairs = job_pairs if text == "__FACTS__" else personal_pairs
                half = (len(pairs) + 1) // 2
                for index, (label, value) in enumerate(pairs):
                    column = 0 if index < half else 1
                    row = index if column == 0 else index - half
                    x_right = mx - column * (main_w / 2.0 + 6)
                    draw_right(label, x_right, my - row * 34, 8.5, muted)
                    draw_right(value, x_right, my - row * 34 - 13, 11, dark, True)
                my -= facts_height(pairs) * scale
                continue
            my = draw_wrapped(text, mx, my, main_w, size, color, bold_font, leading * scale)
        my -= gap

    pdf.showPage()
    pdf.save()
    buffer.seek(0)
    return buffer


def _arabic_date(value):
    """تاريخ dd/mm/yyyy بأرقام عربية-هندية للـCV (وبيرجّع النص زي ما هو لو مش تاريخ)."""
    import textnorm
    if value in (None, ""):
        return ""
    text = str(value).strip()
    shown = textnorm.display_date(text) if len(text) >= 8 else text
    return shown
