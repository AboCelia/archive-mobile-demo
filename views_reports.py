"""مركز التقارير: تصدير جاهز لكل شاشة + تقرير مخصص باختيار الأعمدة والفترة."""
import re
from datetime import date

from flask import Blueprint, current_app, render_template, request, send_file, url_for

import db
import textnorm
from reports import LONG_TEXT_LABELS, SERIAL_LABEL, pdf_bytes, xlsx_bytes

bp = Blueprint("reports", __name__)

# الأعمدة اللي قيمتها يوم كامل: بتتطبع dd/mm/yyyy بأرقام عربية-هندية زي الأكسس
DATE_COLUMNS = {"from_date", "to_date", "end_date", "birth_date", "company_start",
                "hire_date", "experience_start", "experience_start_adjusted",
                "last_promotion_date", "as_of_date", "due_date", "date_answer",
                "check_in", "check_out", "sector_start"}


def paper_value(column, value):
    """قيمة العمود زي ما تطلع على الورق: تاريخ يوم/شهر/سنة، وأرقام عربية-هندية."""
    if value is None:
        return ""
    if column in DATE_COLUMNS:
        shown = textnorm.display_date(value, arabic=True)
        if shown:
            return shown
    return textnorm.arabic_digits(value)

# تعريف التقارير الجاهزة: (المفتاح، العنوان، الجدول، تاريخ الفلترة، الأعمدة)
REPORTS = {
    "employees": {
        "title": "بيانات الموظفين",
        "sql": "SELECT * FROM employees WHERE active=1 ORDER BY name",
        "date_field": None,
        "category": ("department", "القسم"),
        "columns": [("code", "رقم الأداء"), ("name", "الاسم"), ("national_id", "الرقم القومي"),
                    ("region", "المنطقة"), ("department", "القسم"), ("job_title", "الوظيفة"),
                    ("job_code_title", "الوظائف"), ("experience_start", "بداية الخبرة"),
                    ("last_promotion_date", "آخر ترقية"), ("mobile", "الموبايل")],
    },
    # تقرير «rep_emp» في الأكسس: ٢٢ حقل بنفس ترتيب التقرير الأصلي
    "employees_full": {
        "title": "بيانات الموظفين — كامل",
        "sql": "SELECT * FROM employees WHERE active=1 ORDER BY name",
        "date_field": None,
        "category": ("region", "المنطقة"),
        "columns": [("name", "الاسم"), ("code", "رقم الأداء"),
                    ("birth_date", "تاريخ الميلاد"), ("address", "العنوان"),
                    ("city", "المدينة / الحي / القرية"), ("level", "المستوى الوظيفي"),
                    ("company_start", "تاريخ العمل بالشركة"),
                    ("experience_start", "تاريخ بداية الخبرة"),
                    ("job_title", "الوظيفة"), ("technical_dep", "التبعية الفنية"),
                    ("region", "المنطقة"), ("department", "القسم"), ("site", "الموقع"),
                    ("qual_type", "نوع المؤهل"), ("qual", "المؤهل"),
                    ("specialization", "التخصص"), ("grad_year", "سنة التخرج"),
                    ("university", "الجامعة"), ("home_phone", "تليفون المنزل"),
                    ("mobile", "الموبايل"), ("national_id", "الرقم القومي")],
    },
    "promotions": {
        "title": "نتيجة الترقيات",
        "sql": "SELECT * FROM promotions ORDER BY as_of_date DESC, result DESC, employee_code",
        "date_field": "as_of_date",
        "category": None,
        "columns": [("as_of_date", "حتى تاريخ"), ("employee_code", "رقم الأداء"), ("employee_name", "الاسم"),
                    ("job_title", "الوظيفة"), ("region", "المنطقة"), ("job_code_title", "الوظائف"),
                    ("years_experience", "سنين الخبرة"), ("two_year_diff", "فرق السنتين"),
                    ("eligibility", "الاستحقاق"), ("candidate_job", "المرشح عليها"),
                    ("due_date", "تاريخ الاستحقاق")],
    },
    "decisions": {
        "title": "القرارات",
        "sql": "SELECT * FROM decisions ORDER BY from_date DESC",
        "date_field": "from_date",
        # مفيش عمود «قسم» في القرارات: الفلتر على نوع القرار، والمنطقة متاحة في الشاشة
        "category": ("decision_type", "نوع القرار"),
        "columns": [("employee_code", "رقم الأداء"), ("employee_name", "الاسم"),
                    ("decision_type", "نوع القرار"), ("decision_no", "رقم القرار"),
                    ("from_date", "من تاريخ"), ("to_date", "إلى تاريخ"),
                    ("region", "المنطقة"), ("notes", "ملاحظات")],
    },
    "transactions": {
        "title": "المعاملات",
        "sql": "SELECT * FROM transactions ORDER BY from_date DESC",
        "date_field": "from_date",
        "category": ("department", "القسم"),
        "columns": [("direction", "النوع"), ("code", "رقم الأداء"), ("name", "الاسم"),
                    ("department", "القسم"), ("authority", "جهة الإرسال"),
                    ("from_date", "من تاريخ"), ("end_date", "إلى تاريخ"),
                    ("subject", "الموضوع"), ("answer", "الرد")],
    },
    "store": {
        "title": "الحافز",
        "sql": "SELECT * FROM store_moves ORDER BY id DESC",
        "date_field": None,
        "category": ("admin", "الإدارة"),
        "columns": [("employee_code", "رقم الأداء"), ("employee_name", "الاسم"),
                    ("region", "المنطقة"), ("admin", "الإدارة"), ("amount", "القيمة"),
                    ("month", "الشهر")],
    },
    "attendance": {
        "title": "الحضور والانصراف",
        "sql": "SELECT * FROM attendance ORDER BY from_date DESC",
        "date_field": "from_date",
        "category": None,
        "columns": [("code", "رقم الأداء"), ("name", "الاسم"), ("region", "المنطقة"),
                    ("site", "الموقع"), ("check_in", "الحضور"), ("check_out", "الانصراف"),
                    ("from_date", "من تاريخ"), ("to_date", "إلى تاريخ")],
    },
    # ===== تقارير الأكسس الأصلية (الدفعة الرابعة: المعاملات والقرارات) =====
    # rep_alldata_alqesm: «المعاملات» — قائمة واحدة مرتبة برقم الأداء (طلب المستخدم ٢١/١٢)، من غير تجميع بالقسم
    "transactions_dept": {
        "title": "المعاملات",
        "sql": "SELECT * FROM transactions ORDER BY code, region, from_date",
        "from": "transactions t LEFT JOIN employees e ON e.code = t.code",
        "select": "t.*, e.job_title AS job_title",
        "order": "t.code, t.region, t.from_date",
        "date_field": "t.from_date",
        "category": ("department", "القسم"),
        "category_expr": "t.department",
        # ترتيب الورق (طلب المستخدم ٢١/١٢): نوع الحالة بعد الوظيفة مباشرة، ورقم القرار
        # قبل المنطقة، والمنطقة آخر عمود. عمود «القسم» هنا هو نوع الحالة اللي بيكتبه
        # بنفسه في شاشة المعاملات (transactions.department = elqessm في ملفه)،
        # مش قسم الموظف في بياناته.
        "columns": [("code", "رقم الأداء"), ("name", "الاسم"), ("job_title", "الوظيفة"),
                    ("department", "القسم / نوع الحالة"),
                    ("from_date", "من تاريخ"), ("end_date", "إلى تاريخ"),
                    ("subject", "الموضوع"), ("decision_no", "رقم القرار"),
                    ("region", "المنطقة")],
    },
    # rep_serch_alldataalqesm: نفس المعاملات + الملاحظات، وفلتر القسم زي الكومبو في الأكسس
    "transactions_search": {
        "title": "المعاملات — بحث بالقسم",
        "sql": "SELECT * FROM transactions ORDER BY code, region, from_date",
        "from": "transactions t LEFT JOIN employees e ON e.code = t.code",
        "select": "t.*, e.job_title AS job_title",
        "order": "t.code, t.region, t.from_date",
        "date_field": "t.from_date",
        "category": ("department", "القسم"),
        "category_expr": "t.department",
        "columns": [("code", "رقم الأداء"), ("name", "الاسم"), ("job_title", "الوظيفة"),
                    ("from_date", "من تاريخ"), ("end_date", "إلى تاريخ"),
                    ("note", "ملاحظات"), ("region", "المنطقة"),
                    ("department", "القسم"), ("decision_no", "رقم القرار")],
    },
    # rep_serch_kara_vpn: قرارات الموظفين بترتيب الأكسس
    "decisions_search": {
        "title": "قرارات الموظفين — بحث",
        "sql": "SELECT * FROM decisions ORDER BY from_date DESC, employee_name",
        "order": "from_date DESC, employee_name",
        "date_field": "from_date",
        "category": ("decision_type", "نوع القرار"),
        "columns": [("employee_code", "رقم الأداء"), ("employee_name", "الاسم"),
                    ("decision_type", "نوع القرار"), ("from_date", "من تاريخ"),
                    ("to_date", "إلى تاريخ"), ("decision_no", "رقم القرار"),
                    ("notes", "ملاحظات"), ("region", "المنطقة")],
    },
    # reportkararqu: بيانات الموظف مع القرار — ٢٣ حقل بترتيب التقرير الأصلي
    # (عمود path الداخلي مش بيتطبع، زي ما عملنا في rep_emp)
    "employee_decision": {
        "title": "بيانات الموظف مع القرار",
        "sql": "SELECT * FROM decisions ORDER BY from_date DESC, employee_name",
        "from": "decisions d LEFT JOIN employees e ON e.code = d.employee_code",
        "select": ("d.*, e.job_title AS job_title, e.technical_dep AS technical_dep,"
                   " e.birth_date AS birth_date, e.address AS address, e.mobile AS mobile,"
                   " e.department AS emp_department, e.site AS site, e.city AS city,"
                   " e.governorate AS governorate,"
                   " e.experience_start AS experience_start, e.university AS university,"
                   " e.grad_year AS grad_year, e.specialization AS specialization,"
                   " e.qual AS qual"),
        "order": "d.from_date DESC, d.employee_name",
        "date_field": "d.from_date",
        "category": ("decision_type", "نوع القرار"),
        "category_expr": "d.decision_type",
        "columns": [("employee_code", "رقم الاداء"), ("employee_name", "الاسم"),
                    ("job_title", "الوظيفية"), ("technical_dep", "التبعية الفنية"),
                    ("region", "المنطقة"), ("birth_date", "تاريخ الميلاد"),
                    ("address", "العنوان"), ("mobile", "الموبايل"),
                    ("emp_department", "القسم"), ("site", "الموقع"),
                    ("city", "المدينة/الحي/القرية"), ("governorate", "المحافظة"),
                    ("experience_start", "تاريخ بداية الخبرة"), ("university", "الجامعه"),
                    ("grad_year", "سنة التخرج"), ("specialization", "التخصص"),
                    ("qual", "المؤهل"), ("decision_type", "نوع القرار"),
                    ("decision_no", "رقم القرار"), ("from_date", "من تاريخ"),
                    ("to_date", "الى تاريخ"), ("notes", "ملاحظات")],
    },
}



def _connect():
    return db.connect(current_app.config["DB_PATH"])


@bp.route("/reports")
def index():
    conn = _connect()
    counts = {}
    categories = {}
    for key, rep in REPORTS.items():
        table = rep["sql"].split(" FROM ")[1].split()[0]
        counts[key] = conn.execute("SELECT COUNT(*) c FROM %s" % table).fetchone()["c"]
        column = rep.get("category")
        if column:
            categories[key] = conn.execute(
                "SELECT %s v, COUNT(*) c FROM %s WHERE %s IS NOT NULL AND TRIM(%s)<>''"
                " GROUP BY %s ORDER BY c DESC LIMIT 300"
                % (column[0], table, column[0], column[0], column[0])).fetchall()
    conn.close()
    return render_template("reports.html", reports=REPORTS, counts=counts,
                           categories=categories, today=date.today().isoformat())


def _parts(rep):
    """(أعمدة السيلكت، الجدول/الجوين، الترتيب) — القديمة من sql، والجديدة صريحة."""
    if rep.get("from"):
        return rep.get("select") or "*", rep["from"], rep.get("order") or "1"
    tail = rep["sql"].split(" FROM ", 1)[1]
    if " ORDER BY " in tail:
        from_sql, order = tail.split(" ORDER BY ", 1)
    else:
        from_sql, order = tail, rep.get("order") or "1"
    return rep.get("select") or "*", from_sql, order


def _run(key, start, end, category=""):
    rep = REPORTS[key]
    select, from_sql, order = _parts(rep)
    conn = _connect()
    params = []
    where = []
    if rep["date_field"]:
        if start:
            where.append("%s >= ?" % rep["date_field"])
            params.append(start)
        if end:
            where.append("%s <= ?" % rep["date_field"])
            params.append(end)
    column = rep.get("category")
    if column and category:
        where.append("%s = ?" % (rep.get("category_expr") or column[0]))
        params.append(category)
    sql = "SELECT %s FROM %s" % (select, from_sql)
    if where:
        sql += " WHERE " + " AND ".join(where)
    sql += " ORDER BY " + order
    rows = conn.execute(sql, params).fetchall()
    conn.close()
    return rep, rows


SERIAL_KEY = "__serial__"


def paper_columns(rep):
    """أعمدة الورق: كل الأعمدة ما عدا اللي المستخدم طلب يشيلها من الطباعة."""
    hidden = set(rep.get("print_hide") or ())
    return [(column, label) for column, label in rep["columns"] if column not in hidden]


def _print_cells(rep, row, serial=None):
    """خلايا الصف على الورق: نص جاهز + وسم «num» للأرقام عشان ما تتقطعش نصين."""
    cells = []
    for column, label in paper_columns(rep):
        text = textnorm.arabic_digits(serial) if column == SERIAL_KEY else paper_value(
            column, row[column])
        raw = str(text or "")
        numeric = bool(raw) and not re.search(r"[^\d\u0660-\u0669/:.\-\s]", raw)
        # النص الطويل بيتطبع من اليمين، والباقي في النص (طلب المستخدم ٢١/١٢)
        cls = "num" if numeric else ("txt" if label in LONG_TEXT_LABELS else "")
        cells.append({"text": raw, "cls": cls})
    return cells


def _subtitle(rep, start, end, category, count):
    """سطر الهيدر على الورق: الفترة والفلتر وعدد السجلات — من غير ملاحظات شرح."""
    lines = ["الفترة: %s إلى %s" % (paper_value("", start or "البداية"),
                                    paper_value("", end or "النهاية"))]
    column = rep.get("category")
    if column:
        lines.append("%s: %s" % (column[1], paper_value("", category or "الكل")))
    lines.append("عدد السجلات: %s" % textnorm.arabic_digits(count))
    return lines


@bp.route("/reports/<key>/print")
def print_view(key):
    """صفحة طباعة التقرير: نفس الأعمدة والترتيب، أرقام عربية-هندية، من غير ملاحظات."""
    if key not in REPORTS:
        return "تقرير غير معروف", 404
    start = request.args.get("start") or ""
    end = request.args.get("end") or ""
    category = (request.args.get("category") or "").strip()
    rep, rows = _run(key, start, end, category)
    headers = [SERIAL_LABEL] + [label for _c, label in paper_columns(rep)]
    data = [[{"text": textnorm.arabic_digits(index + 1), "cls": "num"}]
            + _print_cells(rep, r, index + 1) for index, r in enumerate(rows)]
    groups = None
    group_field = rep.get("group_by")
    if group_field:
        groups = []
        for row, cells in zip(rows, data):
            label = rep["category"][1] if rep.get("category") else "تصنيف"
            name = (row[group_field] or "").strip() or "بدون %s" % label
            title = "%s: %s" % (label, textnorm.arabic_digits(name))
            if not groups or groups[-1]["title"] != title:
                groups.append({"title": title, "rows": []})
            groups[-1]["rows"].append(cells)
    return render_template("print_report.html", title=rep["title"], headers=headers,
                           rows=data, subtitle=_subtitle(rep, start, end, category, len(rows)),
                           groups=groups, ltr_columns=[], exports=[],
                           back_url=url_for("reports.index"))


@bp.route("/reports/<key>.<fmt>")
def export(key, fmt):
    if key not in REPORTS:
        return "تقرير غير معروف", 404
    start = request.args.get("start") or ""
    end = request.args.get("end") or ""
    category = (request.args.get("category") or "").strip()
    rep, rows = _run(key, start, end, category)
    headers = [SERIAL_LABEL] + [label for _c, label in paper_columns(rep)]
    data = [[index + 1] + [r[c] for c, _l in paper_columns(rep)]
            for index, r in enumerate(rows)]
    subtitle = "الفترة: %s إلى %s" % (start or "البداية", end or "النهاية")
    column = rep.get("category")
    if column:
        subtitle += " · %s: %s" % (column[1], category or "الكل")
    if fmt == "pdf":
        # الورق بأرقام عربية-هندية وتواريخ يوم/شهر/سنة زي الأكسس (الإكسل بيفضل لاتيني)
        paper_rows = [[textnorm.arabic_digits(index + 1)]
                      + [paper_value(c, r[c]) for c, _l in paper_columns(rep)]
                      for index, r in enumerate(rows)]
        buf = pdf_bytes(rep["title"], headers[1:], [row[1:] for row in paper_rows],
                        subtitle=subtitle + " - عدد السجلات: %d" % len(rows),
                        arabic_digits=True)
        return send_file(buf, mimetype="application/pdf", as_attachment=True,
                         download_name="%s.pdf" % key)
    buf = xlsx_bytes(rep["title"], headers[1:], [row[1:] for row in data],
                     sheet_name=rep["title"])
    return send_file(buf, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     as_attachment=True, download_name="%s.xlsx" % key)
