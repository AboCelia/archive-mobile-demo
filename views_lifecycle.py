"""شاشات التواريخ المهمة: سن المعاش، وانتهاء بطاقة الرقم القومي.

التاريخان بيتحسبوا من تاريخ الميلاد / تاريخ الانتهاء المخزَّن، والنتيجة لكل موظف
بتتحسب وقت العرض. كل شاشة ليها فلتر فترة (منتهي بالفعل، هذا الشهر، السنة، لحد شهر
معيّن، خلال عدد شهور) وترتيب بالأقرب، وتصدير Excel وPDF بيقولوا الفلتر والحد المستخدم.
"""
from flask import (Blueprint, current_app, render_template, request, send_file)

import datetime

import agecalc
import db
import textnorm
from reports import pdf_bytes, xlsx_bytes

bp = Blueprint("lifecycle", __name__)

DEFAULT_RETIRE_AGE = 65

PERIODS = [
    ("range", "فترة من تاريخ إلى تاريخ"),
    ("upto", "لحد شهر معيّن (يشمل اللي فات)"),
    ("reached", "اللي حصل بالفعل"),
    ("month", "هذا الشهر"),
    ("year", "هذه السنة"),
    ("next", "خلال عدد شهور قادمة"),
    ("all", "الكل"),
]


def _connect():
    return db.connect(current_app.config["DB_PATH"])


def _period_bounds(period, year, month, months, today, from_date=None, to_date=None):
    """(من، إلى) للفلتر، أو None يعني من غير حدود."""
    if period == "range":
        return from_date, to_date
    if period == "reached":
        return None, today
    if period == "month":
        return agecalc.month_start(today.year, today.month), agecalc.month_end(today.year, today.month)
    if period == "year":
        return agecalc.month_start(today.year, 1), agecalc.month_end(today.year, 12)
    if period == "next":
        months = months if months and months > 0 else 12
        return today + datetime.timedelta(days=1), agecalc.add_months(today, months)
    if period == "upto":
        return None, agecalc.month_end(year, month)
    return None, None


def _period_label(period, year, month, months, from_text="", to_text=""):
    if period == "reached":
        return "اللي حصل بالفعل (حتى اليوم)"
    if period == "month":
        return "هذا الشهر"
    if period == "year":
        return "هذه السنة"
    if period == "range":
        return "فترة من %s إلى %s" % (
            textnorm.display_date(from_text, arabic=True) or "البداية",
            textnorm.display_date(to_text, arabic=True) or "النهاية")
    if period == "next":
        return "خلال %d شهرًا قادمة" % (months if months and months > 0 else 12)
    if period == "upto":
        return "لحد نهاية شهر %02d/%d" % (month, year)
    return "الكل"


def _args():
    today = agecalc.today()
    period = (request.args.get("period") or "upto").strip()
    if period not in [key for key, _label in PERIODS]:
        period = "upto"
    try:
        year = int(request.args.get("year") or today.year)
    except ValueError:
        year = today.year
    try:
        month = int(request.args.get("month") or today.month)
    except ValueError:
        month = today.month
    month = min(max(month, 1), 12)
    try:
        months = int(request.args.get("months") or 12)
    except ValueError:
        months = 12
    import datefix
    from_text = (request.args.get("from_date") or "").strip()
    to_text = (request.args.get("to_date") or "").strip()
    from_date = datefix.to_day(from_text) if from_text else None
    to_date = datefix.to_day(to_text) if to_text else None
    if from_date:
        from datetime import date as _date
        from_date = _date.fromisoformat(from_date)
    if to_date:
        from datetime import date as _date
        to_date = _date.fromisoformat(to_date)
    # فلتر واحد بس: «من تاريخ / إلى تاريخ». لو مفيش تاريخين، بنعرض الكل.
    if from_date or to_date:
        period = "range"
    else:
        period = "all"
    return today, period, year, month, months, from_date, to_date, from_text, to_text


def _filter(items, period, year, month, months, today, from_date=None, to_date=None):
    start, end = _period_bounds(period, year, month, months, today, from_date, to_date)
    out = []
    for item in items:
        date = item["date"]
        if start is not None and date < start:
            continue
        if end is not None and date > end:
            continue
        out.append(item)
    out.sort(key=lambda item: (item["date"], item["code"]))
    return out


def _employees(conn, require=None):
    """الموظفون النشطون — وبشرط عمود مش فاضي لو اتطلب.

    قرار المستخدم ٢٠/١٢: اللي مالهمش تاريخ ميلاد (٤٬٠٧٥ من ٦٬٠٦٤) ما يتحمّلوش خالص
    في شاشة المعاش؛ سجلهم بيفضل في القاعدة، وبيتعرضوا في صفحة لوحدها عند الطلب.
    """
    sql = ("SELECT id, code, name, department, region, birth_date, id_issue_date,"
           " id_expiry_date, technical_dep, job_title"
           " FROM employees WHERE active=1")
    if require == "birth_date":
        sql += " AND TRIM(COALESCE(birth_date,''))<>''"
    elif require == "id_expiry_date":
        sql += " AND TRIM(COALESCE(id_expiry_date,''))<>''"
    return conn.execute(sql + " ORDER BY code").fetchall()


def _counts(conn):
    """أعداد بتتحسب في SQL — من غير ما نحمّل الصفوف."""
    row = conn.execute(
        "SELECT COUNT(*) total,"
        " SUM(CASE WHEN TRIM(COALESCE(birth_date,''))='' THEN 1 ELSE 0 END) no_birth,"
        " SUM(CASE WHEN TRIM(COALESCE(id_expiry_date,''))='' THEN 1 ELSE 0 END) no_expiry,"
        " SUM(CASE WHEN TRIM(COALESCE(region,''))='' THEN 1 ELSE 0 END) no_region"
        " FROM employees WHERE active=1").fetchone()
    return {"total": row["total"] or 0, "no_birth": row["no_birth"] or 0,
            "no_expiry": row["no_expiry"] or 0, "no_region": row["no_region"] or 0}





def _text(value):
    return value.isoformat() if value else ""


def _id_items(rows, today):
    items, missing = [], []
    for row in rows:
        expiry = agecalc.parse_date(row["id_expiry_date"])
        if expiry is None:
            missing.append(row)
            continue
        items.append({
            "code": row["code"] or "", "name": row["name"] or "",
            "department": row["department"] or "", "region": row["region"] or "",
            "issue_date": _text(agecalc.parse_date(row["id_issue_date"])),
            "date": expiry, "date_text": expiry.isoformat(),
            "days": (expiry - today).days,
            "remaining_text": agecalc.remaining_text(expiry, today),
        })
    return items, missing


def _quality(rows, today, counts=None):
    """جودة بيانات التواريخ: ناقصة، انتهاء قبل الإصدار، تواريخ قديمة.

    `counts` (اختياري) فيه الأعداد المحسوبة في SQL — عشان «ناقص» و«الإجمالي»
    يفضلوا صح من غير ما نحمّل صفوف اللي مالهمش تاريخ.
    """
    counts = counts or {}
    missing = 0
    before_issue = 0
    old = 0
    future_issue = 0
    for row in rows:
        expiry = agecalc.parse_date(row["id_expiry_date"])
        issue = agecalc.parse_date(row["id_issue_date"])
        birth = agecalc.parse_date(row["birth_date"])
        if expiry is None:
            missing += 1
            continue
        if issue is not None and expiry <= issue:
            before_issue += 1
        if expiry.year < 2000 or (birth is not None and expiry < birth):
            old += 1
        if issue is not None and issue > today:
            future_issue += 1
    return {"missing": counts.get("no_expiry", missing), "before_issue": before_issue,
            "old": old, "future_issue": future_issue,
            "total": counts.get("total", len(rows))}


def _retire_override(conn):
    return db.retire_override(conn)


def _rule_text(conn):
    override = db.retire_override(conn)
    if override:
        return "سن يدوي: %d سنة (إعداد في «إعدادات النظام»)" % override
    return "الجدول القانوني: 60 سنة الآن، 61 من 1 يوليو 2032، 62 من 2034، 63 من 2036، 64 من 2038، 65 من 2040"


def _retirement_items(rows, override, today):
    items, missing = [], []
    for row in rows:
        birth = agecalc.parse_date(row["birth_date"])
        if birth is None:
            missing.append(row)
            continue
        info = agecalc.retirement_date(birth, override)
        parts = agecalc.age_parts(row["birth_date"], today)
        items.append({
            "code": row["code"] or "", "name": row["name"] or "",
            "department": row["department"] or "", "region": row["region"] or "",
            "birth_date": birth.isoformat(), "date": info["date"],
            "date_text": info["date"].isoformat(), "age": info["age"],
            "stage": info["stage"],
            "age_text": "%d سنة و%d شهر و%d يوم" % parts if parts else "",
            "days": (info["date"] - today).days,
            "remaining_text": agecalc.remaining_text(info["date"], today),
        })
    return items, missing


@bp.route("/retirement")
def retirement():
    (today, period, year, month, months, from_date, to_date,
     from_text, to_text) = _args()
    conn = _connect()
    override = db.retire_override(conn)
    rule_text = _rule_text(conn)
    counts = _counts(conn)
    rows = _employees(conn, "birth_date")
    conn.close()
    items, _missing = _retirement_items(rows, override, today)
    filtered = _filter(items, period, year, month, months, today, from_date, to_date)
    totals = {
        "all": len(items),
        "shown": len(filtered),
        "reached": len([item for item in items if item["days"] <= 0]),
        "next12": len([item for item in items
                       if 0 < item["days"] <= 366]),
        "missing": counts["no_birth"],
    }
    return render_template("retirement.html", rows=filtered, missing=[], totals=totals,
                           rule_text=rule_text, period=period, periods=PERIODS,
                           year=year, month=month, months=months,
                           period_label=_period_label(period, year, month, months, from_text, to_text),
                           from_text=from_text, to_text=to_text,
                           today=today.isoformat())


@bp.route("/retirement/missing")
def retirement_missing():
    """الموظفون بلا تاريخ ميلاد — صفحة لوحدها (مش بتتحمّل مع الشاشة الأساسية)."""
    conn = _connect()
    rows = conn.execute(
        "SELECT code, name, department, region FROM employees"
        " WHERE active=1 AND TRIM(COALESCE(birth_date,''))='' ORDER BY region, code").fetchall()
    counts = _counts(conn)
    conn.close()
    return render_template("retirement_missing.html", rows=rows, total=len(rows),
                           active_total=counts["total"])


@bp.route("/retirement.xlsx")
def retirement_xlsx():
    (today, period, year, month, months, from_date, to_date,
     from_text, to_text) = _args()
    conn = _connect()
    override = db.retire_override(conn)
    rule_text = _rule_text(conn)
    rows = _employees(conn)
    conn.close()
    items, missing = _retirement_items(rows, override, today)
    filtered = _filter(items, period, year, month, months, today, from_date, to_date)
    headers = ["رقم الأداء", "الاسم", "الإدارة", "المنطقة", "تاريخ الميلاد",
               "تاريخ المعاش", "السن المستخدم", "المرحلة", "السن الآن", "الأيام المتبقية"]
    data = [[item["code"], item["name"], item["department"], item["region"],
             item["birth_date"], item["date_text"], item["age"], item["stage"],
             item["age_text"], item["days"]] for item in filtered]
    data += [[item["code"] or "", item["name"] or "", item["department"] or "",
              item["region"] or "",
              "تاريخ الميلاد غير مسجل", "—", "—", "—", "—", "—"] for item in missing]
    title = "بلوغ سن المعاش"
    subtitle = "%s · القاعدة: %s · عدد الصفوف: %d · بلا تاريخ ميلاد: %d" % (
        _period_label(period, year, month, months, from_text, to_text), rule_text, len(filtered), len(missing))
    buf = xlsx_bytes(title, headers, data, sheet_name="سن المعاش", subtitle=subtitle)
    return send_file(buf, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     as_attachment=True, download_name="retirement.xlsx")


@bp.route("/retirement.pdf")
def retirement_pdf():
    (today, period, year, month, months, from_date, to_date,
     from_text, to_text) = _args()
    conn = _connect()
    override = db.retire_override(conn)
    rule_text = _rule_text(conn)
    rows = _employees(conn)
    conn.close()
    items, missing = _retirement_items(rows, override, today)
    filtered = _filter(items, period, year, month, months, today, from_date, to_date)
    headers = ["رقم الأداء", "الاسم", "الإدارة", "المنطقة", "تاريخ الميلاد",
               "تاريخ المعاش", "السن المستخدم", "المرحلة", "السن الآن", "الأيام المتبقية"]
    data = [[item["code"], item["name"], item["department"], item["region"],
             item["birth_date"], item["date_text"], item["age"], item["stage"],
             item["age_text"], item["days"]] for item in filtered]
    data += [[item["code"] or "", item["name"] or "", item["department"] or "",
              item["region"] or "",
              "تاريخ الميلاد غير مسجل", "—", "—", "—", "—", "—"] for item in missing]
    title = "بلوغ سن المعاش"
    subtitle = "%s · القاعدة: %s · عدد الصفوف: %d · بلا تاريخ ميلاد: %d" % (
        _period_label(period, year, month, months, from_text, to_text), rule_text, len(filtered), len(missing))
    return send_file(pdf_bytes(title, headers, data, subtitle=subtitle),
                     mimetype="application/pdf", as_attachment=True,
                     download_name="retirement.pdf")


@bp.route("/id_expiry")
def id_expiry():
    (today, period, year, month, months, from_date, to_date,
     from_text, to_text) = _args()
    conn = _connect()
    counts = _counts(conn)
    rows = _employees(conn, "id_expiry_date")
    conn.close()
    items, missing = _id_items(rows, today)
    filtered = _filter(items, period, year, month, months, today, from_date, to_date)
    totals = {
        "all": len(items),
        "shown": len(filtered),
        "expired": len([item for item in items if item["days"] < 0]),
        "next12": len([item for item in items if 0 <= item["days"] <= 366]),
    }
    return render_template("id_expiry.html", rows=filtered, missing=[], totals=totals,
                           period=period, periods=PERIODS, year=year, month=month,
                           months=months, quality=_quality(rows, today, counts),
                           period_label=_period_label(period, year, month, months, from_text, to_text),
                           from_text=from_text, to_text=to_text,
                           today=today.isoformat())


def _id_export_rows(filtered):
    headers = ["رقم الأداء", "الاسم", "الإدارة", "المنطقة", "تاريخ الإصدار",
               "تاريخ انتهاء البطاقة", "الأيام المتبقية", "الحالة"]
    data = []
    for item in filtered:
        if item["days"] < 0:
            state = "منتهية منذ %d يومًا" % abs(item["days"])
        elif item["days"] == 0:
            state = "تنتهي اليوم"
        else:
            state = "باقي %d يومًا" % item["days"]
        data.append([item["code"], item["name"], item["department"], item["region"],
                     item["issue_date"], item["date_text"],
                     item["days"], state])
    # الموظف اللي ملوش تاريخ انتهاء بطاقة ما يتحسبش ولا يظهر (طلب المستخدم 19 ديسمبر)
    return headers, data


@bp.route("/id_expiry.xlsx")
def id_expiry_xlsx():
    (today, period, year, month, months, from_date, to_date,
     from_text, to_text) = _args()
    conn = _connect()
    rows = _employees(conn)
    conn.close()
    items, missing = _id_items(rows, today)
    filtered = _filter(items, period, year, month, months, today, from_date, to_date)
    headers, data = _id_export_rows(filtered)
    subtitle = "%s · عدد الصفوف: %d" % (_period_label(period, year, month, months, from_text, to_text), len(filtered))
    buf = xlsx_bytes("انتهاء بطاقة الرقم القومي", headers, data, sheet_name="انتهاء البطاقة",
                     subtitle=subtitle)
    return send_file(buf, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     as_attachment=True, download_name="id_expiry.xlsx")


@bp.route("/id_expiry_no_date.xlsx")
def id_expiry_no_date_xlsx():
    """بطايق من غير تاريخ انتهاء: ملف Excel لوحده (مش في الشاشة ولا الطباعة)."""
    conn = _connect()
    rows = _employees(conn)
    conn.close()
    headers = ["رقم الأداء", "الاسم", "المنطقة", "التبعية الفنية", "الوظيفة"]
    data = [[row["code"] or "", row["name"] or "", row["region"] or "",
             row["technical_dep"] or "", row["job_title"] or ""]
            for row in rows if agecalc.parse_date(row["id_expiry_date"]) is None]
    buf = xlsx_bytes("بطايق من غير تاريخ انتهاء", headers, data,
                     sheet_name="بلا تاريخ انتهاء",
                     subtitle="عدد الصفوف: %d" % len(data))
    return send_file(buf, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     as_attachment=True, download_name="id_expiry_no_date.xlsx")


@bp.route("/id_expiry.pdf")
def id_expiry_pdf():
    (today, period, year, month, months, from_date, to_date,
     from_text, to_text) = _args()
    conn = _connect()
    rows = _employees(conn)
    conn.close()
    items, missing = _id_items(rows, today)
    filtered = _filter(items, period, year, month, months, today, from_date, to_date)
    headers, data = _id_export_rows(filtered)
    subtitle = "%s · عدد الصفوف: %d" % (_period_label(period, year, month, months, from_text, to_text), len(filtered))
    return send_file(pdf_bytes("انتهاء بطاقة الرقم القومي", headers, data, subtitle=subtitle),
                     mimetype="application/pdf", as_attachment=True,
                     download_name="id_expiry.pdf")
