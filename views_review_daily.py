"""شاشة «مراجعة البيان اليومي على التفريغي» — أعمدة استعلام1 + أعمدة استعلام2 بالترتيب.

الأعمدة المحسوبة بتيجي من review_daily.flags (نفس قواعد استعلام2)، وقيم التفريغي
(الدقائق والتصاريح لكل موظف في اليوم) من variable_map زي ما Access بيقراها من
q_dq و q_ts.
"""
from flask import Blueprint, current_app, render_template, request, send_file

import db
import monthly
import textnorm
import review_daily
from reports import xlsx_bytes

bp = Blueprint("review_daily", __name__)


def _connect():
    return db.connect(current_app.config["DB_PATH"])


def _row_date(data):
    """تاريخ الصف بصيغة YYYY-MM-DD: من «دخول_معتمد»، وإلا من تاريخ البيان."""
    import datefix
    for key in ("approved_in", "work_date"):
        value = data.get(key)
        if value not in (None, ""):
            iso = datefix.to_day(value)
            if iso:
                return iso
    return ""


def build_rows(conn, batch_id):
    rows = conn.execute("SELECT * FROM daily_rows WHERE batch_id=? ORDER BY employee_code,"
                        " approved_in", (batch_id,)).fetchall()
    cfg = {row["key"]: row["value"] for row in conn.execute(
        "SELECT key, value FROM settings WHERE key LIKE 'daily_%'")}
    from views_statement import _detail_map
    detail = _detail_map(conn, batch_id)
    out = []
    matched = 0
    for row in rows:
        data = dict(row)
        # تاريخ الصف: «دخول_معتمد» زي استعلام2، ولو فاضي بنكمّله من تاريخ البيان
        # (الشهر + اليوم) — عشان الربط بالتفريغي ما يقعش ويسيب أصفار ساكتة.
        work_date = _row_date(data)
        attendance = {}
        found = conn.execute(
            "SELECT * FROM attendance WHERE code=? AND (from_date IS NULL OR from_date<=?)"
            " AND (to_date IS NULL OR to_date>=?) ORDER BY from_date DESC LIMIT 1",
            (data["employee_code"], work_date, work_date)).fetchone()
        if found:
            attendance = dict(found)
        day = monthly.compute_day(data, attendance, cfg)
        data.update({
            "region": attendance.get("region") or data.get("region") or "",
            "religion": attendance.get("religion") or "",
            "site": attendance.get("site") or "",
            # عمود الملاحظات في جدول الحضور اسمه note (كان notes فكان بيرجع None
            # دايمًا، وده كان بيخلي قاعدة «B_اداري» تطلع صفوف زيادة)
            "attendance_notes": attendance.get("note"),
            "attendance_in": attendance.get("check_in") or "",
            "attendance_out": attendance.get("check_out") or "",
            # «عدد_الساعات» في استعلام2 = ساعات الإضافي في البيان (مصدرها عمود الاضافي)
            "hours_count": data.get("overtime") or 0,
            "scheduled_in": day.get("scheduled_in") or "",
            "scheduled_out": day.get("scheduled_out") or "",
            "work_date": work_date,
        })
        values = detail.get((str(data["employee_code"]).strip(), work_date), {})
        if values:
            matched += 1
        computed = review_daily.flags(data, {"minutes": values.get("minutes", 0),
                                             "permits": values.get("permits", 0)})
        data.update(computed)
        data["الخطأ"] = review_daily.error_text(computed)
        out.append(data)
    return out, {"matched": matched, "total": len(rows)}


@bp.route("/review-daily")
def index():
    conn = _connect()
    batches = conn.execute("SELECT id, title, period FROM daily_batches ORDER BY id DESC"
                           ).fetchall()
    batch_id = request.args.get("batch") or (batches[0]["id"] if batches else None)
    rows, stats = build_rows(conn, batch_id) if batch_id else ([], {"matched": 0, "total": 0})
    conn.close()
    totals = {}
    for name in review_daily.COMPUTED_COLUMNS:
        if name in ("متغير_2",):
            continue
        totals[name] = sum(float(row.get(name) or 0) for row in rows)
    flagged = [row for row in rows if row.get("الخطأ")] or [row for row in rows if any(
        float(row.get(name) or 0) for name in review_daily.COMPUTED_COLUMNS
        if name not in ("متغير_2", "عدد_الدقائق", "تحويل_التصاريح",
                        "دقائق_من_الجدول", "تصاريح_من_الجدول",
                        "فرق_الدقائق_2", "فرق_التصاريح_2"))]
    months = []
    if batch_id:
        conn2 = _connect()
        months = [row["work_month"] for row in conn2.execute(
            "SELECT DISTINCT work_month FROM tafreegh_imports ORDER BY work_month DESC").fetchall()]
        period = conn2.execute("SELECT period FROM daily_batches WHERE id=?", (batch_id,)).fetchone()
        conn2.close()
    else:
        period = None
    # الافتراضي «الأخطاء بس» زي تبويب البيان اليومي، وفيه خيار يعرض الكل
    flagged_rows = error_rows(rows)
    show_all = request.args.get("all") == "1"
    shown = rows if show_all else flagged_rows
    return render_template("review_daily.html", rows=shown, batches=batches,
                           checked=len(rows), errors=len(flagged_rows), show_all=show_all,
                           months=months, period=(period["period"] if period else ""),
                           batch_id=batch_id, base=review_daily.BASE_COLUMNS,
                           computed=review_daily.COMPUTED_COLUMNS,
                           comparison=review_daily.COMPARISON_COLUMNS,
                           computed_rest=[name for name in review_daily.COMPUTED_COLUMNS
                                          if name not in [k for k, _l in
                                                          review_daily.COMPARISON_COLUMNS]],
                           totals=totals, flagged=len(flagged), total=len(rows),
                           matched=stats["matched"])


@bp.route("/review-daily.xlsx")
def export():
    conn = _connect()
    batch_id = request.args.get("batch")
    rows, _stats = build_rows(conn, batch_id) if batch_id else ([], {})
    conn.close()
    comparison_keys = [key for key, _label in review_daily.COMPARISON_COLUMNS]
    rest = [name for name in review_daily.COMPUTED_COLUMNS if name not in comparison_keys]
    headers = ([label for _k, label in review_daily.BASE_COLUMNS] + ["الخطأ"]
               + [label for _k, label in review_daily.COMPARISON_COLUMNS] + rest)
    data = []
    for row in rows:
        data.append([row.get(key, "") for key, _label in review_daily.BASE_COLUMNS]
                    + [row.get("الخطأ", "")]
                    + [row.get(key, "") for key in comparison_keys]
                    + [row.get(name, "") for name in rest])
    buf = xlsx_bytes("مراجعة البيان اليومي على التفريغي", headers, data,
                     sheet_name="المراجعة")
    return send_file(buf,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     as_attachment=True, download_name="review-daily.xlsx")


# قواعد «الخطأ» زي استعلام المستخدم بالظبط: ٦ قواعد بس، بالترتيب ده،
# ومفصولة بـ " _ " زي ما في ملفه المرجعي.
# قرار المستخدم (٢٠/١٢/٢٠٢٦): «اداري_B» ملاحظات شخصية بيكتبها لنفسه، فهي مش شرط
# في المطابقة ولا في حساب الناقص. بتتحسب وتظهر في شاشة المراجعة، بس مش في «الخطأ».
ERROR_RULES = ("اجازة_مع_بصمة", "موقف_بدون_موافقة", "غياب_بدون_اذن",
               "اختلاف_متغير", "انصراف_XY_قبل_مواعيد")

# اسم العمود كما هو في استعلام المستخدم (ملف «استعلام_النهائي») — العمود عندنا B_اداري
ERROR_LABELS = {"B_اداري": "اداري_B"}

# أعمدة تصدير «مراجعة على التفريغي»: أعمدة البيان اليومي بنفس ترتيبها عنده،
# و«الخطأ» آخر عمود (قرار المستخدم ٢٠/١٢/٢٠٢٦).
ERROR_HEADERS = [("employee_code", "رقم_اداء"), ("employee_name", "الاسم"),
                 ("variable", "المتغير"), ("permits", "التصاريح"), ("distance", "المسافة"),
                 ("overtime_days", "الاضافي"), ("nursing_hours", "ساعات_الرضاعة"),
                 ("special_hours", "ساعات_خاصة"), ("penalties", "الجزاءات"),
                 ("approved_in", "دخول_معتمد"), ("approved_out", "خروج_معتمد"),
                 ("fp_in", "دخول_بصمة"), ("fp_out", "خروج_بصمة"),
                 ("submitted_var", "تقديم_موقف"), ("approval", "الموافقة"),
                 ("note", "ملاحظات"), ("overtime", "عدد_ايام_الاضافي"),
                 ("hours_count", "ساعات_الاضافي")]


def _stamp(value):
    """تاريخ بوقت بصيغة ISO زي استعلام المستخدم، أو نص الصف كما هو."""
    import datetime
    import datefix
    if value in (None, ""):
        return ""
    if isinstance(value, datetime.datetime):
        return value.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(value, datetime.date):
        return value.strftime("%Y-%m-%d 00:00:00")
    iso = datefix.to_day(value)
    if iso:
        text = str(value).strip()
        if ":" in text:
            return text.replace("T", " ")[:19]
        return iso + " 00:00:00"
    return str(value)


def error_rows(rows):
    """الصفوف اللي فيها خطأ بس، وعمود «الخطأ» بأسماء القواعد بالترتيب."""
    out = []
    for row in rows:
        names = [name for name in ERROR_RULES if float(row.get(name) or 0) == 1]
        if not names:
            continue
        item = dict(row)
        item["الخطأ"] = " _ ".join(ERROR_LABELS.get(name, name) for name in names)
        out.append(item)
    return out


@bp.route("/review-daily/minutes.xlsx")
def export_minutes():
    """تصدير مختصر لكل موظف: الدقائق، التصاريح×١٢٠، والإجمالي من الحد الشهري (٢٤٠).

    الدقائق = إجمالي دقائق التفريغي في الشهر، والتصاريح بالدقائق = عدد التصاريح × ١٢٠
    (نفس معامل تحويل_التصاريح في المراجعة). اللي زاد عن الحد الشهري بيتظلل.
    """
    conn = _connect()
    batch_id = request.args.get("batch")
    rows, _stats = build_rows(conn, batch_id) if batch_id else ([], {})
    try:
        setting = conn.execute("SELECT value FROM settings WHERE key='daily_month_threshold'"
                               ).fetchone()
    except Exception:
        setting = None
    conn.close()
    try:
        threshold = float(setting["value"]) if setting and setting["value"] else 240.0
    except (TypeError, ValueError):
        threshold = 240.0

    per_employee, order = {}, []
    for row in rows:
        code = str(row.get("employee_code") or "").strip()
        if not code:
            continue
        key = (code, str(row.get("employee_name") or "").strip())
        if key not in per_employee:
            per_employee[key] = {"minutes": 0.0, "permits": 0.0}
            order.append(key)
        per_employee[key]["minutes"] += float(row.get("عدد_الدقائق") or 0)
        per_employee[key]["permits"] += float(row.get("permits") or 0)

    data, highlight = [], set()
    for code, name in order:
        item = per_employee[(code, name)]
        minutes = round(item["minutes"], 2)
        permits_minutes = round(item["permits"] * review_daily.PERMIT_FACTOR, 2)
        total = round(minutes + permits_minutes, 2)
        if total > threshold:
            highlight.add(len(data))
        shown = textnorm.number(total, arabic=False)
        data.append([code, name, minutes, permits_minutes,
                     "%s / %s" % (shown, textnorm.number(threshold, arabic=False))])
    data.sort(key=lambda item: -item[2])
    highlight = {index for index, row in enumerate(data)
                 if float(row[2]) + float(row[3]) > threshold}
    buf = xlsx_bytes("الدقائق والتصاريح من الحد الشهري",
                     ["رقم الأداء", "الاسم", "الدقائق", "التصاريح×١٢٠",
                      "الإجمالي من %s" % textnorm.number(threshold, arabic=False)],
                     data, sheet_name="الدقائق والتصاريح", highlight_rows=highlight)
    return send_file(buf,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     as_attachment=True, download_name="minutes-permits.xlsx")


@bp.route("/review-daily/errors.xlsx")
def export_errors():
    """تصدير «مراجعة على التفريغي» بنفس أعمدة استعلام المستخدم وترتيبها."""
    conn = _connect()
    batch_id = request.args.get("batch")
    rows, _stats = build_rows(conn, batch_id) if batch_id else ([], {})
    conn.close()
    flagged = error_rows(rows)
    headers = [label for _key, label in ERROR_HEADERS] + ["الخطأ"]

    def _value(key, value):
        # التواريخ dd/mm/yyyy زي باقي تصديرات البرنامج
        if key in ("approved_in", "approved_out"):
            import textnorm
            return textnorm.display_date(value) if value not in (None, "") else ""
        return "" if value is None else value

    data = [[_value(key, row.get(key)) for key, _label in ERROR_HEADERS] + [row["الخطأ"]]
            for row in flagged]
    buf = xlsx_bytes("مراجعة البيان اليومي على التفريغي", headers, data,
                     sheet_name="المراجعة")
    return send_file(buf,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     as_attachment=True, download_name="review-errors.xlsx")
