"""تقارير السركي والفروق — إعادة بناء للأعمدة والفلاتر من الاستعلامات الأصلية.

المصادر المؤكدة بالاسم:
- `qur_alldata_sarky1`  → تقرير السركي الكامل (فلترة بالتاريخ وتاريخ السركي والبحث والمنطقة ونوع السركي)
- `qur_alldata_sarky`   → تقرير السركي المختصر (فلترة بنوع السركي والتاريخ والبحث)
- `differences_report`  → جدول الفروق بأعمدته الـ29

تنبيه: التخطيط المرئي في Access غير قابل للقراءة، فالتخطيط هنا **جديد** وليس نسخة من تخطيط التقرير الأصلي.
"""
from datetime import date, datetime, timedelta

from flask import (Blueprint, current_app, flash, redirect, render_template,
                   request, send_file, session, url_for)

import db
from reports import pdf_bytes, xlsx_bytes

bp = Blueprint("sarky", __name__)

# أعمدة الشاشة النهائية (قرار المستخدم 19 ديسمبر): تسعة أعمدة بس
SARKY_COLUMNS = [
    ("sarky_no", "رقم السركي"), ("seq", "م"), ("code", "رقم الأداء"), ("name", "الاسم"),
    ("job_title", "الوظيفة"), ("emp_region", "المنطقة"), ("topic", "الموضوع"),
    ("date", "تاريخ الإدخال"), ("incoming_date", "تاريخ الإرسال"),
    ("answer", "الرد"), ("date_answer", "تاريخ الرد"), ("answer_state", "تسجيل الرد"),
]

# النموذج المختصر كان بيشيل أعمدة؛ بقى نفس الأعمدة عشان الشاشة ما تختلفش عن التصدير
SARKY_FULL_COLUMNS = SARKY_COLUMNS
SARKY_SHORT_COLUMNS = SARKY_COLUMNS

DIFF_COLUMNS = [
    ("employee_code", "رقم الأداء"), ("employee_name", "الاسم"), ("region", "المنطقة"),
    ("regular_days", "اعتيادي"), ("casual_days", "عارضة"), ("sick_days", "مرضي"),
    ("rest_allowance", "بدل راحة"), ("holiday_allowance", "بدل عطلة"),
    ("work_injury", "اصابة عمل"), ("overtime", "الاضافي"), ("hours_after_45", "ساعات بعد 45"),
    ("meals_allowance", "بدل الوجبات"), ("categories", "الفئات"),
    ("transport_allowance", "بدل الانتقال"), ("drinks", "المشروبات"), ("permits", "تصاريح"),
    ("minutes_diff", "فرق الدقائق"), ("hours", "الساعات"),
    ("absence_without_permission", "غياب بدون اذن"), ("checkout_hours", "ساعات انصراف"),
    ("checkout_count", "عدد ساعات انصراف"), ("late_hours", "ساعات تأخير"),
    ("late_count", "عدد تأخير"), ("absence_penalty", "جزاء غياب"),
    ("checkout_penalty", "جزاء انصراف"), ("late_penalty", "جزاء تأخير"),
    ("total_penalty", "اجمالي الجزاء"), ("unapproved_sick", "مرضي غير معتمد"),
    ("error_fields", "الحقول فيها أخطاء"),
]


def _connect():
    return db.connect(current_app.config["DB_PATH"])


def _add_months_interval(start, duration, interval):
    """DateAdd(interval, duration, start) - 1 كما في الاستعلام الأصلي."""
    if not start or not duration:
        return ""
    try:
        start_dt = datetime.strptime(str(start)[:10], "%Y-%m-%d").date()
        duration = int(float(duration))
    except (ValueError, TypeError):
        return ""
    unit = (interval or "m").strip().lower()
    if unit.startswith("d"):
        end = start_dt + timedelta(days=duration)
    elif unit.startswith("y"):
        try:
            end = start_dt.replace(year=start_dt.year + duration)
        except ValueError:
            end = start_dt.replace(year=start_dt.year + duration, day=28)
    else:
        month = start_dt.month - 1 + duration
        year = start_dt.year + month // 12
        month = month % 12 + 1
        day = min(start_dt.day, [31, 29 if year % 4 == 0 and (year % 100 != 0 or year % 400 == 0) else 28,
                                 31, 30, 31, 30, 31, 31, 30, 31, 30, 31][month - 1])
        end = date(year, month, day)
    return (end - timedelta(days=1)).isoformat()


FILTER_KEYS = ("date", "from_date", "sarky", "region", "q", "topic",
               "entry_from", "entry_to", "incoming_from", "incoming_to",
               "answer_from", "answer_to",
               "no_answer_date", "no_entry_date", "answer_state")

ANSWER_DEFAULT_MONTHS = 12


def _default_answer_period(today=None):
    """فترة افتراضية ظاهرة لتاريخ الرد: آخر 12 شهر — بدل فلتر فاضي أو نتيجة فاضية."""
    today = today or date.today()
    year, month = today.year, today.month - ANSWER_DEFAULT_MONTHS
    while month <= 0:
        month += 12
        year -= 1
    day = min(today.day, [31, 29 if year % 4 == 0 and (year % 100 != 0 or year % 400 == 0) else 28,
                          31, 30, 31, 30, 31, 31, 30, 31, 30, 31][month - 1])
    return date(year, month, day).isoformat(), today.isoformat()


def _resolve_filters(args, today=None):
    """يقرأ الفلاتر ويحدد الفترتين المطبقتين فعليًا (إدخال / رد).

    الرد له فترة افتراضية ظاهرة، وتقدر تشيلها بـ answer_all=1.
    """
    import textnorm
    filters = {key: (args.get(key) or "").strip() for key in FILTER_KEYS}
    # فلاتر التاريخ بتيجي من حقل بيكتب dd/mm/yyyy: بنحوّلها ليوم واحد YYYY-MM-DD
    for key in ("date", "from_date", "entry_from", "entry_to", "incoming_from",
                "incoming_to", "answer_from", "answer_to"):
        if filters.get(key):
            filters[key] = textnorm.date_only(filters[key])
    # مفيش فترة رد افتراضية: التلات فترات (إدخال / وارد / رد) مستقلة، وكل واحدة بتتفلتر
    # بس لما المستخدم يحددها بنفسه (طلب المستخدم 19 ديسمبر).
    filters["answer_all"] = "1"
    filters["answer_default"] = ""
    return filters


def _period_label(filters):
    """نص الفترات المطبقة، بيتكتب في الشاشة وفي رأس التصدير (يوم/شهر/سنة)."""
    import textnorm

    def day(value):
        return textnorm.display_date(value) if value else value

    entry = "بدون فلتر"
    if filters.get("entry_from") or filters.get("entry_to"):
        entry = "من %s إلى %s" % (day(filters.get("entry_from")) or "البداية",
                                  day(filters.get("entry_to")) or "النهاية")
    if filters.get("no_entry_date"):
        entry = "السجلات اللي من غير تاريخ إدخال"
    answer = "بدون فلتر"
    if filters.get("no_answer_date"):
        answer = "السجلات اللي من غير تاريخ رد"
    elif filters.get("answer_from") or filters.get("answer_to"):
        answer = "من %s إلى %s" % (day(filters.get("answer_from")) or "البداية",
                                   day(filters.get("answer_to")) or "النهاية")
        if filters.get("answer_default"):
            answer += " (الفترة الافتراضية)"
    incoming = "بدون فلتر"
    if filters.get("incoming_from") or filters.get("incoming_to"):
        incoming = "من %s إلى %s" % (day(filters.get("incoming_from")) or "البداية",
                                     day(filters.get("incoming_to")) or "النهاية")
    return entry, answer, incoming


def _printed_date_line(filters):
    """سطر بيتطبع فوق عنوان التقرير: الورقة دي بتغطي أنهي تاريخ (طلب المستخدم ٢١/١٢).

    أولوية: فترة الرد، وبعدها فترة الإدخال، وبعدها فترة الإرسال، وبعدها فلتر اليوم الواحد.
    بيرجع نص فاضي لو مفيش فلتر تاريخ خالص.
    """
    import textnorm

    def day(value):
        return textnorm.display_date(value) if value else ""

    if filters.get("no_answer_date"):
        return "السجلات اللي من غير تاريخ رد"
    if filters.get("answer_from") or filters.get("answer_to"):
        if filters.get("answer_from") and filters.get("answer_to") and \
                filters["answer_from"] == filters["answer_to"]:
            return "تاريخ الرد: %s" % day(filters["answer_from"])
        return "تاريخ الرد: من %s إلى %s" % (day(filters.get("answer_from")) or "البداية",
                                            day(filters.get("answer_to")) or "النهاية")
    if filters.get("no_entry_date"):
        return "السجلات اللي من غير تاريخ إدخال"
    if filters.get("entry_from") or filters.get("entry_to"):
        return "تاريخ الإدخال: من %s إلى %s" % (day(filters.get("entry_from")) or "البداية",
                                               day(filters.get("entry_to")) or "النهاية")
    if filters.get("incoming_from") or filters.get("incoming_to"):
        return "فترة الإرسال: من %s إلى %s" % (day(filters.get("incoming_from")) or "البداية",
                                              day(filters.get("incoming_to")) or "النهاية")
    if filters.get("date"):
        return "تاريخ: %s" % day(filters["date"])
    return ""


# المصدر: المعاملات + مستندات السركي المستوردة (view في db.py) بنفس شكل الأعمدة
SARKY_FROM = " FROM sarky_report_rows t WHERE 1=1"


def _sarky_where(filters):
    """شرط SQL واحد بيستخدمه العرض والتصدير وأعداد التواريخ الناقصة.

    التقرير للسركي بس: أي معاملة من غير نوع سركي ما بتظهرش هنا أبدًا، حتى لو فلتر
    النوع سايب على «الكل». ده كان العيب: الشاشة كانت بتعرض كل المعاملات (6,772)
    بدل السجلات اللي لها نوع سركي.
    """
    sql = " AND TRIM(COALESCE(t.sarky,''))<>''"
    params = []
    if filters.get("date"):
        sql += " AND substr(t.created_at,1,10) LIKE ?"
        params.append("%" + filters["date"] + "%")
    entry_date = "substr(t.created_at,1,10)"
    if filters.get("entry_from"):
        sql += " AND %s >= ?" % entry_date
        params.append(filters["entry_from"])
    if filters.get("entry_to"):
        sql += " AND %s <= ?" % entry_date
        params.append(filters["entry_to"])
    if filters.get("no_entry_date"):
        sql += " AND TRIM(COALESCE(t.created_at,''))=''"
    answer_date = "substr(t.date_answer,1,10)"
    if filters.get("answer_from"):
        sql += " AND %s >= ?" % answer_date
        params.append(filters["answer_from"])
    if filters.get("answer_to"):
        sql += " AND %s <= ?" % answer_date
        params.append(filters["answer_to"])
    if filters.get("no_answer_date"):
        sql += " AND TRIM(COALESCE(t.date_answer,''))=''"
    # طلب المستخدم ٢٠/١٢: فلتر «تسجيل الرد» — تم الرد = فيه تاريخ رد، لم يتم الرد = مفيش
    if filters.get("answer_state") == "answered":
        sql += " AND TRIM(COALESCE(t.date_answer,''))<>''"
    elif filters.get("answer_state") == "unanswered":
        sql += " AND TRIM(COALESCE(t.date_answer,''))=''"
    # فترة الإرسال: تاريخ السركي الوارد (للمستندات المستوردة = تاريخ السركي، وللمعاملات = من تاريخ)
    if filters.get("incoming_from"):
        sql += " AND substr(COALESCE(t.incoming_date,''),1,10) >= ?"
        params.append(filters["incoming_from"])
    if filters.get("incoming_to"):
        sql += " AND substr(COALESCE(t.incoming_date,''),1,10) <= ?"
        params.append(filters["incoming_to"])
    if filters.get("from_date"):
        sql += " AND t.from_date LIKE ?"
        params.append("%" + filters["from_date"] + "%")
    if filters.get("sarky"):
        sql += " AND t.sarky LIKE ?"
        params.append("%" + filters["sarky"] + "%")
    if filters.get("region"):
        sql += " AND (t.region LIKE ? OR t.emp_region LIKE ?)"
        params += ["%" + filters["region"] + "%"] * 2
    # طلب المستخدم ٢٠/١٢: خانة «رقم القرار» اتشالت وبقت «الموضوع» (بحث جزئي في موضوع المعاملة)
    if filters.get("topic"):
        sql += " AND COALESCE(t.subject,'') LIKE ?"
        params.append("%" + filters["topic"] + "%")
    if filters.get("q"):
        like = "%" + filters["q"] + "%"
        sql += (" AND (t.direction || ' ' || t.code || ' ' || t.name || ' ' || t.subject || ' ' ||"
                " t.note || ' ' || t.authority || ' ' || t.department) LIKE ?")
        params.append(like)
    return sql, params


def _sarky_rows(conn, filters):
    where, params = _sarky_where(filters)
    sql = ("SELECT t.id, t.direction, t.code, t.name, t.region, t.authority, t.department,"
           " t.from_date, t.duration, t.interval, t.end_date, t.subject, t.note, t.answer,"
           " t.decision_no, t.sarky, t.sarky_no, t.date_answer, t.created_at,"
           " t.incoming_date, t.topic, t.job_title,"
           " COALESCE(NULLIF(t.emp_region,''), t.region) AS emp_region"
           + SARKY_FROM + where)
    # الترتيب برقم السركي تصاعديًا (طلب المستخدم ٢١/١٢): الشاشة والتصدير والطباعة
    # كلهم من نفس الدالة، فالترتيب واحد في كل مكان. اللي مالهوش رقم سركي آخر القايمة.
    rows = conn.execute(
        sql + " ORDER BY CASE WHEN TRIM(COALESCE(t.sarky_no,''))='' THEN 1 ELSE 0 END,"
              " CAST(REPLACE(TRIM(COALESCE(t.sarky_no,'')),',','') AS INTEGER),"
              " TRIM(COALESCE(t.sarky_no,'')), t.id LIMIT 2000", params).fetchall()
    result = []
    for position, row in enumerate(rows, start=1):
        item = dict(row)
        item["seq"] = position
        item["answer"] = (item.get("answer") or "").strip() or "لم يتم الرد"
        item["date"] = (item.get("created_at") or "")[:10]
        item["end_date_calc"] = item.get("end_date") or _add_months_interval(
            item.get("from_date"), item.get("duration"), item.get("interval"))
        item["days_left"] = ""
        if item["end_date_calc"]:
            try:
                left = (datetime.strptime(item["end_date_calc"], "%Y-%m-%d").date() - date.today()).days
                item["days_left"] = left
            except ValueError:
                pass
        result.append(item)
    return result


def _answer_text(answer, answer_date):
    """عمود الرد واحد: الحالة ومعاها تاريخها (تم الرد ٢٠/١٢/٢٠٢٦ / لم يتم الرد)."""
    import textnorm
    answer = (answer or "").strip()
    if not answer or answer == "لم يتم الرد":
        return "لم يتم الرد"
    shown = textnorm.display_date(answer_date)
    return "%s %s" % (answer, shown) if shown else answer


def _sarky_types(conn):
    """أنواع السركي اللي في السجلات نفسها (بعدد كل نوع) — القائمة بتعرض الواقع مش جدولًا فاضيًا."""
    rows = conn.execute(
        "SELECT TRIM(sarky) AS name, COUNT(*) AS c FROM transactions"
        " WHERE TRIM(COALESCE(sarky,''))<>'' GROUP BY TRIM(sarky)"
        " ORDER BY c DESC, name").fetchall()
    return [{"name": row["name"], "count": row["c"]} for row in rows]


def _missing_counts(conn, filters):
    """عدد السجلات اللي من غير تاريخ إدخال، واللي من غير تاريخ رد — بنفس باقي الفلاتر.

    الأعداد دي من قاعدة البيانات نفسها مش من صفحة العرض، فمش بتتأثر بحد الصفحة.
    """
    base = dict(filters)
    for key in ("entry_from", "entry_to", "answer_from", "answer_to",
                "no_entry_date", "no_answer_date", "date"):
        base[key] = ""
    where, params = _sarky_where(base)
    row = conn.execute(
        "SELECT COUNT(*) AS total,"
        " SUM(CASE WHEN TRIM(COALESCE(t.created_at,''))='' THEN 1 ELSE 0 END) AS no_entry,"
        " SUM(CASE WHEN TRIM(COALESCE(t.date_answer,''))='' THEN 1 ELSE 0 END) AS no_answer"
        + SARKY_FROM + where, params).fetchone()
    # إجمالي مطابق للفلاتر نفسها (الفترة الزمنية داخلة) — عشان سطر «X من Y» ما يبقاش مضلّل
    where, params = _sarky_where(filters)
    filtered = conn.execute("SELECT COUNT(*) AS c" + SARKY_FROM + where, params).fetchone()["c"]
    return {"total": row["total"] or 0, "filtered": filtered or 0,
            "no_entry": row["no_entry"] or 0, "no_answer": row["no_answer"] or 0}


@bp.route("/reports/sarky")
def sarky():
    mode = request.args.get("mode") or "full"
    filters = _resolve_filters(request.args)
    conn = _connect()
    rows = _sarky_rows(conn, filters)
    types = _sarky_types(conn)
    regions = [r["name"] for r in conn.execute("SELECT name FROM regions ORDER BY name")]
    missing = _missing_counts(conn, filters)
    from views_roster import _answers
    answers = _answers(conn)
    conn.close()
    columns = SARKY_FULL_COLUMNS if mode == "full" else SARKY_SHORT_COLUMNS
    entry_label, answer_label, incoming_label = _period_label(filters)
    date_line = _printed_date_line(filters)
    return render_template("sarky.html", rows=rows, columns=columns, mode=mode, filters=filters,
                           date_line=date_line,
                           types=types, regions=regions, missing=missing, answers=answers,
                           entry_label=entry_label, answer_label=answer_label,
                           incoming_label=incoming_label)


@bp.route("/reports/sarky/<int:row_id>/answer", methods=["POST"])
def sarky_row_answer(row_id):
    """تسجيل الرد على صف واحد من نتائج التقرير (معاملة أو تكليف سركي مستورد).

    معرّفات التكليفات المستوردة في العرض بتبدأ من 1000000 (شوف SARKY_REPORT_VIEW)،
    فبنعرف من الرقم نحدّث أنهي جدول.
    """
    answer = (request.form.get("answer") or "").strip()
    typed = (request.form.get("date_answer") or "").strip()
    nxt = request.form.get("next") or url_for("sarky.sarky")
    if not answer:
        flash("اختر الرد الأول", "error")
        return redirect(nxt)
    import answer_rule
    answer, date_answer = answer_rule.apply(answer, typed)
    if answer_rule.is_pending(answer):
        date_answer = ""                     # «لم يتم الرد» = مفيش تاريخ رد
    elif not date_answer:
        date_answer = db.today_cairo()      # تاريخ الرد بيتكتب وقت تسجيل الرد
    conn = _connect()
    if row_id >= 1000000:
        table, real_id, date_column = "sarky_entries", row_id - 1000000, "answer_date"
    else:
        table, real_id, date_column = "transactions", row_id, "date_answer"
    exists = conn.execute("SELECT id FROM %s WHERE id=?" % table, (real_id,)).fetchone()
    if not exists:
        conn.close()
        flash("الصف مش موجود", "error")
        return redirect(nxt)
    conn.execute("UPDATE %s SET answer=?, %s=? WHERE id=?" % (table, date_column),
                 (answer, date_answer, real_id))
    db.audit(conn, session["user"]["username"], "update", table, real_id,
             "answer=%s date=%s" % (answer, date_answer))
    conn.commit()
    conn.close()
    flash("اتسجل الرد: %s%s" % (answer, (" — " + date_answer) if date_answer else ""), "ok")
    return redirect(nxt)


@bp.route("/reports/sarky/<int:row_id>/answer-state", methods=["POST"])
def sarky_answer_state(row_id):
    """«تسجيل الرد» من صف السركي: تم الرد (بتاريخ) / لم يتم الرد (بدون تاريخ) — حفظ فوري.

    نفس قاعدة الصف: معرّفات التكليفات المستوردة بتبدأ من 1000000 (جدول sarky_entries).
    """
    from flask import jsonify
    import datefix
    state = (request.form.get("state") or "").strip()
    typed = (request.form.get("date") or "").strip()
    if row_id >= 1000000:
        table, real_id, date_column = "sarky_entries", row_id - 1000000, "answer_date"
    else:
        table, real_id, date_column = "transactions", row_id, "date_answer"
    conn = _connect()
    try:
        exists = conn.execute("SELECT id FROM %s WHERE id=?" % table, (real_id,)).fetchone()
        if not exists:
            return jsonify({"ok": False, "error": "الصف مش موجود"}), 404
        if state == "answered":
            iso = (datefix.to_day(typed) if typed else "") or db.today_cairo()
            conn.execute("UPDATE %s SET answer='تم الرد', %s=? WHERE id=?" % (table, date_column),
                         (iso, real_id))
            label, shown = "تم الرد", iso
        else:
            conn.execute("UPDATE %s SET answer='لم يتم الرد', %s='' WHERE id=?" % (table, date_column),
                         (real_id,))
            label, shown = "لم يتم الرد", ""
        db.audit(conn, session["user"]["username"], "update", table, real_id,
                 "answer=%s date=%s" % (label, shown))
        conn.commit()
    finally:
        conn.close()
    return jsonify({"ok": True, "label": label, "date": shown})


@bp.route("/reports/sarky/answer-all", methods=["POST"])
def sarky_answer_all():
    """«تم التنفيذ» جماعي على نتائج تقرير السركي المفلترة."""
    import urllib.parse
    from werkzeug.datastructures import MultiDict
    args = MultiDict(urllib.parse.parse_qsl(request.form.get("qs") or ""))
    filters = _resolve_filters(args)
    where, params = _sarky_where(filters)
    conn = _connect()
    unanswered = "TRIM(COALESCE(t.answer,'')) IN ('', 'لم يتم الرد')"
    before = conn.execute("SELECT COUNT(*) c" + SARKY_FROM + where + " AND " + unanswered,
                          params).fetchone()["c"]
    today = db.today_cairo()
    import answer_rule
    answer_rule.normalise_table(conn, "transactions")   # «لم يتم الرد» = تاريخ فاضي
    cur = conn.execute(
        "UPDATE transactions SET answer='تم الرد',"
        " date_answer=CASE WHEN TRIM(COALESCE(date_answer,''))='' THEN ? ELSE date_answer END"
        " WHERE id IN (SELECT t.id" + SARKY_FROM + where + ")",
        [today] + params)
    stamped = cur.rowcount
    after = conn.execute("SELECT COUNT(*) c" + SARKY_FROM + where + " AND " + unanswered,
                         params).fetchone()["c"]
    db.audit(conn, session["user"]["username"], "update", "transactions", "",
             "answer-all sarky: %d" % stamped)
    conn.commit()
    conn.close()
    flash("تم التنفيذ على نتائج تقرير السركي: %d صف اتختم بتاريخ %s — كان فاضل %d، بقى %d"
          % (stamped, today, before, after), "ok")
    back = request.form.get("next") or url_for("sarky.sarky")
    if not back.startswith("/") or back.startswith("//"):
        back = url_for("sarky.sarky")
    return redirect(back)


@bp.route("/reports/sarky/<int:row_id>/delete", methods=["POST"])
def sarky_row_delete(row_id):
    """حذف صف واحد من تقرير السركي — ناعم، بيرجع من المحذوفات.

    معرّفات التكليفات المستوردة بتبدأ من 1000000، والباقي معاملات.
    """
    import trash
    nxt = request.form.get("next") or url_for("sarky.sarky")
    if not nxt.startswith("/") or nxt.startswith("//"):
        nxt = url_for("sarky.sarky")
    table = "sarky_entries" if row_id >= 1000000 else "transactions"
    real_id = row_id - 1000000 if row_id >= 1000000 else row_id
    conn = _connect()
    row = conn.execute("SELECT * FROM %s WHERE id=?" % table, (real_id,)).fetchone()
    if row is None:
        conn.close()
        flash("الصف مش موجود", "error")
        return redirect(nxt)
    trash.soft_delete(conn, table, real_id, session["user"]["username"])
    db.audit(conn, session["user"]["username"], "delete", table, real_id,
             "sarky report row")
    conn.commit()
    conn.close()
    flash("اتحذف الصف — بيرجع من «المحذوفات».", "ok")
    return redirect(nxt)


@bp.route("/reports/sarky.<fmt>")
def sarky_export(fmt):
    mode = request.args.get("mode") or "full"
    filters = _resolve_filters(request.args)
    conn = _connect()
    rows = _sarky_rows(conn, filters)
    missing = _missing_counts(conn, filters)
    from views_roster import _answers
    answers = _answers(conn)
    conn.close()
    columns = SARKY_FULL_COLUMNS if mode == "full" else SARKY_SHORT_COLUMNS
    headers = [label for _key, label in columns]
    data = [[row.get(key, "") for key, _label in columns] for row in rows]
    title = "تقرير السركي — تخطيط جديد مبني على أعمدة الاستعلام الأصلي"
    entry_label, answer_label, incoming_label = _period_label(filters)
    date_line = _printed_date_line(filters)
    if date_line:
        title = "%s — %s" % (title, date_line)
    subtitle = ("فترة الإدخال: %s · فترة الإرسال: %s · فترة الرد: %s · عدد السجلات: %d"
                " · بدون تاريخ إدخال: %d · بدون تاريخ رد: %d"
                % (entry_label, incoming_label, answer_label, len(rows),
                   missing["no_entry"], missing["no_answer"]))
    extra = []
    for key, label in (("sarky", "نوع السركي"), ("region", "المنطقة"), ("q", "بحث"),
                       ("from_date", "تاريخ السركي")):
        if filters.get(key):
            extra.append("%s: %s" % (label, filters[key]))
    if extra:
        subtitle += " · " + " · ".join(extra)
    if fmt == "pdf":
        # نفس قالب طباعة السركي الموحّد (هيدر + أعمدة + فوتر)، مش تخطيط تقرير مختلف
        import sarky_print
        sheet_rows = [{"employee_code": row.get("code") or row.get("employee_code") or "",
                       "employee_name": row.get("name") or row.get("employee_name") or "",
                       "job_title": row.get("job_title") or "",
                       "region": row.get("region") or "",
                       "note": row.get("subject") or row.get("note") or ""}
                      for row in rows]
        header = {"doc_date": filters.get("from_date") or "",
                  "address": "تقرير السركي", "sarky_no": ""}
        print_conn = _connect()
        try:
            buf = sarky_print.sheet_pdf(print_conn, header, sheet_rows)
        finally:
            print_conn.close()
        return send_file(buf, mimetype="application/pdf", as_attachment=True, download_name="sarky.pdf")
    buf = xlsx_bytes(title, headers, data, sheet_name="السركي", subtitle=subtitle)
    return send_file(buf, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     as_attachment=True, download_name="sarky.xlsx")


@bp.route("/reports/differences")
def differences():
    """تقرير الفروق (٢٩ عمود) محسوب من البيانات: التجميعي + البيان اليومي + التفريغي.

    لو مفيش كشف تجميعي مستورد أو مفيش بيان يومي، بنرجع لصفوف الإكسل المستوردة
    (الاستيراد القديم) ونقول للمستخدم إن المعروض مستورد مش محسوب.
    """
    import monthly_agg
    conn = _connect()
    latest_import = conn.execute(
        "SELECT id, work_month, file_name FROM monthly_imports ORDER BY id DESC LIMIT 1").fetchone()
    latest_batch = conn.execute(
        "SELECT id, title, period FROM daily_batches ORDER BY id DESC LIMIT 1").fetchone()
    computed, import_info, batch_info = [], None, None
    if latest_import and latest_batch:
        computed = monthly_agg.differences_rows(conn, latest_import["id"], latest_batch["id"])
        import_info, batch_info = latest_import, latest_batch
    imported = conn.execute("SELECT * FROM differences_rows ORDER BY employee_code").fetchall()
    conn.close()
    if computed:
        rows, columns = computed, list(monthly_agg.DIFF_COLUMNS)
    else:
        rows, columns = imported, DIFF_COLUMNS
    return render_template("differences.html", rows=rows, columns=columns,
                           computed=bool(computed), import_info=import_info,
                           batch_info=batch_info, imported_count=len(imported))


@bp.route("/reports/differences/import", methods=["POST"])
def differences_import():
    """استيراد صفوف جدول differences_report من Excel بنفس أعمدته العربية."""
    from openpyxl import load_workbook
    upload = request.files.get("file")
    if not upload or not upload.filename:
        flash("اختر ملف Excel أولًا", "error")
        return redirect(url_for("sarky.differences"))
    wb = load_workbook(upload, data_only=True)
    ws = wb.active
    header = [str(c.value).strip() if c.value is not None else "" for c in ws[1]]
    arabic = {
        "رقم اداء": "employee_code", "رقم الأداء": "employee_code", "الاســــــــــم": "employee_name",
        "الاسم": "employee_name", "منطقة": "region", "اعتيادي": "regular_days",
        "عارضة": "casual_days", "مرضي": "sick_days", "بدل_راحه": "rest_allowance",
        "بدل_راحة": "rest_allowance", "بدل_عطلة": "holiday_allowance",
        "اصابه_عمل": "work_injury", "الاضافي": "overtime", "ساعات_بعد_45": "hours_after_45",
        "بدل_الوجبات": "meals_allowance", "الفئات": "categories",
        "بدل_الانتقال": "transport_allowance", "المشروبات": "drinks", "تصاريح": "permits",
        "فرق_الدقائق": "minutes_diff", "الساعات": "hours",
        "غياب_بدون_اذن": "absence_without_permission", "ساعات_انصراف": "checkout_hours",
        "عدد_ساعات_انصراف": "checkout_count", "ساعات_تأخير": "late_hours",
        "عدد_تأخير": "late_count", "جزاء_غياب": "absence_penalty",
        "جزاء_انصراف": "checkout_penalty", "جزاء_تأخير": "late_penalty",
        "اجمالى_الجزاء": "total_penalty", "مرضي_غير_معتمد": "unapproved_sick",
        "الحقول_فيها_اخطاء": "error_fields",
    }
    columns = [arabic.get(h) for h in header]
    if not any(columns):
        flash("لم يتم التعرف على أي عمود. استخدم أعمدة differences_report نفسها.", "error")
        return redirect(url_for("sarky.differences"))
    conn = _connect()
    added = 0
    for values in ws.iter_rows(min_row=2, values_only=True):
        record = {}
        for value, column in zip(values, columns):
            if not column:
                continue
            if hasattr(value, "strftime"):
                value = value.strftime("%Y-%m-%d")
            record[column] = "" if value is None else str(value).strip()
        if not (record.get("employee_code") or record.get("employee_name")):
            continue
        record["created_at"] = db.now()
        cols = ", ".join(record.keys())
        marks = ", ".join("?" for _ in record)
        conn.execute("INSERT INTO differences_rows (%s) VALUES (%s)" % (cols, marks),
                     list(record.values()))
        added += 1
    db.audit(conn, session["user"]["username"], "import", "differences_rows", "", "rows=%d" % added)
    conn.commit()
    conn.close()
    flash("تم استيراد %d صفًا من جدول الفروق" % added, "ok")
    return redirect(url_for("sarky.differences"))


@bp.route("/reports/differences.<fmt>")
def differences_export(fmt):
    conn = _connect()
    rows = conn.execute("SELECT * FROM differences_rows ORDER BY employee_code").fetchall()
    conn.close()
    headers = [label for _key, label in DIFF_COLUMNS]
    data = [[row[key] for key, _label in DIFF_COLUMNS] for row in rows]
    title = "تقرير الفروق — أعمدة differences_report"
    if fmt == "pdf":
        buf = pdf_bytes(title, headers, data, subtitle="عدد السجلات: %d" % len(rows))
        return send_file(buf, mimetype="application/pdf", as_attachment=True,
                         download_name="differences.pdf")
    buf = xlsx_bytes(title, headers, data, sheet_name="الفروق")
    return send_file(buf, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     as_attachment=True, download_name="differences.xlsx")
