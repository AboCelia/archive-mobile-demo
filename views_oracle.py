"""شاشة «قرارات أوراكل»: بيانات مستوردة من نظام أوراكل للبحث بس.

مش شاشة تحرير: القرارات دي مش بتتعدّل هنا، والبرنامج ما بيبعتهاش لأوراكل. الغرض
البحث والفلاتر، ونفس «تم التنفيذ» الجماعي اللي في باقي الشاشات.

**مفتاح الاستيراد:** رقم القرار + رقم الأداء (بعد تطبيع الأرقام والمسافات).
السبب: رقم القرار لوحده ممكن يتكرر على أكتر من موظف أو يتعاد إصداره، ورقم الأداء
لوحده ليه قرارات كتير. الاتنين مع بعض بيعرّفوا القرار. لو التصدير ما فيهوش رقم
قرار، بنرجع لمفتاح احتياطي: رقم الأداء + نوع القرار + من تاريخ. والاستيراد بيضيف
الناقص بس، وما بيلمسش صف موجود، وبيقول كل صف اتخطى وليه.
"""
import csv
import io

from flask import (Blueprint, current_app, flash, redirect, render_template, request,
                   session, url_for)

import db
import imports_guard

bp = Blueprint("oracle", __name__)

ALIASES = {
    "رقم القرار": "decision_no", "رقم_القرار": "decision_no", "decision_no": "decision_no",
    "قرار": "decision_no",
    "رقم الاداء": "employee_code", "رقم الأداء": "employee_code", "رقم_الاداء": "employee_code",
    "كود الموظف": "employee_code", "employee_code": "employee_code", "emp_no": "employee_code",
    "الاسم": "employee_name", "اسم الموظف": "employee_name", "employee_name": "employee_name",
    "نوع القرار": "decision_type", "نوع_القرار": "decision_type",
    "decision_type": "decision_type",
    "من تاريخ": "from_date", "من_تاريخ": "from_date", "from_date": "from_date",
    "الى تاريخ": "to_date", "إلى تاريخ": "to_date", "to_date": "to_date",
    "المنطقة": "region", "region": "region",
    "ملاحظات": "notes", "notes": "notes",
}

COLUMNS = [("employee_code", "رقم الأداء"), ("employee_name", "الاسم"),
           ("decision_type", "نوع القرار"), ("decision_no", "رقم القرار"),
           ("from_date", "من تاريخ"), ("to_date", "إلى تاريخ"),
           ("region", "المنطقة"), ("answer", "الرد"), ("date_answer", "تاريخ الرد"),
           ("notes", "ملاحظات")]


def _connect():
    return db.connect(current_app.config["DB_PATH"])


def _digits(text):
    """أرقام عربية → لاتينية، وشيل المسافات والكسور."""
    table = str.maketrans("٠١٢٣٤٥٦٧٨٩", "0123456789")
    value = ("" if text is None else str(text)).translate(table).strip()
    if value.endswith(".0"):
        value = value[:-2]
    return value.replace(" ", "")


def _date(text):
    value = ("" if text is None else str(text)).strip()
    if not value:
        return ""
    for sep in ("/", "."):
        if sep in value:
            parts = value.split(sep)
            if len(parts) == 3 and all(part.isdigit() for part in parts):
                a, b, c = parts
                if len(a) == 4:
                    return "%s-%02d-%02d" % (a, int(b), int(c))
                return "%s-%02d-%02d" % (c, int(b), int(a))
    return value[:10]


def make_key(record):
    """المفتاح الثابت: رقم القرار + رقم الأداء + تاريخ القرار، وإلا الاحتياطي.

    التاريخ جزء من المفتاح بقرار المستخدم. عشان كده فيه حارس في الاستيراد:
    لو نفس (رقم القرار + رقم الأداء) موجود بتاريخ مختلف، الصف بيتخطى بسببه
    بدل ما يتضاف كنسخة تانية من نفس القرار.
    """
    number = _digits(record.get("decision_no"))
    code = _digits(record.get("employee_code"))
    when = _date(record.get("from_date"))
    if number and code:
        return "D%s-E%s-%s" % (number, code, when)
    if code:
        return "E%s-%s-%s" % (code, _digits(record.get("decision_type")), when)
    return ""


def business_key(record):
    """هوية القرار بدون التاريخ: بتُستخدم للحارس ضد التكرار عند تغيّر التاريخ."""
    number = _digits(record.get("decision_no"))
    code = _digits(record.get("employee_code"))
    if not (number and code):
        return ""
    return "D%s-E%s" % (number, code)


def _read(upload):
    name = (upload.filename or "").lower()
    if name.endswith(".csv"):
        raw = upload.read()
        for encoding in ("utf-8-sig", "cp1256", "latin-1"):
            try:
                text = raw.decode(encoding)
                break
            except UnicodeDecodeError:
                continue
        else:
            return [], 0
        reader = list(csv.reader(io.StringIO(text)))
        if not reader:
            return [], 0
        header = [cell.strip() for cell in reader[0]]
        return [dict(zip(header, values)) for values in reader[1:]], len(reader) - 1
    from openpyxl import load_workbook
    workbook = load_workbook(upload, data_only=True)
    sheet = workbook.active
    header = [str(cell.value).strip() if cell.value is not None else "" for cell in sheet[1]]
    rows = []
    for values in sheet.iter_rows(min_row=2, values_only=True):
        rows.append({name_: ("" if value is None else value)
                     for name_, value in zip(header, values) if name_})
    return rows, len(rows)


def import_rows(conn, rows):
    """إضافة الناقص بس: الصف الموجود بنفس المفتاح ما بيتغيّرش."""
    added, existing, skipped = 0, 0, []
    seen = {}
    for index, raw in enumerate(rows, start=2):
        record = {}
        for key, value in raw.items():
            field = ALIASES.get(str(key).strip())
            if field and (field not in record or record[field] in ("", None)):
                record[field] = value
        record["decision_no"] = _digits(record.get("decision_no"))
        record["employee_code"] = _digits(record.get("employee_code"))
        record["from_date"] = _date(record.get("from_date"))
        record["to_date"] = _date(record.get("to_date"))
        key = make_key(record)
        if not key:
            skipped.append({"row": index, "reason": "مفيش رقم قرار ولا رقم أداء"})
            continue
        if key in seen:
            skipped.append({"row": index, "reason": "مكرر في الملف (صف %d)" % seen[key]})
            continue
        seen[key] = index
        if conn.execute("SELECT 1 FROM oracle_decisions WHERE oracle_key=?", (key,)).fetchone():
            existing += 1
            continue
        # حارس التاريخ: نفس القرار بتاريخ مختلف = تصدير مصحّح، مش قرار جديد
        identity = business_key(record)
        if identity:
            clash = conn.execute(
                "SELECT from_date FROM oracle_decisions WHERE decision_no=? AND employee_code=?"
                " LIMIT 1", (record.get("decision_no"), record.get("employee_code"))).fetchone()
            if clash is not None:
                skipped.append({"row": index,
                                "reason": "نفس القرار موجود بتاريخ %s — التاريخ في الملف %s"
                                          " (راجع التاريخ، مش قرار جديد)"
                                          % (clash["from_date"] or "—", record.get("from_date") or "—")})
                continue
        conn.execute(
            "INSERT INTO oracle_decisions(oracle_key, decision_no, employee_code, employee_name,"
            " decision_type, from_date, to_date, region, notes, created_at)"
            " VALUES(?,?,?,?,?,?,?,?,?,?)",
            (key, record.get("decision_no"), record.get("employee_code"),
             str(record.get("employee_name") or "").strip(),
             str(record.get("decision_type") or "").strip(),
             record.get("from_date"), record.get("to_date"),
             str(record.get("region") or "").strip(),
             str(record.get("notes") or "").strip(), db.now()))
        added += 1
    return {"added": added, "existing": existing}, skipped


def _filters(args):
    where, params = [], []
    q = (args.get("q") or "").strip()
    d_no = (args.get("d_no") or "").strip()
    if q:
        like = "%" + q + "%"
        where.append("(employee_name LIKE ? OR employee_code LIKE ? OR decision_no LIKE ?"
                     " OR decision_type LIKE ? OR notes LIKE ?)")
        params += [like] * 5
    if d_no:
        where.append("(decision_no = ? OR decision_no LIKE ?)")
        params += [d_no, "%" + d_no + "%"]
    for column in ("decision_type", "region"):
        value = (args.get(column) or "").strip()
        if value:
            where.append("%s = ?" % column)
            params.append(value)
    start = (args.get("start") or "").strip()
    end = (args.get("end") or "").strip()
    if start:
        where.append("from_date >= ?")
        params.append(start)
    if end:
        where.append("from_date <= ?")
        params.append(end)
    return where, params


@bp.route("/oracle-decisions/bulk-delete", methods=["POST"])
def bulk_delete():
    """حذف أكتر من قرار أوراكل مع بعض — حذف ناعم لسلة المحذوفات."""
    ids = [int(value) for value in request.form.getlist("ids") if str(value).strip().isdigit()]
    if not ids:
        flash("ما اخترتش أي قرار", "error")
        return redirect(request.referrer or url_for("oracle.index"))
    conn = _connect()
    import trash
    deleted = 0
    for row_id in ids:
        trash_id = trash.soft_delete(conn, "oracle_decisions", row_id, session["user"]["username"])
        if trash_id:
            deleted += 1
            db.audit(conn, session["user"]["username"], "delete", "oracle_decisions", row_id,
                     "bulk trash=%s" % trash_id)
    conn.commit()
    conn.close()
    flash("اتحذف %d قرار أوراكل — بيرجعوا من شاشة المحذوفات" % deleted if deleted
          else "مفيش قرارات اتحذفت", "ok" if deleted else "error")
    return redirect(request.referrer or url_for("oracle.index"))


@bp.route("/oracle-decisions/<int:row_id>/delete", methods=["POST"])
def delete_row(row_id):
    """حذف قرار أوراكل واحد — ناعم، بيرجع من المحذوفات، ومسجّل في سجل النشاط."""
    import trash
    conn = _connect()
    row = conn.execute("SELECT * FROM oracle_decisions WHERE id=?", (row_id,)).fetchone()
    if row is None:
        conn.close()
        flash("القرار غير موجود", "error")
        return redirect(url_for("oracle.index"))
    trash.soft_delete(conn, "oracle_decisions", row_id, session["user"]["username"])
    db.audit(conn, session["user"]["username"], "delete", "oracle_decisions", row_id,
             row["decision_no"] or "")
    conn.commit()
    conn.close()
    flash("اتحذف القرار — بيرجع من «المحذوفات».", "ok")
    back = request.form.get("next") or url_for("oracle.index")
    if not back.startswith("/") or back.startswith("//"):
        back = url_for("oracle.index")
    return redirect(back)


@bp.route("/oracle-decisions")
def index():
    conn = _connect()
    where, params = _filters(request.args)
    clause = (" WHERE " + " AND ".join(where)) if where else ""
    total = conn.execute("SELECT COUNT(*) c FROM oracle_decisions" + clause,
                         params).fetchone()["c"]
    # المطابقة بالظبط الأول: رقم القرار أو رقم الأداء المطابق يطلع قبل غيره
    order = ""
    order_params = []
    if (request.args.get("d_no") or "").strip():
        order += "CASE WHEN decision_no = ? THEN 0 ELSE 1 END, "
        order_params.append(request.args["d_no"].strip())
    if (request.args.get("q") or "").strip():
        order += "CASE WHEN employee_code = ? THEN 0 ELSE 1 END, "
        order_params.append(request.args["q"].strip())
    rows = conn.execute("SELECT * FROM oracle_decisions" + clause +
                        " ORDER BY " + order + "from_date DESC, id DESC LIMIT 500",
                        params + order_params).fetchall()
    types = [r["decision_type"] for r in conn.execute(
        "SELECT DISTINCT decision_type FROM oracle_decisions"
        " WHERE TRIM(COALESCE(decision_type,''))<>'' ORDER BY 1")]
    regions = [r["region"] for r in conn.execute(
        "SELECT DISTINCT region FROM oracle_decisions"
        " WHERE TRIM(COALESCE(region,''))<>'' ORDER BY 1")]
    unanswered = conn.execute(
        "SELECT COUNT(*) c FROM oracle_decisions" + clause +
        (" AND " if where else " WHERE ") + "TRIM(COALESCE(answer,'')) IN ('', 'لم يتم الرد')",
        params).fetchone()["c"]
    conn.close()
    return render_template("oracle_decisions.html", rows=rows, columns=COLUMNS, total=total,
                           unanswered=unanswered, types=types, regions=regions)


@bp.route("/oracle-decisions/import", methods=["POST"])
@imports_guard.import_guard
def import_view():
    upload = request.files.get("file")
    if not upload or not upload.filename:
        flash("اختر ملف أوراكل (xlsx أو csv)", "error")
        return redirect(url_for("oracle.index"))
    conn = _connect()
    rows, total = _read(upload)
    counts, skipped = import_rows(conn, rows)
    db.audit(conn, session["user"]["username"], "import", "oracle_decisions", "",
             "added=%d existing=%d skipped=%d" % (counts["added"], counts["existing"],
                                                  len(skipped)))
    conn.commit()
    conn.close()
    return render_template("oracle_import_result.html", counts=counts, skipped=skipped,
                           total=total)


@bp.route("/oracle-decisions/answer-all", methods=["POST"])
def answer_all():
    """«تم التنفيذ» على النتائج المفلترة في شاشة أوراكل."""
    import urllib.parse
    from werkzeug.datastructures import MultiDict
    args = MultiDict(urllib.parse.parse_qsl(request.form.get("qs") or ""))
    where, params = _filters(args)
    clause = (" WHERE " + " AND ".join(where)) if where else ""
    conn = _connect()
    unanswered = "TRIM(COALESCE(answer,'')) IN ('', 'لم يتم الرد')"
    before = conn.execute("SELECT COUNT(*) c FROM oracle_decisions" + clause +
                          (" AND " if where else " WHERE ") + unanswered,
                          params).fetchone()["c"]
    today = db.today_cairo()
    import answer_rule
    answer_rule.normalise_table(conn, "oracle_decisions")
    cur = conn.execute(
        "UPDATE oracle_decisions SET answer='تم الرد',"
        " date_answer=CASE WHEN TRIM(COALESCE(date_answer,''))='' THEN ? ELSE date_answer END"
        " WHERE id IN (SELECT id FROM oracle_decisions" + clause + ")", [today] + params)
    stamped = cur.rowcount
    after = conn.execute("SELECT COUNT(*) c FROM oracle_decisions" + clause +
                         (" AND " if where else " WHERE ") + unanswered,
                         params).fetchone()["c"]
    db.audit(conn, session["user"]["username"], "update", "oracle_decisions", "",
             "answer-all %d" % stamped)
    conn.commit()
    conn.close()
    flash("تم التنفيذ على النتائج المفلترة: %d صف اتختم بتاريخ %s — كان فاضل %d، بقى %d"
          % (stamped, today, before, after), "ok")
    back = request.form.get("next") or url_for("oracle.index")
    if not back.startswith("/") or back.startswith("//"):
        back = url_for("oracle.index")
    return redirect(back)
