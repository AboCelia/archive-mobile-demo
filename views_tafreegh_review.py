"""شاشة «مراجعة مواقف التفريغي»: الموظفين اللي عندهم يوم بكود غير معروف.

غير معروف = كود فيه «؟». الفاضي و«#N/A» مش أكواد ومش غير معروفين، واليوم الناقص
ما بيتعدّش غير معروف. المنطقة من ملف الموظفين، ولو الموظف مش موجود بنستخدم عمود
المنطقة في الكشف وبنقول إنه مش في ملف الموظفين.
"""
import uuid

from reports import pdf_bytes, xlsx_bytes
from flask import (Blueprint, abort, current_app, flash, redirect, render_template,
                   request, send_file, session, url_for)

import db
import textnorm
import imports_guard
import tafreegh_codes

bp = Blueprint("tafreegh_review", __name__)

# نتيجة مقارنة الكشفين: في الذاكرة بس (مفيش ملفات ولا صفوف في القاعدة).
LIVE = {}
LIVE_TTL_SECONDS = 3600


def _remember(rows, totals, old_name, new_name, month):
    """يحفظ نتيجة المقارنة في الذاكرة ويرجّع توكن — عشان التصدير والطباعة."""
    import time
    now = time.time()
    for key in [k for k, v in LIVE.items() if now - v["at"] > LIVE_TTL_SECONDS]:
        LIVE.pop(key, None)
    token = uuid.uuid4().hex[:12]
    LIVE[token] = {"rows": rows, "totals": totals, "old_name": old_name,
                   "new_name": new_name, "month": month, "at": now}
    return token


AR_DIGITS = "٠١٢٣٤٥٦٧٨٩"


def _ar(text):
    """أرقام عربية-هندية في الطباعة والملف — زي تقرير الأكسس (قرار ٢١/١٢)."""
    return "".join(AR_DIGITS[int(ch)] if ch.isdigit() and ch.isascii() else ch
                   for ch in str(text))


ITEM_ORDER = ("code", "missions", "permits", "overtime", "minutes")


def _matrix_rows(saved):
    """لكل موظف: بلوك لكل بند (كود/مأموريات/تصاريح/إضافي/دقائق) — جديد وقديم.

    كل صف بيشيل رقم الأداء والاسم، عشان الورقة لما تتقرا على ورق كل سطر يعرّف
    صاحبه (طلب المستخدم ٢١/١٢).
    """
    out = []
    for row in saved["rows"]:
        blocks = {}
        for day in row["days"]:
            key = day.get("item_key") or "code"
            blocks.setdefault(key, {"label": day.get("item") or "كود اليوم", "days": {}})
            blocks[key]["days"][day["day"]] = day
        ordered = [blocks[key] for key in ITEM_ORDER if key in blocks]
        ordered += [value for key, value in blocks.items() if key not in ITEM_ORDER]
        out.append({"employee_code": row["employee_code"], "name": row["name"],
                    "region": row["region"], "blocks": ordered})
    return out


def _flat_rows(saved):
    """صفّان لكل بند ولكل موظف و٣١ عمود يوم — نفس شكل الطباعة بالظبط."""
    out = []
    for index, row in enumerate(_matrix_rows(saved), 1):
        for block in row["blocks"]:
            new_line = [index, row["employee_code"], row["name"], block["label"], "الجديد"]
            old_line = ["", row["employee_code"], row["name"], block["label"], "القديم"]
            for day in range(1, 32):
                item = block["days"].get(day)
                new_line.append((item["new"] or "") if item else "")
                old_line.append((item["old"] or "") if item else "")
            out.append(new_line)
            out.append(old_line)
    return out


def _export_headers():
    return ["م", "رقم الأداء", "الاسم", "البند", "التعديل"] + [str(day) for day in range(1, 32)]


def _connect():
    return db.connect(current_app.config["DB_PATH"])


def _month(value):
    text = (value or "").strip()
    return text[:7] if len(text) >= 7 else db.today_cairo()[:7]


def _employees(conn):
    return {row["code"].strip(): {"name": row["name"] or "", "region": row["region"] or ""}
            for row in conn.execute("SELECT code, name, region FROM employees"
                                    " WHERE TRIM(COALESCE(code,''))<>''")}


def _in_file(conn, code):
    return conn.execute("SELECT 1 FROM employees WHERE TRIM(code)=?", (code,)).fetchone() is not None


@bp.route("/tafreegh-review")
def index():
    conn = _connect()
    month = _month(request.args.get("month"))
    date_from = (request.args.get("from") or "").strip()
    # زي معادلة الشيت: الأيام اللي لسه ما جاتش بتتساب فاضية وما بتتعدّش غير معروفة،
    # فالافتراضي إننا بنقف عند النهارده.
    date_to = (request.args.get("to") or "").strip() or db.today_cairo()
    rows = tafreegh_codes.review_rows(conn, month, date_from, date_to)
    # قائمة اليوم-باليوم: كل صف = موظف في يوم عنده كود فيه «؟» (زي ما اتطلب بالتاريخ)
    day_rows = _unknown_rows(conn, month, date_from, date_to)
    codes = tafreegh_codes.code_counts(conn, month, date_to)
    known = [item for item in codes if "?" not in item["code"]]
    unknown = [item for item in codes if "?" in item["code"]]
    import monthly
    for row in rows:
        row["in_file"] = _in_file(conn, row["employee_code"])
        row["minutes"] = monthly.minutes_summary(conn, row["employee_code"], month)
    stored = conn.execute("SELECT COUNT(*) c FROM tafreegh_codes WHERE work_month=?",
                          (month,)).fetchone()["c"]
    import monthly as monthly_mod
    sample = monthly_mod.minutes_summary(conn, rows[0]["employee_code"], month) if rows else None
    conn.close()
    return render_template("tafreegh_review.html", rows=rows, month=month, today=db.today_cairo(),
                           minutes_rule=(sample or {}).get("rule", ""),
                           date_from=date_from, date_to=date_to,
                           day_rows=day_rows,
                           employees_count=len(rows),
                           days_count=sum(len(row["days"]) for row in rows),
                           codes_known=known, codes_unknown=unknown, stored=stored)


def _unknown_rows(conn, month, date_from="", date_to=""):
    """كل يوم فيه كود فيه «؟»: الموظف والتاريخ والكود — مصدر الشاشة والتصدير.

    المنطقة والإدارة (التبعية الفنية) بيتجيبوا من ملف الموظفين، ولو مش موجود
    بيرجع لمنطقة الكشف — ما بنخترعش قيمة.
    """
    sql = ("SELECT c.id, c.employee_code, c.employee_name, c.work_date, c.day, c.code,"
           " COALESCE(NULLIF(TRIM(e.region), ''), NULLIF(TRIM(c.region), '')) AS region,"
           " NULLIF(TRIM(e.technical_dep), '') AS admin"
           " FROM tafreegh_codes c LEFT JOIN employees e ON TRIM(e.code)=TRIM(c.employee_code)"
           " WHERE c.work_month=? AND c.code LIKE ?")
    params = [month, "%?%"]
    if date_from:
        sql += " AND c.work_date >= ?"
        params.append(date_from)
    if date_to:
        sql += " AND c.work_date <= ?"
        params.append(date_to)
    return conn.execute(sql + " ORDER BY c.employee_code, c.day", params).fetchall()


@bp.route("/tafreegh-review/unknown.<fmt>")
def export_unknown(fmt):
    """تصدير قائمة الأكواد اللي فيها «؟» — نفس ستة أعمدة الشاشة في Excel وPDF."""
    conn = _connect()
    month = _month(request.args.get("month"))
    date_from = (request.args.get("from") or "").strip()
    date_to = (request.args.get("to") or "").strip() or db.today_cairo()
    rows = _unknown_rows(conn, month, date_from, date_to)
    conn.close()
    headers = ["رقم الأداء", "الاسم", "المنطقة", "الإدارة", "اليوم", "المتغير"]
    data = [[row["employee_code"], row["employee_name"] or "", row["region"] or "",
             row["admin"] or "", textnorm.display_date(row["work_date"]), row["code"]]
            for row in rows]
    employees = len({row["employee_code"] for row in rows})
    subtitle = ("مراجعة مواقف التفريغي — المتغيرات اللي فيها «؟» · الشهر: %s · "
                "موظفين: %d · أيام: %d" % (month, employees, len(rows)))
    title = "مراجعة مواقف التفريغي — متغيرات فيها «؟»"
    if fmt == "pdf":
        return send_file(pdf_bytes(title, headers, data, subtitle=subtitle,
                                   arabic_digits=True),
                         mimetype="application/pdf", as_attachment=True,
                         download_name="tafreegh-unknown-%s.pdf" % month)
    return send_file(xlsx_bytes(title, headers, data, sheet_name="متغيرات فيها ؟",
                                subtitle=subtitle),
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     as_attachment=True, download_name="tafreegh-unknown-%s.xlsx" % month)


@bp.route("/tafreegh-review/import", methods=["POST"])
@imports_guard.import_guard
def import_view():
    upload = request.files.get("file")
    month = _month(request.form.get("month"))
    if not upload or not upload.filename:
        flash("اختر ملف الكشف (xlsx)", "error")
        return redirect(url_for("tafreegh_review.index", month=month))
    from openpyxl import load_workbook
    workbook = load_workbook(upload, data_only=True)
    sheet_name = request.form.get("sheet") or ("كشف تفريغى" if "كشف تفريغى" in workbook.sheetnames
                                               else ("كشف تفريغى " if "كشف تفريغى " in workbook.sheetnames
                                                     else workbook.sheetnames[0]))
    sheet = workbook[sheet_name]
    conn = _connect()
    # قاعدة قديمة ممكن تكون ناقصة أعمدة جديدة (العنوان/الاعتماد) — نضيفها قبل الكتابة
    db.sync_columns(conn)
    entries, stats = tafreegh_codes.parse_sheet(sheet.iter_rows(values_only=True), month,
                                                _employees(conn),
                                                cutoff=request.form.get("until") or None)
    if stats.get("error"):
        conn.close()
        flash(stats["error"], "error")
        return redirect(url_for("tafreegh_review.index", month=month))
    cur = conn.execute("INSERT INTO tafreegh_imports(work_month, title, file_name, imported_at,"
                       " imported_by, note) VALUES(?,?,?,?,?,?)",
                       (month, (request.form.get("title") or "").strip(), upload.filename,
                        db.now(), session["user"]["username"], "أكواد مواقف التفريغي"))
    import_id = cur.lastrowid
    saved = tafreegh_codes.store(conn, month, entries, import_id=import_id)
    db.audit(conn, session["user"]["username"], "import", "tafreegh_codes", import_id,
             "month=%s codes=%d" % (month, saved))
    conn.commit()
    conn.close()
    message = ("اتخزّن %d كود لـ%d موظف في شهر %s." % (saved, stats["employees"], month))
    if stats["missing_employees"]:
        message += " منهم %d موظف مش في ملف الموظفين (المنطقة من الكشف)." % stats["missing_employees"]
    flash(message, "ok" if saved else "error")
    return redirect(url_for("tafreegh_review.index", month=month))


@bp.route("/tafreegh-review/compare")
def compare():
    """شاشة الفرق بين كشف تفريغي قديم وكشف جديد — رفع الملفين على الشاشة نفسها."""
    return render_template("tafreegh_codes_compare.html", month=_month(request.args.get("month")),
                           rows=None, totals=None, old_name="", new_name="")


@bp.route("/tafreegh-review/compare", methods=["POST"])
@imports_guard.import_guard
def compare_upload():
    month = _month(request.form.get("month"))
    old_file = request.files.get("old_file")
    new_file = request.files.get("new_file")
    if not (old_file and old_file.filename and new_file and new_file.filename):
        flash("اختار كشفين: التفريغي القديم والتفريغي الجديد", "error")
        return redirect(url_for("tafreegh_review.compare", month=month))
    from openpyxl import load_workbook
    conn = _connect()
    employees = _employees(conn)
    conn.close()
    parsed, parsed_items = [], []
    for label, upload in (("القديم", old_file), ("الجديد", new_file)):
        workbook = load_workbook(upload, data_only=True)
        sheet = workbook[("كشف تفريغى" if "كشف تفريغى" in workbook.sheetnames
                          else workbook.sheetnames[0])]
        entries, items, stats = tafreegh_codes.parse_sheet_full(
            sheet.iter_rows(values_only=True), month, employees)
        if stats.get("error"):
            flash("ملف %s: %s" % (label, stats["error"]), "error")
            return redirect(url_for("tafreegh_review.compare", month=month))
        parsed.append(entries)
        parsed_items.append(items)
    rows, totals = tafreegh_codes.compare_entries(parsed[0], parsed[1],
                                                  parsed_items[0], parsed_items[1])
    token = _remember(rows, totals, old_file.filename, new_file.filename, month)
    return render_template("tafreegh_codes_compare.html", month=month, rows=rows, totals=totals,
                           old_name=old_file.filename, new_name=new_file.filename,
                           token=token)


@bp.route("/tafreegh-review/compare/print")
def compare_print():
    token = (request.args.get("token") or "").strip()
    saved = LIVE.get(token)
    if not saved:
        flash("نتيجة المقارنة خلصت (بتفضل محفوظة ساعة). ارفع الكشفين تاني.", "error")
        return redirect(url_for("tafreegh_review.compare"))
    # نفس شكل تقرير الأكسس «طباعه الفرق 2» (صورة المستخدم ٢١/١٢): صفّان لكل موظف
    # (الجديد فوق والقديم تحت) و٣١ عمود يوم، والخانة بتتكتب بس في الأيام اللي اختلفت.
    rows = _matrix_rows(saved)
    return render_template("tafreegh_codes_print.html", rows=rows,
                           totals=saved["totals"], month=saved["month"],
                           old_name=saved["old_name"], new_name=saved["new_name"],
                           token=token)


@bp.route("/tafreegh-review/compare.<fmt>")
def compare_export(fmt):
    token = (request.args.get("token") or "").strip()
    saved = LIVE.get(token)
    if not saved:
        flash("نتيجة المقارنة خلصت (بتفضل محفوظة ساعة). ارفع الكشفين تاني.", "error")
        return redirect(url_for("tafreegh_review.compare"))
    rows = _flat_rows(saved)
    title = "فرق التفريغي — %s مقابل %s" % (saved["old_name"], saved["new_name"])
    subtitle = ("شهر %s · %d موظف اتغيّر · %d يوم مختلف"
                % (saved["month"], saved["totals"]["employees"], len(rows)))
    if fmt == "xlsx":
        buf = xlsx_bytes(title, _export_headers(), rows, sheet_name="فرق التفريغي",
                         subtitle=subtitle)
        return send_file(buf, as_attachment=True, download_name="فرق-التفريغي.xlsx",
                         mimetype="application/vnd.openxmlformats-officedocument"
                                  ".spreadsheetml.sheet")
    if fmt == "pdf":
        buf = pdf_bytes(title, _export_headers(), rows, subtitle=subtitle, arabic_digits=True)
        return send_file(buf, as_attachment=True, download_name="فرق-التفريغي.pdf",
                         mimetype="application/pdf")
    abort(404)


@bp.route("/tafreegh-review/fix", methods=["POST"])
def fix():
    row_id = request.form.get("row_id")
    code = request.form.get("code")
    month = _month(request.form.get("month"))
    conn = _connect()
    try:
        row_id = int(row_id)
    except (TypeError, ValueError):
        conn.close()
        flash("سجل غير معروف", "error")
        return redirect(url_for("tafreegh_review.index", month=month))
    ok, message = tafreegh_codes.fix_code(conn, row_id, code)
    if ok:
        db.audit(conn, session["user"]["username"], "update", "tafreegh_codes", row_id, code)
    conn.commit()
    conn.close()
    flash(message, "ok" if ok else "error")
    return redirect(url_for("tafreegh_review.index", month=month))


@bp.route("/tafreegh-review/<int:import_id>/approve", methods=["POST"])
def approve_import(import_id):
    """اعتماد دفعة التفريغي: بيتسجل التاريخ والمستخدم، والدفعة تبقى مقفولة."""
    conn = _connect()
    conn.execute("UPDATE tafreegh_imports SET approved=1, approved_by=?, approved_at=?"
                 " WHERE id=?", (session["user"]["username"], db.now(), import_id))
    db.audit(conn, session["user"]["username"], "approve", "tafreegh_imports", import_id, "")
    conn.commit()
    conn.close()
    flash("اتعتمدت دفعة التفريغي", "ok")
    return redirect(url_for("import_center.index"))


@bp.route("/tafreegh-review/<int:import_id>/unapprove", methods=["POST"])
def unapprove_import(import_id):
    conn = _connect()
    conn.execute("UPDATE tafreegh_imports SET approved=0, approved_by=NULL, approved_at=NULL"
                 " WHERE id=?", (import_id,))
    db.audit(conn, session["user"]["username"], "unapprove", "tafreegh_imports", import_id, "")
    conn.commit()
    conn.close()
    flash("اتلغى اعتماد دفعة التفريغي", "ok")
    return redirect(url_for("import_center.index"))
