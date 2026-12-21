"""حافز الشهر: استيراد ثم تخزين مع منع التكرار.

مبني على جدولي الملف الأصلي:
- `import_hafiz` (1,058 صفًا)  → جدول الاستيراد المرحلي `hafiz_import`
- `hafiz_store` (16,663 صفًا)  → جدول التخزين `hafiz_store`
- استعلام `qur_add_hafiz`: INSERT ... SELECT من الاستيراد حيث لا يوجد نفس `colect` في التخزين.
- استعلام `qur_hafiz`: تصفية بالمنطقة والحافز والشهر وبحث حر.

فرق واحد مقصود عن الملف الأصلي:
المفتاح `colect` الفارغ في Access لا يُطابق نفسه في `NOT EXISTS`، فيُضاف من جديد في كل استيراد.
والنتيجة في الملف أنه تراكمت صفوف فارغة تمامًا: 6,118 صفًا من 16,663 (37%) بلا رقم ولا اسم ولا
شهر ولا قيمة. هنا لا تُضاف الصفوف الفارغة أصلًا، وتُعرض في المعاينة مع سبب الحجب.
"""
import uuid

from flask import (Blueprint, current_app, flash, redirect, render_template, request,
                   send_file, session, url_for)

import db
import imports_guard
from reports import pdf_bytes, xlsx_bytes

bp = Blueprint("hafiz", __name__)

COLUMNS = [("employee_code", "رقم الحافز"), ("name", "الاسم"), ("department", "الإدارة"),
           ("region", "المنطقة"), ("value", "الحافز"), ("month_label", "شهر الحافز"),
           ("colect", "مفتاح التجميع")]

HEADER_ALIASES = {
    "idd_hafiz": "employee_code", "رقم_الحافز": "employee_code", "رقم الحافز": "employee_code",
    "name_hafiz": "name", "الاسم": "name", "edara": "department", "الإدارة": "department",
    "الادارة": "department", "elmanteka": "region", "المنطقة": "region",
    "elhafiz": "value", "الحافز": "value", "hafiz_month": "month_label",
    "شهر_الحافز": "month_label", "شهر الحافز": "month_label", "colect": "colect",
    "مفتاح_التجميع": "colect",
}


def _connect():
    return db.connect(current_app.config["DB_PATH"])


def _key(record):
    """مفتاح التجميع: من الملف إن وُجد، وإلا يُبنى من رقم الحافز + الشهر.

    قيم الخلايا ممكن تكون أرقام (تصدير Access)، فبنحوّلها لنص بأمان قبل .strip().
    """
    import textnorm
    raw = textnorm.safe_text(record.get("colect"))
    if raw:
        return raw
    code = textnorm.safe_text(record.get("employee_code"))
    month = textnorm.safe_text(record.get("month_label"))
    if code and month:
        return "%s%s" % (code, month)
    return ""


def _same_value(first, second):
    """مقارنة قيمة الحافز: الاتنين فاضيين = متساويين، وغير كده بمقارنة رقمية."""
    if first is None and second is None:
        return True
    if first is None or second is None:
        return False
    try:
        return abs(float(first) - float(second)) < 0.005
    except (TypeError, ValueError):
        return str(first).strip() == str(second).strip()


def _existing(conn, code, month):
    """صفوف المخزَّن لنفس الموظف ونفس الشهر، الأقدم أولًا."""
    return conn.execute(
        "SELECT * FROM hafiz_store WHERE TRIM(employee_code)=? AND TRIM(month_label)=?"
        " ORDER BY id", (code, month)).fetchall()


def _fmt(value):
    if value is None:
        return "فاضي"
    try:
        number = float(value)
    except (TypeError, ValueError):
        return str(value)
    return ("%.0f" % number) if abs(number - round(number)) < 0.005 else ("%.2f" % number)


def _classify(conn, record):
    """يصنّف صفًا واحدًا: جديد، أو موجود بنفس القيمة، أو موجود بقيمة مختلفة هيتحدث.

    المفتاح هو (رقم الحافز، شهر الحافز). الصفوف اللي مفتاحها فاضي محجوبة وما تدخلش أبدًا.
    """
    import textnorm
    code = textnorm.safe_text(record.get("employee_code"))
    month = textnorm.safe_text(record.get("month_label"))
    if not _key(record):
        return "blocked", "مفتاح التجميع فارغ (لا رقم حافز ولا شهر)"
    if not code:
        return "blocked", "رقم الحافز فارغ"
    if not month:
        return "blocked", "شهر الحافز فارغ"
    rows = _existing(conn, code, month)
    if not rows:
        return "new", ""
    extra = ""
    if len(rows) > 1:
        extra = " (المخزَّن فيه %d صفوف لنفس الموظف والشهر: %s)" % (
            len(rows), "، ".join(str(row["id"]) for row in rows))
    if any(_same_value(row["value"], record.get("value")) for row in rows):
        return "duplicate", "موجود بنفس القيمة — مش هيتغير" + extra
    return "update", "موجود بقيمة مختلفة: المخزَّن %s والمطلوب %s — هيتحدث في نفس الصف%s" % (
        _fmt(rows[0]["value"]), _fmt(record.get("value")), extra)


@bp.route("/hafiz")
def index():
    conn = _connect()
    month = (request.args.get("month") or "").strip()
    region = (request.args.get("region") or "").strip()
    value = (request.args.get("value") or "").strip()
    q = (request.args.get("q") or "").strip()
    where, params = ["1=1"], []
    if month:
        where.append("month_label LIKE ?")
        params.append("%" + month + "%")
    if region:
        where.append("region LIKE ?")
        params.append("%" + region + "%")
    if value:
        where.append("CAST(value AS TEXT) LIKE ?")
        params.append("%" + value + "%")
    if q:
        where.append("(name || ' ' || department || ' ' || month_label || ' ' || employee_code) LIKE ?")
        params.append("%" + q + "%")
    sql = "SELECT * FROM hafiz_store WHERE " + " AND ".join(where)
    rows = conn.execute(sql + " ORDER BY month_label DESC, region, name LIMIT 1000", params).fetchall()
    total = conn.execute("SELECT COUNT(*) c, COALESCE(SUM(value),0) s FROM (%s)" % sql,
                         params).fetchone()
    months = [r["month_label"] for r in conn.execute(
        "SELECT DISTINCT month_label FROM hafiz_store WHERE month_label<>'' ORDER BY month_label DESC")]
    regions = [r["region"] for r in conn.execute(
        "SELECT DISTINCT region FROM hafiz_store WHERE region<>'' ORDER BY region")]
    conn.close()
    return render_template("hafiz.html", rows=rows, columns=COLUMNS, month=month, region=region,
                           value=value, q=q, months=months, regions=regions, total=total)


@bp.route("/hafiz/import", methods=["POST"])
@imports_guard.import_guard
def import_file():
    from openpyxl import load_workbook
    upload = request.files.get("file")
    if not upload or not upload.filename:
        flash("اختر ملف Excel", "error")
        return redirect(url_for("hafiz.index"))
    wb = load_workbook(upload, data_only=True)
    ws = wb.active
    header = [str(c.value).strip() if c.value is not None else "" for c in ws[1]]
    columns = [HEADER_ALIASES.get(h) for h in header]
    if "employee_code" not in columns or "value" not in columns:
        flash("الملف لازم يحتوي عمودَي رقم الحافز والحافز", "error")
        return redirect(url_for("hafiz.index"))
    batch_id = uuid.uuid4().hex[:12]
    conn = _connect()
    added = 0
    seen_pairs = {}
    for values in ws.iter_rows(min_row=2, values_only=True):
        record = {"batch_id": batch_id}
        for value, column in zip(values, columns):
            if column:
                record[column] = "" if value is None else str(value).strip()
        if not any(record.get(k) for k in ("employee_code", "name", "month_label", "value")):
            # صف فارغ تمامًا: يُسجَّل كـ «فارغ» ليظهر في المعاينة، ولا يُضاف أبدًا
            conn.execute(
                "INSERT INTO hafiz_import(batch_id, employee_code, name, department, region, value,"
                " month_label, colect, status, reason, created_at) VALUES(?,?,?,?,?,?,?,?,?,?,?)",
                (batch_id, "", record.get("name", ""), record.get("department", ""),
                 record.get("region", ""), None, "", "", "empty", "صف فارغ تمامًا", db.now()))
            added += 1
            continue
        try:
            record["value"] = float(str(record.get("value", "")).replace(",", "") or 0)
        except ValueError:
            record["value"] = None
        record["colect"] = _key(record)
        import textnorm
        pair = (textnorm.safe_text(record.get("employee_code")),
                textnorm.safe_text(record.get("month_label")))
        if all(pair) and pair in seen_pairs:
            status = "duplicate"
            reason = ("مكرر داخل نفس الملف (نفس الموظف والشهر) — أول صف في الملف هو اللي بيتطبق")
        else:
            status, reason = _classify(conn, record)
            if all(pair):
                seen_pairs[pair] = status
        conn.execute(
            "INSERT INTO hafiz_import(batch_id, employee_code, name, department, region, value,"
            " month_label, colect, status, reason, created_at) VALUES(?,?,?,?,?,?,?,?,?,?,?)",
            (batch_id, record.get("employee_code", ""), record.get("name", ""),
             record.get("department", ""), record.get("region", ""), record.get("value"),
             record.get("month_label", ""), record.get("colect", ""), status, reason, db.now()))
        added += 1
    db.audit(conn, session["user"]["username"], "import", "hafiz_import", batch_id, "rows=%d" % added)
    conn.commit()
    conn.close()
    return redirect(url_for("hafiz.preview", batch_id=batch_id))


@bp.route("/hafiz/preview/<batch_id>")
def preview(batch_id):
    conn = _connect()
    rows = conn.execute("SELECT * FROM hafiz_import WHERE batch_id=? ORDER BY status, id",
                        (batch_id,)).fetchall()
    counts = {row["status"]: row["c"] for row in conn.execute(
        "SELECT status, COUNT(*) c FROM hafiz_import WHERE batch_id=? GROUP BY status", (batch_id,))}
    conn.close()
    return render_template("hafiz_preview.html", rows=rows, columns=COLUMNS + [
        ("status", "الحالة"), ("reason", "السبب")], counts=counts, batch_id=batch_id)


@bp.route("/hafiz/apply/<batch_id>", methods=["POST"])
def apply_batch(batch_id):
    """يطبّق المعاينة: الجديد يُضاف، ونفس الموظف والشهر بقيمة مختلفة يتحدث في نفس الصف."""
    conn = _connect()
    rows = conn.execute("SELECT * FROM hafiz_import WHERE batch_id=? AND status IN ('new','update')"
                        " ORDER BY id", (batch_id,)).fetchall()
    added = updated = unchanged = 0
    failed = 0
    username = session["user"]["username"]
    for row in rows:
        code = (row["employee_code"] or "").strip()
        month = (row["month_label"] or "").strip()
        if row["status"] == "new":
            try:
                conn.execute(
                    "INSERT INTO hafiz_store(employee_code, name, department, region, value,"
                    " month_label, colect, source, created_at) VALUES(?,?,?,?,?,?,?,?,?)",
                    (code, row["name"], row["department"], row["region"], row["value"],
                     month, row["colect"], "استيراد %s" % batch_id, db.now()))
                added += 1
            except Exception:
                conn.execute("UPDATE hafiz_import SET status='blocked', reason=? WHERE id=?",
                             ("مفتاح التجميع موجود بالفعل في المخزَّن", row["id"]))
                failed += 1
            continue
        # تحديث: نفس الموظف والشهر، الصف الأقدم في المخزَّن
        existing = _existing(conn, code, month)
        if not existing:
            conn.execute("UPDATE hafiz_import SET status='new' WHERE id=?", (row["id"],))
            try:
                conn.execute(
                    "INSERT INTO hafiz_store(employee_code, name, department, region, value,"
                    " month_label, colect, source, created_at) VALUES(?,?,?,?,?,?,?,?,?)",
                    (code, row["name"], row["department"], row["region"], row["value"],
                     month, row["colect"], "استيراد %s" % batch_id, db.now()))
                added += 1
            except Exception:
                failed += 1
            continue
        if any(_same_value(item["value"], row["value"]) for item in existing):
            unchanged += 1
            continue
        target = existing[0]
        try:
            conn.execute(
                "UPDATE hafiz_store SET value=?, name=?, department=?, region=?, colect=?,"
                " source=?, updated_at=? WHERE id=?",
                (row["value"], row["name"], row["department"], row["region"], row["colect"],
                 "تحديث %s" % batch_id, db.now(), target["id"]))
            updated += 1
            db.audit(conn, username, "update", "hafiz_store", target["id"],
                     "%s / %s: %s → %s" % (code, month, _fmt(target["value"]),
                                            _fmt(row["value"])))
        except Exception:
            conn.execute("UPDATE hafiz_import SET status='blocked', reason=? WHERE id=?",
                         ("تعذر تحديث الصف: مفتاح التجميع الجديد مستخدم بالفعل", row["id"]))
            failed += 1
    counts = {row["status"]: row["c"] for row in conn.execute(
        "SELECT status, COUNT(*) c FROM hafiz_import WHERE batch_id=? GROUP BY status", (batch_id,))}
    unchanged += counts.get("duplicate", 0)
    blocked = counts.get("blocked", 0)
    empty = counts.get("empty", 0)
    db.audit(conn, username, "create", "hafiz_store", batch_id,
             "added=%d updated=%d unchanged=%d blocked=%d empty=%d"
             % (added, updated, unchanged, blocked, empty))
    conn.commit()
    conn.close()
    flash("تمت الإضافة: %d · موجود بنفس القيمة (اتخطى): %d · بقيمة مختلفة (اتحدث): %d"
          " · محجوب: %d · صفوف فارغة: %d"
          % (added, unchanged, updated, blocked, empty),
          "ok" if (added or updated) else "error")
    return redirect(url_for("hafiz.index"))


@bp.route("/hafiz.<fmt>")
def export(fmt):
    conn = _connect()
    rows = conn.execute("SELECT * FROM hafiz_store ORDER BY month_label DESC, region, name").fetchall()
    conn.close()
    headers = [label for _k, label in COLUMNS]
    data = [[row[k] if row[k] is not None else "" for k, _l in COLUMNS] for row in rows]
    title = "حافز الشهر — المخزَّن"
    subtitle = "عدد السجلات: %d" % len(rows)
    if fmt == "pdf":
        return send_file(pdf_bytes(title, headers, data, subtitle=subtitle),
                         mimetype="application/pdf", as_attachment=True,
                         download_name="hafiz.pdf")
    return send_file(xlsx_bytes(title, headers, data, sheet_name="الحافز"),
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     as_attachment=True, download_name="hafiz.xlsx")
