"""شاشة البيان اليومي: استيراد، مراجعة، تجميع، تصدير."""
import os
import uuid
from datetime import date

from flask import (Blueprint, current_app, flash, redirect, render_template,
                   request, send_file, session, url_for)

import db
import empnames
import imports_guard
import statement
import tafreegh
import textnorm
from reports import pdf_bytes, xlsx_bytes

bp = Blueprint("statement", __name__)

COLUMNS = {
    "رقم_اداء": "employee_code", "رقم الاداء": "employee_code", "رقم الأداء": "employee_code",
    "الاســــــــــم": "employee_name", "الاسم": "employee_name",
    "الاسم_المستعار": "employee_name", "اسم_المستعار": "employee_name",
    "مسلسل": "row_no", "المتغير": "variable", "التصاريح": "permits", "المسافة": "distance",
    "الاضافي": "overtime_days", "ساعات_الاضافي": "overtime",
    "عدد_ايام_الاضافي": "overtime_days", "ساعات_الرضاعة": "nursing_hours",
    "ساعات_خاصة": "special_hours", "الجزاءات": "penalties",
    "دخول_معتمد": "approved_in", "خروج_معتمد": "approved_out",
    "دخول_بصمة": "fp_in", "خروج_بصمة": "fp_out",
    "تقديم_موقف": "submitted_var", "الموافقة": "approval", "ملاحظات": "note",
}
NUMERIC = ("permits", "distance", "overtime", "overtime_days", "nursing_hours", "special_hours",
           "penalties")

# أعمدة موجودة في جدول «بيان_يومي» في Access ومش محتاجين نخزنها: بنقبلها ونتجاهلها
# بدل ما تتقال «أعمدة غير معروفة». ترتيب الجدول عنده:
# مسلسل، رقم_اداء، الاسم_المستعار، المتغير، التصاريح، المسافة، الاضافي، ساعات_الرضاعة،
# ساعات_خاصة، الجزاءات، دخول_معتمد، خروج_معتمد، دخول_بصمة، خروج_بصمة، تقديم_موقف،
# الموافقة، ملاحظات، عدد_ايام_الاضافي، ساعات_الاضافي، ترتيب
IGNORED_HEADERS = {"مسلسل", "ترتيب"}


def _connect():
    return db.connect(current_app.config["DB_PATH"])


def _cfg(conn):
    return {row["key"]: row["value"] for row in conn.execute(
        "SELECT key, value FROM settings WHERE key LIKE 'daily_%'")}


def _cell(value):
    if value is None:
        return ""
    if hasattr(value, "strftime"):
        return value.strftime("%Y-%m-%d %H:%M:%S") if getattr(value, "hour", 0) else value.strftime("%Y-%m-%d")
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def parse_statement(path):
    from openpyxl import load_workbook
    # ملاحظة: read_only جرّبته على ملفه وطلع **أبطأ** (12.4 ث مقابل 9.4) — رجعنا للقراءة العادية
    wb = load_workbook(path, data_only=True)
    ws = wb.active
    header = [_cell(c.value) for c in ws[1]]
    columns = [COLUMNS.get(h) for h in header]
    unknown = [h for h, c in zip(header, columns)
               if h and not c and h not in IGNORED_HEADERS]
    rows = []
    for index, values in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        record = {"_row": index}
        for value, column in zip(values, columns):
            if not column:
                continue
            text = _cell(value)
            if column == "row_no":
                try:
                    record["row_no"] = int(float(text)) if text else None
                except ValueError:
                    record["row_no"] = None
                continue
            if column in NUMERIC:
                # الخلية الفاضية ما تمسحش قيمة عمود تاني اتقرأ قبله:
                # «الاضافي» و«عدد_ايام_الاضافي» بيروحوا لنفس الحقل، والثاني عند
                # المستخدم فاضي — فكان بيمسح قيمة الأول (كانت بتطلع أصفار دايمًا).
                if text == "" and record.get(column) not in (None, ""):
                    continue
                try:
                    record[column] = float(text or 0)
                except ValueError:
                    record[column] = 0.0
            else:
                record[column] = text
        if record.get("employee_code") or record.get("employee_name"):
            rows.append(record)
    return rows, unknown


def _attendance_for(conn, code, work_date):
    row = conn.execute(
        "SELECT * FROM attendance WHERE code=? AND (from_date IS NULL OR from_date<=?)"
        " AND (to_date IS NULL OR to_date>=?) ORDER BY from_date DESC LIMIT 1",
        (code, work_date, work_date)).fetchone()
    return dict(row) if row else {}


SPECIAL_HOURS_TYPE = "ساعات خاصة"


def _decision_hours(conn, code, work_date):
    """ساعات خاصة من قرار ساري بيغطي اليوم ده (مش من جدول الساعات القديم).

    يرجع {"hours": رقم أو None, "decision_id": رقم, "missing": True/False}.
    """
    day = str(work_date or "")[:10]
    if not day:
        return {"hours": None, "decision_id": None, "missing": False}
    rows = conn.execute(
        "SELECT id, hours, from_date, to_date FROM decisions"
        " WHERE employee_code=? AND TRIM(decision_type)=?"
        " AND (from_date IS NULL OR TRIM(from_date)='' OR substr(from_date,1,10)<=?)"
        " AND (to_date IS NULL OR TRIM(to_date)='' OR substr(to_date,1,10)>=?)"
        " ORDER BY substr(from_date,1,10) DESC, id DESC", (code, SPECIAL_HOURS_TYPE, day, day)
    ).fetchall()
    if not rows:
        return {"hours": None, "decision_id": None, "missing": False}
    row = rows[0]
    try:
        hours = float(row["hours"]) if row["hours"] not in (None, "") else None
    except (TypeError, ValueError):
        hours = None
    return {"hours": hours, "decision_id": row["id"], "missing": hours is None}


def _mapping_for(conn, code, work_date, import_id=None):
    sql = "SELECT kind, value FROM variable_map WHERE employee_code=? AND work_date=?"
    params = [code, work_date]
    if import_id:
        sql += " AND import_id=?"
        params.append(int(import_id))
    else:
        latest = latest_imports(conn, [str(work_date)[:7]]).get(str(work_date)[:7])
        if latest:
            sql += " AND import_id=?"
            params.append(latest)
    rows = conn.execute(sql, params).fetchall()
    if not rows and not import_id:
        rows = conn.execute("SELECT kind, value FROM variable_map WHERE employee_code=?"
                            " AND work_date=? AND import_id IS NULL",
                            (code, work_date)).fetchall()
    return {r["kind"]: r["value"] for r in rows}


def compute_batch(conn, batch_id):
    cfg = _cfg(conn)
    names = empnames.name_index(conn)
    rows = conn.execute("SELECT * FROM daily_rows WHERE batch_id=?", (batch_id,)).fetchall()
    conn.execute("DELETE FROM daily_results WHERE batch_id=?", (batch_id,))
    results = []
    print("[المراجعة] بدء حساب %d صف" % len(rows), flush=True)
    for index, row in enumerate(rows, 1):
        if index % 1000 == 0:
            _progress("مراجعة", index, len(rows))
        data = dict(row)
        work_day = (data["approved_in"] or "")[:10]
        attendance = _attendance_for(conn, data["employee_code"], work_day)
        mapping = _mapping_for(conn, data["employee_code"], work_day)
        decision = _decision_hours(conn, data["employee_code"], work_day)
        data["employee_name"] = empnames.resolve(names, data["employee_code"],
                                                 data["employee_name"])
        outcome = statement.evaluate_row(data, attendance, mapping, cfg,
                                         decision_hours=decision["hours"],
                                         hours_missing=decision["missing"])
        conn.execute(
            "INSERT INTO daily_results(batch_id, row_id, employee_code, employee_name, work_date,"
            " minutes, permit_minutes, total_minutes, flags, error_count, error_labels,"
            " decision_hours, hours_missing) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)",
            (batch_id, row["id"], data["employee_code"], data["employee_name"], outcome["work_date"],
             outcome["minutes"], outcome["permit_minutes"], outcome["total_minutes"],
             ",".join(k for k, v in outcome["flags"].items() if v),
             outcome["error_count"], outcome["error_labels"],
             decision["hours"], 1 if decision["missing"] else 0))
        results.append({"employee_code": data["employee_code"],
                        "employee_name": data["employee_name"], **outcome})
    conn.commit()
    _progress("مراجعة", len(rows), len(rows))
    return results


@bp.route("/statement")
def index():
    conn = _connect()
    batches = conn.execute(
        "SELECT b.*, (SELECT COUNT(*) FROM daily_results r WHERE r.batch_id=b.id) results,"
        " (SELECT COUNT(*) FROM daily_results r WHERE r.batch_id=b.id AND r.error_count>0) with_errors"
        " FROM daily_batches b ORDER BY b.id DESC").fetchall()
    conn.close()
    return render_template("statement.html", batches=batches, today=date.today().isoformat())


def _progress(label, done, total):
    """عدّاد تقدم في الشباك الأسود — المستخدم يشوف إن البرنامج شغال مش واقف."""
    if total and (done == total or done % 1000 == 0):
        print("[%s] %d/%d صف" % (label, done, total), flush=True)


def store_daily_batch(conn, path, filename, title="", period="", user=""):
    """يقرأ ملف البيان اليومي ويخزّنه كدفعة ويحسبها. يرجّع (batch_id أو None، الصفوف، المجهولة)."""
    rows, unknown = parse_statement(path)
    if not rows:
        return None, rows, unknown
    cur = conn.execute(
        "INSERT INTO daily_batches(title, period, source_name, rows_count, created_at, created_by)"
        " VALUES(?,?,?,?,?,?)",
        (title or ("بيان " + date.today().isoformat()), period, filename, len(rows), db.now(),
         user))
    batch_id = cur.lastrowid
    # الاسم يتكمّل من ملف الموظفين لو الملف المستورد ناقصه (نفس رقم الأداء)
    names = empnames.name_index(conn)
    sql = ("INSERT INTO daily_rows(batch_id, row_no, employee_code, employee_name, variable,"
           " permits, distance, overtime, overtime_days, nursing_hours, special_hours, penalties,"
           " approved_in, approved_out,"
           " fp_in, fp_out, submitted_var, approval, note)"
           " VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)")
    # الإدخال في دفعات (executemany) بدل أمر لكل صف — أسرع بكتير مع ٢٦ ألف صف
    print("[البيان] بدء كتابة %d صف" % len(rows), flush=True)
    chunk = []
    for index, record in enumerate(rows, 1):
        record["employee_name"] = empnames.resolve(names, record.get("employee_code"),
                                                   record.get("employee_name"))
        chunk.append((batch_id, record.get("row_no"), record.get("employee_code", ""),
                      record.get("employee_name", ""),
                      record.get("variable", ""), record.get("permits", 0),
                      record.get("distance", 0), record.get("overtime", 0),
                      record.get("overtime_days", 0), record.get("nursing_hours", 0),
                      record.get("special_hours", 0), record.get("penalties", 0),
                      record.get("approved_in", ""), record.get("approved_out", ""),
                      record.get("fp_in", ""), record.get("fp_out", ""),
                      record.get("submitted_var", ""), record.get("approval", ""),
                      record.get("note", "")))
        if len(chunk) >= 2000:
            conn.executemany(sql, chunk)
            chunk = []
            _progress("كتابة", index, len(rows))
    if chunk:
        conn.executemany(sql, chunk)
    _progress("كتابة", len(rows), len(rows))
    conn.commit()
    compute_batch(conn, batch_id)
    db.audit(conn, user, "import", "daily_batches", batch_id,
             "rows=%d unknown=%s" % (len(rows), ",".join(unknown)))
    return batch_id, rows, unknown


def _approved_for_period(conn, period):
    """البيان المعتمد لنفس الفترة — الاستيراد الجديد بيوقّف لحد إلغاء اعتماده."""
    period = (period or "").strip()
    if not period:
        return None
    return conn.execute("SELECT * FROM daily_batches WHERE approved=1 AND TRIM(COALESCE(period,''))=?"
                        " ORDER BY id DESC LIMIT 1", (period,)).fetchone()


@bp.route("/statement/import", methods=["POST"])
@imports_guard.import_guard
def import_batch():
    upload = request.files.get("file")
    if not upload or not upload.filename:
        flash("اختر ملف البيان اليومي (xlsx) أولًا", "error")
        return redirect(url_for("statement.index"))
    token = uuid.uuid4().hex
    folder = os.path.join(db.DATA_DIR, "imports")
    os.makedirs(folder, exist_ok=True)
    path = os.path.join(folder, "statement_" + token + ".xlsx")
    upload.save(path)
    conn = _connect()
    blocked = _approved_for_period(conn, request.form.get("period") or "")
    if blocked is not None:
        conn.close()
        try:
            os.remove(path)
        except OSError:
            pass
        flash("فيه بيان معتمد لنفس الفترة (%s) — الغِ الاعتماد الأول قبل ما تستورد بيان جديد."
              % blocked["period"], "error")
        return redirect(url_for("statement.batch", batch_id=blocked["id"]))
    def _store():
        # الكتابة بتتعاد لوحدها لو القاعدة كانت مقفولة لحظة (نسخة تانية بتكتب)
        return store_daily_batch(
            conn, path, upload.filename, request.form.get("title") or "",
            request.form.get("period") or "", session["user"]["username"])
    try:
        batch_id, rows, unknown = db.retry_on_lock(_store)
    except Exception as error:                 # noqa: BLE001
        conn.close()
        if db.is_lock_error(error):
            flash(db.LOCK_MESSAGE, "error")
            return redirect(url_for("statement.index"))
        raise
    if not batch_id:
        conn.close()
        flash("لم يتم العثور على صفوف. تأكد من عناوين الأعمدة (رقم_اداء، المتغير، دخول_معتمد ...).", "error")
        return redirect(url_for("statement.index"))
    conn.commit()
    conn.close()
    return redirect(url_for("statement.batch", batch_id=batch_id))


@bp.route("/statement/review-two", methods=["POST"])
@imports_guard.import_guard
def review_two():
    """«مراجعة البيان اليومي»: البيان اليومي والتفريغي في رفعة واحدة.

    الملفان بيتقرأوا ويتخزنوا (كل واحد في مكانه المعتاد)، وبعدها المراجعة بتشتغل
    عليهم مع بعض على شاشة البيان نفسه.
    """
    daily = request.files.get("daily_file")
    tafreegh_file = request.files.get("tafreegh_file")
    work_month = (request.values.get("work_month") or "").strip()
    if not (daily and daily.filename and tafreegh_file and tafreegh_file.filename):
        flash("اختار الملفين: البيان اليومي والتفريغي", "error")
        return redirect(url_for("statement.index"))
    days = tafreegh.month_days(work_month)
    if not days:
        flash("حدد شهر التفريغي (سنة وشهر) — ملف التفريغي مافيهوش تاريخ", "error")
        return redirect(url_for("statement.index"))
    folder = os.path.join(db.DATA_DIR, "imports")
    os.makedirs(folder, exist_ok=True)
    token = uuid.uuid4().hex
    daily_path = os.path.join(folder, "statement_" + token + ".xlsx")
    tafreegh_path = os.path.join(folder, "tafreegh_" + token + ".xlsx")
    daily.save(daily_path)
    tafreegh_file.save(tafreegh_path)
    conn = _connect()
    blocked = _approved_for_period(conn, work_month)
    if blocked is not None:
        conn.close()
        for path in (daily_path, tafreegh_path):
            try:
                os.remove(path)
            except OSError:
                pass
        flash("فيه بيان معتمد لشهر %s — الغِ الاعتماد الأول قبل ما تستورد بيان جديد."
              % work_month, "error")
        return redirect(url_for("statement.batch", batch_id=blocked["id"]))
    batch_id, rows, unknown = store_daily_batch(
        conn, daily_path, daily.filename, request.form.get("title") or "", work_month,
        session["user"]["username"])
    if not batch_id:
        conn.close()
        flash("ملف البيان اليومي: مفيش صفوف. اتأكد من عناوين الأعمدة (رقم_اداء، المتغير، دخول_معتمد ...).",
              "error")
        return redirect(url_for("statement.index"))
    blocks, problems, layout = tafreegh.parse_workbook_full(tafreegh_path)
    if not blocks and problems and problems[0].get("fatal"):
        conn.close()
        for path in (daily_path, tafreegh_path):
            try:
                os.remove(path)
            except OSError:
                pass
        flash("ملف التفريغي: " + problems[0]["reason"], "error")
        return redirect(url_for("statement.index"))
    analysis = tafreegh.analyse(blocks, problems)
    info = tafreegh.store(conn, work_month, analysis, problems, db.now(),
                          {"file_name": tafreegh_file.filename,
                           "imported_by": session["user"]["username"]})
    db.audit(conn, session["user"]["username"], "import", "tafreegh_rows", work_month,
             "review-two import=%s rows=%d codes=%d employees=%d held=%d"
             % (info["import_id"], info["rows"], info.get("codes", 0),
                info["employees"], info["held"]))
    conn.commit()
    conn.close()
    for path in (daily_path, tafreegh_path):
        try:
            os.remove(path)
        except OSError:
            pass
    flash("اتقرأ الملفان: البيان %d صفًا، والتفريغي %d قيمة و%d كود يوم لـ%d موظف"
          " (شهر %s). المراجعة تحت عليهم مع بعض."
          % (len(rows), info["rows"], info.get("codes", 0), info["employees"], work_month), "ok")
    return redirect(url_for("statement.batch", batch_id=batch_id))


@bp.route("/statement/<int:batch_id>")
def batch(batch_id):
    conn = _connect()
    info = conn.execute("SELECT * FROM daily_batches WHERE id=?", (batch_id,)).fetchone()
    if info is None:
        conn.close()
        flash("البيان غير موجود", "error")
        return redirect(url_for("statement.index"))
    only_errors = request.args.get("only_errors") == "1"
    code = (request.args.get("code") or "").strip()
    sql = "SELECT * FROM daily_results WHERE batch_id=?"
    params = [batch_id]
    if only_errors:
        sql += " AND error_count>0"
    if code:
        sql += " AND (employee_code LIKE ? OR employee_name LIKE ?)"
        params += ["%" + code + "%"] * 2
    # ترقيم صفحات: ٢٦ ألف صف ما يتحمّلوش كلهم في صفحة واحدة
    try:
        page = max(int(request.args.get("page") or 1), 1)
    except ValueError:
        page = 1
    per_page = 100
    where = sql.replace("SELECT * FROM daily_results WHERE batch_id=?", "")
    total = conn.execute("SELECT COUNT(*) c FROM daily_results WHERE batch_id=?" + where,
                         params).fetchone()["c"]
    rows_sql = (
        "SELECT d.row_no, r.employee_code, r.employee_name, d.variable, d.permits, d.distance,"
        " d.overtime, d.nursing_hours, d.special_hours, d.penalties, d.approved_in,"
        " d.approved_out, d.fp_in, d.fp_out, d.submitted_var, d.approval, d.note,"
        " d.overtime_days, r.minutes, r.permit_minutes, r.error_count, r.error_labels"
        " FROM daily_results r LEFT JOIN daily_rows d ON d.id = r.row_id"
        " WHERE r.batch_id=?" + where.replace("error_count", "r.error_count")
        .replace("employee_code", "r.employee_code").replace("employee_name", "r.employee_name")
        + " ORDER BY COALESCE(d.row_no, 999999999), r.employee_code LIMIT ? OFFSET ?")
    results = [dict(r) for r in conn.execute(rows_sql, params + [per_page,
                                                                 (page - 1) * per_page]).fetchall()]
    pages = max((total + per_page - 1) // per_page, 1)
    all_results = [dict(r) for r in conn.execute(
        "SELECT * FROM daily_results WHERE batch_id=?", (batch_id,)).fetchall()]
    cfg = _cfg(conn)
    threshold = float(cfg.get("daily_month_threshold", 240) or 240)
    summary = statement.summarize(all_results, threshold)
    conn.close()
    tab = (request.args.get("tab") or "").strip()
    review = None
    if tab == "review":
        # المراجعة على التفريغي جوه شاشة البيان نفسه (نفس الأعمدة وقواعد استعلام2)
        import review_daily
        import views_review_daily
        conn = _connect()
        try:
            rows, stats = views_review_daily.build_rows(conn, batch_id)
            months = [row["work_month"] for row in conn.execute(
                "SELECT DISTINCT work_month FROM tafreegh_imports ORDER BY work_month DESC")]
        finally:
            conn.close()
        totals = {}
        for name in review_daily.COMPUTED_COLUMNS:
            if name in ("متغير_2",):
                continue
            totals[name] = sum(float(row.get(name) or 0) for row in rows)
        # الافتراضي في التبويب: الصفوف اللي فيها خطأ بس (قرار المستخدم ٢٠/١٢/٢٠٢٦)
        flagged = views_review_daily.error_rows(rows)
        show_all = request.args.get("all") == "1"
        review = {"rows": rows if show_all else flagged, "totals": totals,
                  "matched": stats["matched"], "total": len(rows),
                  "checked": len(rows), "errors": len(flagged), "show_all": show_all,
                  "months": months,
                  "base": review_daily.BASE_COLUMNS,
                  "computed": review_daily.COMPUTED_COLUMNS}
    return render_template("statement_batch.html", info=info, results=results, summary=summary,
                           page=page, pages=pages, total_rows=total,
                           only_errors=only_errors, code=code, threshold=threshold,
                           today=db.today_cairo(), tab=tab, review=review)


def latest_imports(conn, months=None):
    """آخر نسخة استيراد لكل شهر — الافتراضي اللي بيقرأه البيان اليومي والمقارنة."""
    sql = "SELECT work_month, MAX(id) AS import_id FROM tafreegh_imports"
    params = []
    if months:
        marks = ",".join("?" for _ in months)
        sql += " WHERE work_month IN (%s)" % marks
        params += list(months)
    sql += " GROUP BY work_month"
    return {row["work_month"]: row["import_id"] for row in conn.execute(sql, params)}


def _import_filter(conn, batch_id, import_id=None):
    """أرقام النسخ اللي تتقرأ: نسخة مختارة، أو آخر نسخة لكل شهر في البيان."""
    if import_id:
        return [int(import_id)]
    months = [row["work_month"] for row in conn.execute(
        "SELECT DISTINCT substr(work_date,1,7) AS work_month FROM daily_results"
        " WHERE batch_id=?", (batch_id,))]
    return list(latest_imports(conn, months).values())


def _detail_map(conn, batch_id, import_id=None):
    """قيم التفريغي لكل (موظف، يوم) من النسخة المطلوبة من variable_map."""
    import_ids = _import_filter(conn, batch_id, import_id)
    if not import_ids:
        # مفيش نسخ محفوظة خالص: نقرأ البيانات القديمة (import_id فاضي)
        rows = conn.execute(
            "SELECT v.employee_code, v.work_date, v.kind, v.value FROM variable_map v"
            " JOIN daily_results r ON r.employee_code = v.employee_code"
            " AND r.work_date = v.work_date"
            " WHERE r.batch_id=? AND v.import_id IS NULL", (batch_id,)).fetchall()
        detail = {}
        for row in rows:
            key = (str(row["employee_code"]).strip(), str(row["work_date"])[:10])
            detail.setdefault(key, {})[row["kind"]] = row["value"]
        return detail
    marks = ",".join("?" for _ in import_ids)
    rows = conn.execute(
        "SELECT v.employee_code, v.work_date, v.kind, v.value FROM variable_map v"
        " JOIN daily_results r ON r.employee_code = v.employee_code AND r.work_date = v.work_date"
        " WHERE r.batch_id=? AND v.import_id IN (%s)" % marks,
        [batch_id] + import_ids).fetchall()
    if not rows:
        # بيانات قديمة اتخزنت قبل نظام النسخ: مالهاش import_id، وبتتقرا لو مفيش نسخة أحدث
        rows = conn.execute(
            "SELECT v.employee_code, v.work_date, v.kind, v.value FROM variable_map v"
            " JOIN daily_results r ON r.employee_code = v.employee_code"
            " AND r.work_date = v.work_date"
            " WHERE r.batch_id=? AND v.import_id IS NULL", (batch_id,)).fetchall()
    detail = {}
    for row in rows:
        key = (str(row["employee_code"]).strip(), str(row["work_date"])[:10])
        detail.setdefault(key, {})[row["kind"]] = row["value"]
    return detail


@bp.route("/statement/tafreegh", methods=["GET", "POST"])
@imports_guard.import_guard
def tafreegh_import():
    """استيراد ملف التفريغي: صف لكل موظف وأربعة بنود تحته، ورقم الأداء ينزل على البنود.

    الشهر بيتحدد في الشاشة لأن الملف مافيهوش تاريخ، وكل قيمة بتتخزن بتاريخ يومها.
    """
    preview = None
    work_month = (request.values.get("work_month") or "").strip()
    if request.method == "POST":
        upload = request.files.get("file")
        if not upload or not upload.filename:
            flash("اختر ملف التفريغي (xlsx) أولًا", "error")
            return redirect(url_for("statement.tafreegh_import", work_month=work_month))
        days = tafreegh.month_days(work_month)
        if not days:
            flash("حدد الشهر اللي بيغطيه الملف (سنة وشهر) — الملف مافيهوش تاريخ", "error")
            return redirect(url_for("statement.tafreegh_import", work_month=work_month))
        token = uuid.uuid4().hex
        folder = os.path.join(db.DATA_DIR, "imports")
        os.makedirs(folder, exist_ok=True)
        path = os.path.join(folder, "tafreegh_" + token + ".xlsx")
        upload.save(path)
        blocks, problems, layout = tafreegh.parse_workbook_full(path)
        if not blocks and problems and problems[0].get("fatal"):
            try:
                os.remove(path)
            except OSError:
                pass
            flash(problems[0]["reason"], "error")
            return redirect(url_for("statement.tafreegh_import", work_month=work_month))
        analysis = tafreegh.analyse(blocks, problems)
        # قيم في أيام مش موجودة في الشهر المختار: تتقال ومتتخزنش
        outside = {}
        for employee in analysis["employees"]:
            for item in employee["items"]:
                for day, value in item["values"].items():
                    if tafreegh.month_date(work_month, day) is None:
                        outside.setdefault(day, 0)
                        outside[day] += 1
        if request.form.get("confirm") == "1":
            conn = _connect()
            info = tafreegh.store(conn, work_month, analysis, problems, db.now(),
                                  {"file_name": upload.filename,
                                   "imported_by": session["user"]["username"]})
            db.audit(conn, session["user"]["username"], "import", "tafreegh_rows", work_month,
                     "import=%s rows=%d codes=%d employees=%d held=%d problems=%d"
                     % (info["import_id"], info["rows"], info.get("codes", 0),
                        info["employees"], info["held"], info["problems"]))
            conn.commit()
            conn.close()
            try:
                os.remove(path)
            except OSError:
                pass
            flash("تم حفظ استيراد تفريغي %s كنسخة رقم %d: %d قيمة و%d كود يوم لـ %d موظفًا،"
                  " والموقوف للمراجعة %d. النسخ القديمة زي ما هي."
                  % (work_month, info["import_id"], info["rows"], info.get("codes", 0),
                     info["employees"], info["held"]), "ok")
            return redirect(url_for("statement.tafreegh_versions"))
        duplicates = [(employee, tafreegh.duplicate_differences(employee))
                      for employee in analysis["duplicates"]]
        preview = {"analysis": analysis, "problems": problems, "outside": outside,
                   "days_in_month": days, "duplicates": duplicates, "layout": layout,
                   "month_days": tafreegh.month_days(work_month)}
        try:
            os.remove(path)
        except OSError:
            pass
    conn = _connect()
    stored = conn.execute(
        "SELECT id, work_month, file_name, rows, employees, held, problems, imported_at"
        " FROM tafreegh_imports ORDER BY id DESC LIMIT 12").fetchall()
    conn.close()
    return render_template("tafreegh.html", preview=preview, work_month=work_month,
                           stored=stored)


@bp.route("/statement/tafreegh/versions")
def tafreegh_versions():
    """كل نسخ التفريغي المحفوظة: الشهر، وقت الاستيراد، عدد الصفوف، والبحث."""
    q = (request.args.get("q") or "").strip()
    conn = _connect()
    sql = ("SELECT i.*, (SELECT COUNT(DISTINCT employee_code) FROM tafreegh_rows r"
           " WHERE r.import_id=i.id) AS employees_count FROM tafreegh_imports i")
    params = []
    if q:
        sql += " WHERE i.work_month LIKE ? OR i.file_name LIKE ? OR i.imported_by LIKE ?"
        params += ["%" + q + "%"] * 3
    rows = conn.execute(sql + " ORDER BY i.id DESC", params).fetchall()
    months = conn.execute("SELECT DISTINCT work_month FROM tafreegh_imports"
                          " ORDER BY work_month DESC").fetchall()
    conn.close()
    return render_template("tafreegh_versions.html", rows=rows, q=q,
                           months=[row["work_month"] for row in months])


@bp.route("/statement/tafreegh/versions/<int:import_id>")
def tafreegh_version_detail(import_id):
    """تفصيل نسخة واحدة: بنودها لكل موظف، ومين موقوف وليه."""
    conn = _connect()
    info = conn.execute("SELECT * FROM tafreegh_imports WHERE id=?", (import_id,)).fetchone()
    if info is None:
        conn.close()
        flash("نسخة التفريغي غير موجودة", "error")
        return redirect(url_for("statement.tafreegh_versions"))
    labels = tafreegh.COMPARE_LABELS
    totals = [{"kind": labels.get(row["kind"], row["kind"]), "c": row["c"], "s": row["s"]}
              for row in conn.execute(
                  "SELECT kind, COUNT(*) c, SUM(value) s FROM tafreegh_rows WHERE import_id=?"
                  " AND kind<>'code' GROUP BY kind ORDER BY kind", (import_id,))]
    codes = conn.execute(
        "SELECT COUNT(*) c, SUM(CASE WHEN status_code LIKE '%?%' OR status_code LIKE '%؟%'"
        " THEN 1 ELSE 0 END) unknown FROM tafreegh_rows WHERE import_id=? AND kind='code'",
        (import_id,)).fetchone()
    held = conn.execute(
        "SELECT DISTINCT employee_code, employee_name, hold_reason FROM tafreegh_rows"
        " WHERE import_id=? AND held=1 ORDER BY employee_code", (import_id,)).fetchall()
    employees = conn.execute(
        "SELECT COUNT(DISTINCT employee_code) c FROM tafreegh_rows WHERE import_id=?",
        (import_id,)).fetchone()["c"]
    others = conn.execute("SELECT id, work_month FROM tafreegh_imports WHERE id<>?"
                          " ORDER BY id DESC LIMIT 40", (import_id,)).fetchall()
    conn.close()
    return render_template("tafreegh_version_detail.html", info=info, totals=totals, held=held,
                           employees=employees, others=others, codes=codes)


@bp.route("/statement/tafreegh/compare")
def tafreegh_compare():
    """«طباعه الفرق»: نسختان من التفريغي، صف جديد وصف قديم لكل موظف، والفرق."""
    old_id = (request.args.get("old") or "").strip()
    new_id = (request.args.get("new") or "").strip()
    conn = _connect()
    versions = conn.execute("SELECT id, work_month, imported_at, rows FROM tafreegh_imports"
                            " ORDER BY id DESC").fetchall()
    rows = []
    totals = {"employees": 0, "changed": 0, "old_total": 0, "new_total": 0}
    old_info = new_info = None
    if old_id and new_id:
        old_info = conn.execute("SELECT * FROM tafreegh_imports WHERE id=?",
                                (old_id,)).fetchone()
        new_info = conn.execute("SELECT * FROM tafreegh_imports WHERE id=?",
                                (new_id,)).fetchone()
        if old_info and new_info:
            rows = tafreegh.compare_imports(conn, old_info["id"], new_info["id"])
            totals["employees"] = len({row["employee_code"] for row in rows})
            totals["changed"] = len({row["employee_code"] for row in rows
                                     if abs(row["difference"] or 0) > 0.001})
            totals["old_total"] = sum(row["old_total"] or 0 for row in rows)
            totals["new_total"] = sum(row["new_total"] or 0 for row in rows)
    conn.close()
    if request.args.get("fmt") == "xlsx" and old_info and new_info:
        from reports import xlsx_bytes
        conn2 = _connect()
        matrix = _tafreegh_code_matrix(conn2, old_info["id"], new_info["id"])
        conn2.close()
        headers = ["م", "رقم الأداء", "الاسم", "البند", "التعديل"] + [str(day) for day in range(1, 32)]
        data = []
        for index, row in enumerate(matrix, 1):
            for block in row["blocks"]:
                new_line = [index, row["employee_code"], row["name"], block["label"], "الجديد"]
                old_line = ["", row["employee_code"], row["name"], block["label"], "القديم"]
                for day in range(1, 32):
                    item = block["days"].get(day)
                    new_line.append((item["new"] or "") if item else "")
                    old_line.append((item["old"] or "") if item else "")
                data.append(new_line)
                data.append(old_line)
        buf = xlsx_bytes("طباعه الفرق — التفريغي", headers, data, sheet_name="فرق التفريغي",
                         subtitle="قديم %s ← جديد %s · %d موظف عليهم فرق"
                                  % (old_info["work_month"], new_info["work_month"],
                                     len(matrix)))
        return send_file(buf,
                         mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                         as_attachment=True, download_name="tafreegh-diff.xlsx")
    return render_template("tafreegh_compare.html", rows=rows, versions=versions,
                           old_id=old_id, new_id=new_id, totals=totals,
                           old_info=old_info, new_info=new_info)


def _holds_map(conn, batch_id, import_id=None):
    """الموظفون الموقوفون في التفريغي: {الكود: السبب} لصفوف البيان ده."""
    rows = conn.execute(
        "SELECT DISTINCT t.employee_code, t.hold_reason FROM tafreegh_rows t"
        " JOIN daily_results r ON r.employee_code = t.employee_code"
        " AND r.work_date = t.work_date"
        " WHERE r.batch_id=? AND t.held=1", (batch_id,)).fetchall()
    return {str(row["employee_code"]).strip(): row["hold_reason"] for row in rows}


def _tafreegh_employee_totals(rows):
    """لكل موظف: إجمالي القديم، إجمالي الجديد، والفرق — زي تقرير الأكسس «طباعه الفرق».

    تقرير الأكسس (الاستعلام «الفرق») بيجمع أعمدة الأيام ١..٣١ لكل موظف ويعرض:
    رقم الأداء · الاســــــــــم · فرق قديم · فرق جديد · الفرق.
    """
    totals = {}
    for row in rows:
        code = str(row["employee_code"]).strip()
        item = totals.setdefault(code, {"employee_code": code,
                                        "name": row["employee_name"] or "",
                                        "old": 0.0, "new": 0.0})
        item["old"] += float(row["old_value"] or 0)
        item["new"] += float(row["new_value"] or 0)
        if not item["name"] and row["employee_name"]:
            item["name"] = row["employee_name"]
    out = []
    for code in sorted(totals):
        item = totals[code]
        item["difference"] = item["new"] - item["old"]
        out.append(item)
    return out


def _tafreegh_code_matrix(conn, old_id, new_id):
    """أكواد الأيام لنسختين تفريغي: صفّان لكل موظف (جديد/قديم) في الأيام اللي اختلفت."""
    def load(import_id):
        out = {}
        for row in conn.execute(
                "SELECT employee_code, employee_name, day, status_code FROM tafreegh_rows"
                " WHERE import_id=? AND kind='code'", (import_id,)):
            code = str(row["employee_code"] or "").strip()
            if not code or row["day"] is None:
                continue
            item = out.setdefault(code, {"name": row["employee_name"] or "", "days": {}})
            if row["employee_name"]:
                item["name"] = row["employee_name"]
            value = (row["status_code"] or "").strip()
            if value:
                item["days"][int(row["day"])] = value
        return out

    old, new = load(old_id), load(new_id)
    out = []
    for code in sorted(set(old) | set(new)):
        old_days = old.get(code, {}).get("days", {})
        new_days = new.get(code, {}).get("days", {})
        changed = {}
        for day in sorted(set(old_days) | set(new_days)):
            before, after = old_days.get(day, ""), new_days.get(day, "")
            if before != after:
                changed[day] = {"day": day, "old": before, "new": after}
        if not changed:
            continue
        out.append({"employee_code": code,
                    "name": new.get(code, {}).get("name") or old.get(code, {}).get("name", ""),
                    "blocks": [{"label": "كود اليوم", "days": changed}]})
    return out


@bp.route("/statement/tafreegh/compare/print")
def tafreegh_compare_print():
    """نسخة طباعة من «طباعة الفرق» بين نسختين تفريغي — بنفس شكل تقرير الأكسس."""
    old_id = (request.args.get("old") or "").strip()
    new_id = (request.args.get("new") or "").strip()
    if not (old_id and new_id):
        flash("اختار النسختين الأول", "error")
        return redirect(url_for("statement.tafreegh_compare"))
    conn = _connect()
    old_info = conn.execute("SELECT * FROM tafreegh_imports WHERE id=?", (old_id,)).fetchone()
    new_info = conn.execute("SELECT * FROM tafreegh_imports WHERE id=?", (new_id,)).fetchone()
    matrix = _tafreegh_code_matrix(conn, old_info["id"], new_info["id"]) if (old_info and new_info) else []
    conn.close()
    if not (old_info and new_info):
        flash("النسخة غير موجودة", "error")
        return redirect(url_for("statement.tafreegh_compare"))
    return render_template("tafreegh_codes_print.html", rows=matrix,
                           totals={"employees": len(matrix),
                                   "days": sum(len(block["days"])
                                               for row in matrix for block in row["blocks"])},
                           month=new_info["work_month"],
                           old_name=old_info["file_name"] or old_info["work_month"],
                           new_name=new_info["file_name"] or new_info["work_month"],
                           token="",
                           export_xlsx=url_for("statement.tafreegh_compare", old=old_info["id"],
                                               new=new_info["id"], fmt="xlsx"))


@bp.route("/statement/<int:batch_id>/compare")
def compare(batch_id):
    """مقارنة البيان اليومي بالتفريغي: دقائق التأخير + التصاريح × 120."""
    conn = _connect()
    info = conn.execute("SELECT * FROM daily_batches WHERE id=?", (batch_id,)).fetchone()
    if info is None:
        conn.close()
        flash("البيان غير موجود", "error")
        return redirect(url_for("statement.index"))
    app_rows = [dict(r) for r in conn.execute(
        "SELECT * FROM daily_results WHERE batch_id=?", (batch_id,)).fetchall()]
    import_id = (request.args.get("tafreegh") or "").strip() or None
    detail = _detail_map(conn, batch_id, import_id)
    holds = _holds_map(conn, batch_id)
    versions = conn.execute(
        "SELECT id, work_month, imported_at, rows FROM tafreegh_imports ORDER BY id DESC").fetchall()
    conn.close()
    rows = statement.compare_with_detail(app_rows, detail, holds=holds)
    compared = [r for r in rows if r["has_detail"]]
    differences = [r for r in compared if round(r["difference"] or 0) != 0]
    totals = {
        "rows": len(rows),
        "compared": len(compared),
        "differences": len(differences),
        "missing_detail": len(rows) - len(compared),
        "held": len([r for r in rows if r["held_reason"]]),
        "app_total": sum(r["app_total"] for r in compared),
        "detail_total": sum(r["detail_total"] or 0 for r in compared),
    }
    return render_template("statement_compare.html", info=info, rows=rows, totals=totals,
                           versions=versions, import_id=import_id)


@bp.route("/statement/<int:batch_id>/compare/print")
def compare_print(batch_id):
    """نسخة طباعة من مقارنة البيان بالتفريغي — نفس شكل باقي المقارنات.

    هنا بنطبع كل الصفوف اللي اتقارنت (مش الفروق بس) لأن الشاشة دي مطابقة إجماليات،
    وعمود «الفرق» بيبيّن الفرق في كل صف.
    """
    conn = _connect()
    info = conn.execute("SELECT * FROM daily_batches WHERE id=?", (batch_id,)).fetchone()
    if info is None:
        conn.close()
        flash("البيان غير موجود", "error")
        return redirect(url_for("statement.index"))
    app_rows = [dict(r) for r in conn.execute(
        "SELECT * FROM daily_results WHERE batch_id=?", (batch_id,)).fetchall()]
    import_id = (request.args.get("tafreegh") or "").strip() or None
    detail = _detail_map(conn, batch_id, import_id)
    holds = _holds_map(conn, batch_id)
    conn.close()
    rows = statement.compare_with_detail(app_rows, detail, holds=holds)
    compared = [r for r in rows if r["has_detail"]]
    # الفروق بس (طلب المستخدم ٢١/١٢): الصف المطابق ما بيتطبعش.
    different = [r for r in compared if round(r["difference"] or 0) != 0]
    flat = [[r["employee_code"], r["employee_name"], r["work_date"],
             round(r["app_total"] or 0), round(r["detail_total"] or 0),
             "%+d" % round(r["difference"] or 0),
             r["held_reason"] or "فرق"]
            for r in different]
    return render_template("print_report.html", title="مقارنة البيان اليومي بالتفريغي",
                           headers=["رقم الأداء", "الاسم", "التاريخ", "البيان", "التفريغي",
                                    "الفرق", "الحالة"],
                           rows=flat, ltr_columns=(1, 3, 4, 5, 6),
                           subtitle=[info["work_month"] if "work_month" in info.keys() else "",
                                     "%d فرق (من %d صف اتقارن) — الفروق بس"
                                     % (len(flat), len(compared))],
                           exports=[{"label": "Excel",
                                     "url": url_for("statement.compare_xlsx",
                                                    batch_id=batch_id, tafreegh=import_id or "")}],
                           back_url=url_for("statement.compare", batch_id=batch_id,
                                            tafreegh=import_id or ""),
                           empty_text="مفيش صفوف اتقارنت — اربط نسخة تفريغي الأول.")


@bp.route("/statement/<int:batch_id>/compare.xlsx")
def compare_xlsx(batch_id):
    conn = _connect()
    info = conn.execute("SELECT * FROM daily_batches WHERE id=?", (batch_id,)).fetchone()
    app_rows = [dict(r) for r in conn.execute(
        "SELECT * FROM daily_results WHERE batch_id=?", (batch_id,)).fetchall()]
    import_id = (request.args.get("tafreegh") or "").strip() or None
    detail = _detail_map(conn, batch_id, import_id)
    holds = _holds_map(conn, batch_id)
    versions = conn.execute(
        "SELECT id, work_month, imported_at, rows FROM tafreegh_imports ORDER BY id DESC").fetchall()
    conn.close()
    rows = statement.compare_with_detail(app_rows, detail, holds=holds)
    # الملف بيروح للفروق بس (طلب المستخدم ٢١/١٢) — الشاشة لسه فيها كل الصفوف.
    all_compared = len([r for r in rows if r["has_detail"]])
    rows = [r for r in rows if r["has_detail"] and round(r["difference"] or 0) != 0]
    import review_daily
    headers = ["رقم الأداء", "الاسم", "التاريخ", "دقائق البيان", "تصاريح البيان (دقائق)",
               "إجمالي البيان", "دقائق التفريغي", "تصاريح التفريغي", "إجمالي التفريغي",
               "الفرق", "الحالة"]
    # أعمدة الشاشة نفسها (المتغير، المسافة، الاضافي، ساعات الراحة، دخول/خروج معتمد،
    # الاجراءات، بصمات، حضور، انصراف، الموافقة…) عشان يراجع الأخطاء من الملف مباشرة.
    skip = {"employee_code", "employee_name"}
    screen_columns = [(key, label) for key, label in review_daily.BASE_COLUMNS
                      if key not in skip]
    headers += [label for _key, label in screen_columns]
    # بنود التفريغي اللي موجودة فعلًا في البيانات (أي بند جديد يظهر لوحده)
    detail_labels = {"minutes": "دقائق التفريغي (بند)", "permits": "تصاريح التفريغي (بند)",
                     "overtime": "اضافي التفريغي", "missions": "ماموريات التفريغي"}
    seen = []
    for kinds in detail.values():
        for kind in kinds:
            if kind not in seen:
                seen.append(kind)
    seen.sort(key=lambda kind: (kind not in detail_labels, kind))
    headers += [detail_labels.get(kind, kind) for kind in seen]
    data = []
    for row in rows:
        detail_row = detail.get((row["employee_code"], row["work_date"])) or {}
        line = [row["employee_code"], row["employee_name"], row["work_date"],
                row["app_minutes"], row["app_permits_minutes"], row["app_total"],
                "" if row["detail_minutes"] is None else row["detail_minutes"],
                "" if row["detail_permits"] is None else row["detail_permits"],
                "" if row["detail_total"] is None else row["detail_total"],
                "" if row["difference"] is None else round(row["difference"], 1),
                "مطابق" if row["has_detail"] and round(row["difference"] or 0) == 0
                else ("فرق" if row["has_detail"]
                      else ("موقوف للمراجعة: " + (row["held_reason"] or "")
                            if row["held_reason"] else "لا يوجد تفريغي"))]
        source = next((item for item in app_rows
                       if str(item.get("employee_code") or "").strip() == row["employee_code"]
                       and str(item.get("work_date") or "")[:10] == row["work_date"]), {})
        line += [source.get(key, "") for key, _label in screen_columns]
        line += [detail_row.get(kind, "") for kind in seen]
        data.append(line)
    buf = xlsx_bytes("مقارنة البيان بالتفريغي — %s" % (info["title"] if info else ""), headers,
                     data, sheet_name="المقارنة",
                     subtitle="%d فرق (من %d صف اتقارن) — الفروق بس"
                              % (len(data), all_compared))
    return send_file(buf, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     as_attachment=True, download_name="compare-%d.xlsx" % batch_id)


def _approved(info):
    return bool(info is not None and info["approved"])


# ---------------------------------------------------------------------------
# أعمدة تقرير البيان اليومي زي تقرير «تقرير» في الأكسس: نفس الأعمدة ونفس الترتيب
# (من LvProp التقرير في الملف الأصلي: رقم_اداء، الاســــــــــم، المتغير، التصاريح،
#  المسافة، الاضافي، ساعات_الرضاعة، الجزاءات، دخول_معتمد، خروج_معتمد، دخول_بصمة،
#  خروج_بصمة، تقديم_موقف، الموافقة، المنطقة، الخطأ)
# ---------------------------------------------------------------------------
REPORT_COLUMNS = [
    ("employee_code", "رقم الأداء", "text"), ("employee_name", "الاسم", "text"),
    ("variable", "المتغير", "text"), ("permits", "التصاريح", "num"),
    ("distance", "المسافة", "num"), ("overtime", "الإضافي", "num"),
    ("nursing_hours", "ساعات الرضاعة", "num"), ("penalties", "الجزاءات", "num"),
    ("approved_in", "دخول معتمد", "date"), ("approved_out", "خروج معتمد", "date"),
    ("fp_in", "دخول بصمة", "text"), ("fp_out", "خروج بصمة", "text"),
    ("submitted_var", "تقديم موقف", "text"), ("approval", "الموافقة", "text"),
    ("region", "المنطقة", "text"), ("error_labels", "الخطأ", "text"),
]

# أعمدة البرنامج الزيادة على تقرير الأكسس — بتتطبع بعد أعمدة التقرير، مش بدلها
EXTRA_COLUMNS = [
    ("special_hours", "ساعات خاصة", "num"), ("note", "ملاحظات", "text"),
    ("overtime_days", "عدد أيام الإضافي", "num"),
]

def _batch_period(info):
    """سطر فترة البيان زي ما بيتطبع فوق عنوان التقرير."""
    period = (info["period"] if "period" in info.keys() else "") or ""
    if period:
        return "الفترة: %s" % period
    return ""


REPORT_SELECT = (
    "SELECT d.row_no, r.employee_code, r.employee_name, d.variable, d.permits, d.distance,"
    " d.overtime, d.nursing_hours, d.special_hours, d.penalties, d.approved_in,"
    " d.approved_out, d.fp_in, d.fp_out, d.submitted_var, d.approval, d.note,"
    " d.overtime_days, r.error_labels,"
    " COALESCE(e.region, '') AS region FROM daily_results r"
    " LEFT JOIN daily_rows d ON d.id = r.row_id"
    " LEFT JOIN employees e ON e.code = r.employee_code"
    " WHERE r.batch_id=?")


def _report_rows(conn, batch_id, code="", only_errors=False, extra=False):
    """صفوف تقرير البيان بنفس أعمدة الأكسس وترتيبها (+ أعمدة البرنامج لو extra)."""
    sql = REPORT_SELECT
    params = [batch_id]
    if only_errors:
        sql += " AND r.error_count>0"
    if code:
        sql += " AND (r.employee_code LIKE ? OR r.employee_name LIKE ?)"
        params += ["%" + code + "%"] * 2
    rows = [dict(r) for r in conn.execute(
        sql + " ORDER BY COALESCE(d.row_no, 999999999), r.employee_code", params).fetchall()]
    columns = REPORT_COLUMNS + (EXTRA_COLUMNS if extra else [])
    return rows, columns


def _report_cell(row, key, kind):
    value = row.get(key)
    if kind == "num":
        return "" if value in (None, "") else ("%g" % float(value))
    if kind == "date":
        return textnorm.display_date(value or "")
    return value if value is not None else ""


def _approval_line(info):
    """سطر الاعتماد اللي بيتطبع مع أي تصدير للبيان المعتمد."""
    if not _approved(info):
        return "غير معتمد"
    return "معتمد من %s بتاريخ %s" % (info["approved_by"] or "",
                                    textnorm.display_date(info["approved_at"] or ""))


@bp.route("/statement/<int:batch_id>/rows/print")
def print_rows(batch_id):
    """طباعة «تفصيل الصفوف» بأعمدة تقرير الأكسس وترتيبها (طلب المستخدم ٢١/١٢)."""
    conn = _connect()
    info = conn.execute("SELECT * FROM daily_batches WHERE id=?", (batch_id,)).fetchone()
    if info is None:
        conn.close()
        flash("البيان غير موجود", "error")
        return redirect(url_for("statement.index"))
    code = (request.args.get("code") or "").strip()
    only_errors = request.args.get("only_errors") == "1"
    rows, columns = _report_rows(conn, batch_id, code, only_errors=only_errors, extra=True)
    conn.close()
    return render_template(
        "statement_rows_print.html", info=info, columns=columns, rows=rows,
        cell=_report_cell, title="البيان اليومي", period=_batch_period(info),
        approval=_approval_line(info), code=code, only_errors=only_errors,
        back_url=url_for("statement.batch", batch_id=batch_id))


@bp.route("/statement/<int:batch_id>/rows.xlsx")
def export_rows(batch_id):
    """تصدير «تفصيل الصفوف»: نفس أعمدة الشاشة وترتيبها، الأخطاء بس، بالفلاتر الحالية."""
    conn = _connect()
    info = conn.execute("SELECT * FROM daily_batches WHERE id=?", (batch_id,)).fetchone()
    if info is None:
        conn.close()
        flash("البيان غير موجود", "error")
        return redirect(url_for("statement.index"))
    code = (request.args.get("code") or "").strip()
    rows, columns = _report_rows(conn, batch_id, code, only_errors=True, extra=True)
    conn.close()
    headers = [label for _key, label, _kind in columns]
    data = [[_report_cell(row, key, kind) for key, _label, kind in columns] for row in rows]
    buf = xlsx_bytes("البيان اليومي — %s" % (info["title"] or ""), headers, data,
                     sheet_name="البيان اليومي",
                     subtitle=" · ".join(x for x in (_batch_period(info), _approval_line(info)) if x))
    return send_file(buf,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     as_attachment=True, download_name="statement-rows-errors.xlsx")


@bp.route("/statement/<int:batch_id>/approve", methods=["POST"])
def approve(batch_id):
    """اعتماد البيان الشهري بتاريخه: مين اعتمد وتاريخ الاعتماد."""
    conn = _connect()
    info = conn.execute("SELECT * FROM daily_batches WHERE id=?", (batch_id,)).fetchone()
    if info is None:
        conn.close()
        flash("البيان غير موجود", "error")
        return redirect(url_for("statement.index"))
    if _approved(info):
        conn.close()
        flash("البيان معتمد بالفعل", "error")
        return redirect(url_for("statement.batch", batch_id=batch_id))
    approved_at = (textnorm.date_only(request.form.get("approved_at") or "")
                   or db.today_cairo())
    note = (request.form.get("approved_note") or "").strip()
    user = session["user"]["username"]
    conn.execute("UPDATE daily_batches SET approved=1, approved_by=?, approved_at=?,"
                 " approved_note=? WHERE id=?", (user, approved_at, note, batch_id))
    db.audit(conn, user, "approve", "daily_batches", batch_id,
             "approved_at=%s period=%s" % (approved_at, info["period"] or ""))
    conn.commit()
    conn.close()
    flash("تم اعتماد البيان بتاريخ %s" % textnorm.display_date(approved_at), "ok")
    return redirect(url_for("statement.batch", batch_id=batch_id))


@bp.route("/statement/<int:batch_id>/unapprove", methods=["POST"])
def unapprove(batch_id):
    conn = _connect()
    info = conn.execute("SELECT * FROM daily_batches WHERE id=?", (batch_id,)).fetchone()
    if info is None:
        conn.close()
        flash("البيان غير موجود", "error")
        return redirect(url_for("statement.index"))
    user = session["user"]["username"]
    conn.execute("UPDATE daily_batches SET approved=0, approved_by=NULL, approved_at=NULL,"
                 " approved_note=NULL WHERE id=?", (batch_id,))
    db.audit(conn, user, "unapprove", "daily_batches", batch_id,
             "was=%s" % (info["approved_at"] or ""))
    conn.commit()
    conn.close()
    flash("تم إلغاء اعتماد البيان", "ok")
    return redirect(url_for("statement.batch", batch_id=batch_id))


@bp.route("/statement/<int:batch_id>/recompute", methods=["POST"])
def recompute(batch_id):
    conn = _connect()
    info = conn.execute("SELECT * FROM daily_batches WHERE id=?", (batch_id,)).fetchone()
    if _approved(info):
        conn.close()
        flash("البيان معتمد — الغِ الاعتماد الأول قبل إعادة الحساب", "error")
        return redirect(url_for("statement.batch", batch_id=batch_id))
    compute_batch(conn, batch_id)
    db.audit(conn, session["user"]["username"], "recompute", "daily_batches", batch_id, "")
    conn.commit()
    conn.close()
    flash("تم إعادة الحساب بالإعدادات الحالية", "ok")
    return redirect(url_for("statement.batch", batch_id=batch_id))


@bp.route("/statement/<int:batch_id>/delete", methods=["POST"])
def delete_batch(batch_id):
    conn = _connect()
    info = conn.execute("SELECT * FROM daily_batches WHERE id=?", (batch_id,)).fetchone()
    if _approved(info):
        conn.close()
        flash("البيان معتمد — الغِ الاعتماد الأول قبل الحذف", "error")
        return redirect(url_for("statement.batch", batch_id=batch_id))
    import trash

    def _delete():
        # الحذف بيتعاد لوحده لو القاعدة كانت مقفولة لحظة (نسخة تانية بتكتب)
        trash.soft_delete(conn, "daily_batches", batch_id, session["user"]["username"])
        db.audit(conn, session["user"]["username"], "delete", "daily_batches", batch_id, "")
        conn.commit()

    try:
        db.retry_on_lock(_delete, db_path=current_app.config.get("DB_PATH"))
    except Exception as error:            # noqa: BLE001
        conn.close()
        if db.is_lock_error(error):
            flash(db.LOCK_MESSAGE, "error")
        else:
            flash("تعذّر حذف البيان: %s" % error, "error")
        return redirect(url_for("statement.index"))
    left = conn.execute("SELECT COUNT(*) c FROM daily_batches WHERE id=?",
                        (batch_id,)).fetchone()["c"]
    conn.close()
    if left:
        flash("البيان لسه موجود — الحذف ما تمّش. جرّب تاني، ولو المشكلة مستمرة افتح"
              " «حالة قاعدة البيانات» من الإعدادات.", "error")
    else:
        flash("اتحذف البيان وكل تفاصيله — بيرجع من «المحذوفات».", "ok")
    return redirect(url_for("statement.index"))


@bp.route("/statement/<int:batch_id>/export.xlsx")
def export_xlsx(batch_id):
    conn = _connect()
    info = conn.execute("SELECT * FROM daily_batches WHERE id=?", (batch_id,)).fetchone()
    rows = conn.execute("SELECT * FROM daily_results WHERE batch_id=? ORDER BY employee_code, work_date",
                        (batch_id,)).fetchall()
    conn.close()
    headers = ["رقم الأداء", "الاسم", "التاريخ", "الدقائق", "دقائق التصاريح", "الإجمالي",
               "عدد الأخطاء", "الأخطاء"]
    data = [[r["employee_code"], r["employee_name"], r["work_date"], r["minutes"],
             r["permit_minutes"], r["total_minutes"], r["error_count"], r["error_labels"]]
            for r in rows]
    buf = xlsx_bytes("مراجعة البيان اليومي — %s" % (info["title"] if info else ""), headers, data,
                     sheet_name="البيان اليومي", subtitle=_approval_line(info))
    return send_file(buf, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     as_attachment=True, download_name="statement-%d.xlsx" % batch_id)


@bp.route("/statement/<int:batch_id>/summary.xlsx")
def export_summary(batch_id):
    conn = _connect()
    info = conn.execute("SELECT * FROM daily_batches WHERE id=?", (batch_id,)).fetchone()
    results = [dict(r) for r in conn.execute(
        "SELECT * FROM daily_results WHERE batch_id=?", (batch_id,)).fetchall()]
    cfg = _cfg(conn)
    conn.close()
    summary = statement.summarize(results, float(cfg.get("daily_month_threshold", 240) or 240))
    headers = ["رقم الأداء", "الاسم", "عدد الأيام", "الدقائق", "دقائق التصاريح", "الإجمالي",
               "تجاوز الحد", "عدد الأخطاء"]
    data = [[s["employee_code"], s["employee_name"], s["days"], s["minutes"],
             s["permit_minutes"], s["total_minutes"], "نعم" if s["over_threshold"] else "لا",
             s["errors"]] for s in summary]
    buf = xlsx_bytes("ملخص البيان اليومي — %s" % (info["title"] if info else ""), headers, data,
                     sheet_name="ملخص", subtitle=_approval_line(info))
    return send_file(buf, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     as_attachment=True, download_name="statement-summary-%d.xlsx" % batch_id)


@bp.route("/statement/<int:batch_id>/summary.pdf")
def export_summary_pdf(batch_id):
    conn = _connect()
    info = conn.execute("SELECT * FROM daily_batches WHERE id=?", (batch_id,)).fetchone()
    results = [dict(r) for r in conn.execute(
        "SELECT * FROM daily_results WHERE batch_id=?", (batch_id,)).fetchall()]
    cfg = _cfg(conn)
    conn.close()
    summary = statement.summarize(results, float(cfg.get("daily_month_threshold", 240) or 240))
    headers = ["رقم الأداء", "الاسم", "الأيام", "الدقائق", "التصاريح", "الإجمالي", "تجاوز الحد", "الأخطاء"]
    data = [[s["employee_code"], s["employee_name"], s["days"], s["minutes"],
             s["permit_minutes"], s["total_minutes"], "نعم" if s["over_threshold"] else "لا",
             s["errors"]] for s in summary]
    buf = pdf_bytes("ملخص البيان اليومي — %s" % (info["title"] if info else ""), headers, data,
                    subtitle="ملخص جدولي — عدد الموظفين: %d · %s"
                             % (len(summary), _approval_line(info)))
    return send_file(buf, mimetype="application/pdf", as_attachment=True,
                     download_name="statement-summary-%d.pdf" % batch_id)
