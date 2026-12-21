"""الكشف التجميعي الشهري: استيراد، مقارنة بالبيان اليومي، تصدير."""
import os
import tempfile

from flask import (Blueprint, current_app, flash, redirect, render_template, request,
                   send_file, session, url_for)

import db
import monthly_agg
import textnorm

bp = Blueprint("monthly_agg", __name__)


def _connect():
    return db.connect(current_app.config["DB_PATH"])


def _imports(conn):
    return conn.execute("SELECT * FROM monthly_imports ORDER BY id DESC").fetchall()


@bp.route("/monthly-agg", methods=["GET", "POST"])
def index():
    conn = _connect()
    if request.method == "POST":
        upload = request.files.get("file")
        month = (request.form.get("work_month") or "").strip()
        if not upload or not upload.filename:
            flash("اختر ملف الكشف التجميعي أولًا", "error")
            conn.close()
            return redirect(url_for("monthly_agg.index"))
        if len(month) != 7 or month[4] != "-":
            flash("اكتب الشهر بصيغة YYYY-MM (مثال 2026-11)", "error")
            conn.close()
            return redirect(url_for("monthly_agg.index"))
        handle, path = tempfile.mkstemp(suffix=".xlsx")
        os.close(handle)
        upload.save(path)
        try:
            rows, unknown = monthly_agg.parse_workbook(path)
        finally:
            os.unlink(path)
        if not rows:
            flash("الملف مفيهوش صفوف بعمود «رقم اداء» — اتأكد إن العناوين في الصف الرابع",
                  "error")
            conn.close()
            return redirect(url_for("monthly_agg.index"))
        info = monthly_agg.store(conn, month, rows, db.now(),
                                 {"file_name": upload.filename,
                                  "imported_by": session["user"]["username"]})
        db.audit(conn, session["user"]["username"], "import", "monthly_agg",
                 info["import_id"], "rows=%d" % info["rows"])
        conn.commit()
        conn.close()
        note = (" — أعمدة مش معروفة اتسابت زي ما هي: " + "، ".join(unknown)) if unknown else ""
        flash("اتحفظ الكشف: %d صف في %d شيت لشهر %s%s"
              % (info["rows"], info["sheets"], textnorm.display_month(month), note), "ok")
        return redirect(url_for("monthly_agg.review", import_id=info["import_id"]))

    batches = conn.execute(
        "SELECT id, title, created_at FROM daily_batches ORDER BY id DESC LIMIT 50").fetchall()
    imports = _imports(conn)
    conn.close()
    return render_template("monthly_agg.html", imports=imports, batches=batches)


@bp.route("/monthly-agg/<int:import_id>")
def review(import_id):
    conn = _connect()
    info = conn.execute("SELECT * FROM monthly_imports WHERE id=?", (import_id,)).fetchone()
    if info is None:
        conn.close()
        flash("الكشف مش موجود", "error")
        return redirect(url_for("monthly_agg.index"))
    batch_id = request.args.get("batch") or ""
    batches = conn.execute(
        "SELECT id, title FROM daily_batches ORDER BY id DESC LIMIT 50").fetchall()
    if not batch_id and batches:
        batch_id = batches[0]["id"]
    rows, summary = [], None
    if batch_id:
        rows = monthly_agg.compare_with_statement(conn, import_id, int(batch_id))
        summary = {
            "count": len(rows),
            "match": sum(1 for row in rows if row["state"] == "مطابق"),
            "diff": sum(1 for row in rows if row["state"] == "فرق"),
            "agg_only": sum(1 for row in rows if row["state"] == "في التجميعي بس"),
            "app_only": sum(1 for row in rows if row["state"] == "في البيان بس"),
            "agg_total": round(sum(row["agg_total"] or 0 for row in rows), 1),
            "app_total": round(sum(row["app_total"] or 0 for row in rows), 1),
        }
    conn.close()
    return render_template("monthly_agg_review.html", info=info, rows=rows, summary=summary,
                           batches=batches, batch_id=batch_id)


@bp.route("/monthly-agg/<int:import_id>/export.xlsx")
def export(import_id):
    from reports import xlsx_bytes
    conn = _connect()
    batch_id = request.args.get("batch") or ""
    if not batch_id:
        conn.close()
        flash("اختار البيان اللي تقارن بيه", "error")
        return redirect(url_for("monthly_agg.review", import_id=import_id))
    rows = monthly_agg.compare_with_statement(conn, import_id, int(batch_id))
    info = conn.execute("SELECT * FROM monthly_imports WHERE id=?", (import_id,)).fetchone()
    conn.close()
    headers = ["رقم الأداء", "الاسم", "المنطقة", "إجمالي التجميعي", "إجمالي البيان",
               "الفرق", "الحالة"]
    data = [[row["code"], row["name"], row["region"], row["agg_total"], row["app_total"],
             "" if row["difference"] is None else row["difference"], row["state"]]
            for row in rows]
    data.append(["", "", "الإجماليات",
                 round(sum(row["agg_total"] or 0 for row in rows), 1),
                 round(sum(row["app_total"] or 0 for row in rows), 1), "", ""])
    buf = xlsx_bytes("مراجعة التجميعي — %s" % (info["file_name"] if info else ""), headers,
                     data, sheet_name="مراجعة التجميعي")
    return send_file(buf,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     as_attachment=True, download_name="monthly-%d.xlsx" % import_id)


@bp.route("/monthly-agg/<int:import_id>/differences.xlsx")
def differences(import_id):
    """تقرير الفروق بأعمدة differences_report (٢٩ عمود) — كل الموظفين."""
    from reports import xlsx_bytes
    conn = _connect()
    batch_id = request.args.get("batch") or ""
    if not batch_id:
        conn.close()
        flash("اختار البيان اللي تقارن بيه", "error")
        return redirect(url_for("monthly_agg.review", import_id=import_id))
    rows = monthly_agg.differences_rows(conn, import_id, int(batch_id))
    info = conn.execute("SELECT * FROM monthly_imports WHERE id=?", (import_id,)).fetchone()
    conn.close()
    headers = [label for _key, label in monthly_agg.DIFF_COLUMNS] + ["الحقول_فيها_اخطاء"]
    data = [[row.get(key, "") for key, _label in monthly_agg.DIFF_COLUMNS]
            + [row.get("الحقول_فيها_اخطاء", "")] for row in rows]
    note = ("تقرير الفروق — %s · ملاحظة: فروق «المشروبات» و«بدل_الوجبات» في صفوف معيّنة"
            " مصدرها بيانات المستخدم نفسه (مش حساب البرنامج)" % (info["file_name"] if info else ""))
    buf = xlsx_bytes(note, headers, data, sheet_name="الفروق")
    return send_file(buf,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     as_attachment=True, download_name="differences-%d.xlsx" % import_id)
