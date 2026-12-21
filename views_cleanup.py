"""شاشة تنظيف قاعدة البيانات: معاينة قبل التنفيذ.

- أنواع المتغيرات: كل مرشح بيتعرض باسمه وعدد معاملاته ومرفقاته، ومعلّم/مش معلّم
  قبل التنفيذ. التحويل وسم `record_kind='variable'` بس — مفيش حذف.
- الأقسام: بتعرض عدد الصفوف المكررة والأسماء، والدمج بيحتفظ بأقل id.
"""
from flask import (Blueprint, current_app, flash, redirect, render_template, request,
                   session, url_for)

import cleanup
import db

bp = Blueprint("cleanup", __name__)


def _connect():
    return db.connect(current_app.config["DB_PATH"])


def _attachments(conn, code):
    code = (code or "").strip()
    if not code:
        return 0
    total = 0
    for table, column in (("archive_files", "employee_code"), ("files", "owner_id")):
        try:
            if column == "owner_id":
                total += conn.execute(
                    "SELECT COUNT(*) c FROM files WHERE owner_type='employee' AND owner_id IN"
                    " (SELECT id FROM employees WHERE TRIM(code)=?)", (code,)).fetchone()["c"]
            else:
                total += conn.execute(
                    "SELECT COUNT(*) c FROM archive_files WHERE TRIM(%s)=?" % column,
                    (code,)).fetchone()["c"]
        except Exception:               # noqa: BLE001 — الجدول ممكن يكون لسه مش موجود
            continue
    return total


@bp.route("/settings/cleanup")
def index():
    conn = _connect()
    data = cleanup.preview(conn)
    rows = []
    for item in data["candidates"]:
        row = item["row"]
        rows.append({"id": row["id"], "code": row["code"] or "", "name": row["name"],
                     "transactions": item["transactions"],
                     "attachments": _attachments(conn, row["code"])})
    groups = [{"label": group["label"], "count": len(group["ids"]),
               "names": group["names"]} for group in data["department_groups"]]
    groups.sort(key=lambda item: -item["count"])
    conn.close()
    return render_template("cleanup.html", rows=rows, groups=groups[:40],
                           group_total=len(data["department_groups"]),
                           duplicate_rows=data["duplicate_rows"],
                           departments=data["departments"],
                           employees=data["employees"],
                           variable_rows=data["variable_rows"])


@bp.route("/settings/cleanup/run", methods=["POST"])
def run():
    conn = _connect()
    before = cleanup.preview(conn)
    picked = [int(value) for value in request.form.getlist("employee_ids") if value.strip().isdigit()]
    changed = 0
    for emp_id in picked:
        row = conn.execute("SELECT name FROM employees WHERE id=?", (emp_id,)).fetchone()
        if row is None:
            continue
        conn.execute("UPDATE employees SET record_kind='variable' WHERE id=?", (emp_id,))
        db.audit(conn, session["user"]["username"], "record_kind", "employees", emp_id,
                 "variable")
        changed += 1
    merged = 0
    if request.form.get("dedupe_departments") == "1":
        _before, _after, merged = cleanup.dedupe_departments(conn)
        db.audit(conn, session["user"]["username"], "dedupe", "departments", 0,
                 "removed=%d" % merged)
    conn.commit()
    after = cleanup.preview(conn)
    conn.close()
    flash("تم: %d سجل بقى «نوع متغير» (الموظفين %d ← %d)، و%d صف قسم مكرر اتدمج "
          "(الأقسام %d ← %d)."
          % (changed, before["employees"], after["employees"], merged,
             before["departments"], after["departments"]), "ok")
    return redirect(url_for("cleanup.index"))
