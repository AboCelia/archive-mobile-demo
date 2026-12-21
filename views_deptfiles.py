"""مرفقات نوع حالة في فترة: فولدر باسم نوع الحالة، وفولدر لكل موظف برقم أدائه.

- نوع الحالة هو عمود المعاملة نفسه (transactions.department = elqessm في ملفه)،
  والقيم تأتي من سجلاته الفعلية بعددها. القرارات ليس فيها عمود نوع حالة في ملفه،
  فالتصدير يغطي مرفقات المعاملات وحدها ويقول ذلك على الشاشة.
- الفترة تُحسب على تاريخ السجل: تاريخ المعاملة (from_date) افتراضيًا، أو تاريخ الرد،
  أو تاريخ الإدخال، أو تاريخ إضافة المرفق — يختارها المستخدم وتظهر على المعاينة.
- لا نقرأ أي ملف خارج مجلد المرفقات، والمفقود على القرص يُعدّ ولا يوقف التصدير.
"""
import io
import os
import re
import zipfile
from datetime import datetime

from flask import (Blueprint, current_app, flash, render_template, request,
                   send_file, session, url_for)

import db
import record_files

bp = Blueprint("deptfiles", __name__)

DATE_BASES = {
    "from_date": "تاريخ المعاملة/القرار (من تاريخ)",
    "date_answer": "تاريخ الرد",
    "created_at": "تاريخ الإدخال في البرنامج",
    "added_at": "تاريخ إضافة المرفق نفسه",
}

SAFE = re.compile(r'[\\/:*?"<>|\x00-\x1f]')


def _safe_name(name, fallback):
    cleaned = SAFE.sub("-", (name or "").strip()).strip(". ")
    return cleaned or fallback


def _inside(root, path):
    real = os.path.realpath(path)
    return real.startswith(root + os.sep)


BLANK_CASE = "__blank__"


def _case_types(conn):
    """أنواع الحالات الموجودة فعلًا في سجلاته، بعدد سجلات كل نوع."""
    rows = conn.execute(
        "SELECT department AS name, COUNT(*) c FROM transactions"
        " WHERE department IS NOT NULL AND TRIM(department) <> ''"
        " GROUP BY department ORDER BY c DESC, department").fetchall()
    cases = [{"name": row["name"], "count": row["c"]} for row in rows]
    blank = conn.execute("SELECT COUNT(*) c FROM transactions"
                         " WHERE department IS NULL OR TRIM(department) = ''").fetchone()["c"]
    return cases, blank


def _period_clause(basis, start, end, alias=""):
    column = ("%s.%s" % (alias, basis)) if alias else basis
    clauses, params = [], []
    if start:
        clauses.append("COALESCE(NULLIF(%s,''), '') >= ?" % column)
        params.append(start)
    if end:
        clauses.append("COALESCE(NULLIF(%s,''), '') <= ?" % column)
        params.append(end)
    return clauses, params


def build_plan(conn, case_type, start, end, basis="from_date"):
    """مرفقات سجلات نوع حالة واحد داخل الفترة، مجمّعة لكل موظف."""
    if basis not in DATE_BASES:
        basis = "from_date"
    root = os.path.realpath(db.attachments_root(conn))
    column = "created_at" if basis == "added_at" else basis
    sql = "SELECT * FROM transactions WHERE "
    params = []
    if case_type == BLANK_CASE:
        sql += "(department IS NULL OR TRIM(department) = '')"
    else:
        sql += "department = ?"
        params.append(case_type)
    if start:
        sql += " AND COALESCE(NULLIF(%s,''),'') >= ?" % column
        params.append(start)
    if end:
        sql += " AND COALESCE(NULLIF(%s,''),'') <= ?" % column
        params.append(end)
    records = conn.execute(sql, params).fetchall()

    plan = {"case_type": case_type, "basis": basis, "start": start, "end": end,
            "employees": [], "files": 0, "bytes": 0, "missing": 0,
            "records_without_file": 0, "records": len(records)}
    by_code = {}
    for record in records:
        code = (record["code"] or "").strip()
        bucket = by_code.setdefault(code, {"code": code, "name": record["name"] or "",
                                           "files": [], "missing": 0})
        files = conn.execute(
            "SELECT id, original_name, stored_name, rel_path, added_at AS d FROM files"
            " WHERE owner_type='transaction' AND owner_id=?", (record["id"],)).fetchall()
        if not files:
            plan["records_without_file"] += 1
        for item in files:
            entry = dict(item)
            path = record_files.resolve(entry, db.attachments_root(conn))
            if entry["stored_name"] and os.path.isfile(path) and _inside(root, path):
                entry["path"] = path
                entry["size"] = os.path.getsize(path)
                plan["files"] += 1
                plan["bytes"] += entry["size"]
            else:
                entry["path"] = None
                entry["size"] = 0
                bucket["missing"] += 1
                plan["missing"] += 1
            bucket["files"].append(entry)
    plan["employees"] = [bucket for bucket in by_code.values() if bucket["files"]]
    plan["employees"].sort(key=lambda b: b["code"])
    plan["employees_without_files"] = len(by_code) - len(plan["employees"])
    return plan


def _folder_entries(plan):
    """يجهّز (اسم داخل الملف المضغوط، المسار على القرص) مع منع تكرار الأسماء."""
    root_name = _safe_name(plan["case_type"] if plan["case_type"] != BLANK_CASE
                           else "بدون-نوع-حالة", "نوع-حالة")
    entries = []
    for employee in plan["employees"]:
        code = _safe_name(employee["code"], "بدون-رقم")
        used = {}
        for item in employee["files"]:
            if not item["path"]:
                continue
            original = _safe_name(item["original_name"], os.path.basename(item["path"]))
            stem, ext = os.path.splitext(original)
            count = used.get(original.lower(), 0) + 1
            used[original.lower()] = count
            if count > 1:
                original = "%s-%d%s" % (stem, count, ext)
            entries.append(("%s/%s/%s" % (root_name, code, original), item["path"]))
    return root_name, entries


def _human(size):
    for unit in ("بايت", "كيلوبايت", "ميجابايت", "جيجابايت"):
        if size < 1024 or unit == "جيجابايت":
            return "%.1f %s" % (size, unit) if unit != "بايت" else "%d بايت" % size
        size /= 1024.0
    return "%d" % size


def _connect():
    return db.connect(current_app.config["DB_PATH"])


@bp.route("/reports/department-files", methods=["GET", "POST"])
def page():
    conn = _connect()
    cases, blank_records = _case_types(conn)
    case_type = (request.values.get("case_type") or "").strip()
    start = (request.values.get("start") or "").strip()
    end = (request.values.get("end") or "").strip()
    basis = (request.values.get("basis") or "from_date").strip()
    plan = None
    if request.method == "POST":
        if not case_type:
            flash("اختر نوع الحالة أولًا", "error")
        else:
            plan = build_plan(conn, case_type, start, end, basis)
            plan["size_text"] = _human(plan["bytes"])
    conn.close()
    return render_template("deptfiles.html", cases=cases, blank_records=blank_records,
                           case_type=case_type, start=start, end=end, basis=basis,
                           bases=DATE_BASES, plan=plan, blank_case=BLANK_CASE)


@bp.route("/reports/department-files.zip", methods=["POST"])
def download():
    case_type = (request.form.get("case_type") or "").strip()
    start = (request.form.get("start") or "").strip()
    end = (request.form.get("end") or "").strip()
    basis = (request.form.get("basis") or "from_date").strip()
    if not case_type:
        flash("اختر نوع الحالة أولًا", "error")
        return page()
    conn = _connect()
    plan = build_plan(conn, case_type, start, end, basis)
    conn.close()
    root_name, entries = _folder_entries(plan)
    if not entries:
        flash("مفيش مرفقات في الفترة دي لنوع الحالة ده.", "error")
        return page()

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as archive:
        for name, path in entries:
            archive.write(path, name)
        summary = ("نوع الحالة: %s\nالفترة: %s إلى %s\nأساس التاريخ: %s\nعدد الموظفين: %d\n"
                   "عدد الملفات: %d\nمفقود على القرص: %d\nتاريخ التصدير: %s\n"
                   % (plan["case_type"] if plan["case_type"] != BLANK_CASE else "بدون نوع حالة",
                      start or "البداية", end or "النهاية",
                      DATE_BASES.get(basis, basis), len(plan["employees"]), len(entries),
                      plan["missing"], datetime.now().strftime("%Y-%m-%d %H:%M")))
        archive.writestr("%s/_بيانات-التصدير.txt" % root_name, summary.encode("utf-8"))
    buf.seek(0)
    name = "attachments-%s-%s.zip" % (_safe_name(
        case_type if case_type != BLANK_CASE else "blank", "case"),
                                      datetime.now().strftime("%Y%m%d-%H%M"))
    return send_file(buf, mimetype="application/zip", as_attachment=True, download_name=name)
