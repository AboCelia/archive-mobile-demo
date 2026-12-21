"""شاشات الموظفين: قائمة، بحث، ملف الموظف، إضافة وتعديل، استيراد وتصدير، مرفقات."""
import os
import re
import uuid
from datetime import datetime

from flask import (Blueprint, abort, current_app, flash, redirect, render_template,
                   request, send_file, session, url_for)
from werkzeug.utils import secure_filename

import db
import imports_guard
import agecalc
from reports import employee_pdf_bytes, import_template_bytes, pdf_bytes, xlsx_bytes

bp = Blueprint("employees", __name__)

from fields import FIELDS, GROUPS, IMPORT_MAP


# حقول لا تظهر لحساب المتابعة (بيانات شخصية لا يحتاجها للمتابعة)
VIEWER_HIDDEN = {"national_id", "mobile", "home_phone", "address", "birth_date",
                 "id_issue_date", "id_expiry_date", "photo_path", "birth_place"}


def _connect():
    return db.connect(current_app.config["DB_PATH"])


def _employee_options(conn):
    rows = conn.execute("SELECT code, name FROM employees WHERE active=1 ORDER BY name").fetchall()
    return [{"value": r["code"], "label": "%s - %s" % (r["code"], r["name"])} for r in rows]


NO_ADMIN = "__none__"   # قيمة خيار «بدون تبعية» في فلتر الإدارة


def employee_filters(args):
    """فلاتر قايمة الموظفين: بحث + القسم + الإدارة + المنطقة، كلها بتشتغل مع بعض.

    نفس الدالة بتستخدمها القايمة وتصدير Excel وتصدير PDF، فاللي على الشاشة هو اللي
    بيتصدّر بالظبط. «الإدارة» عند الموظف = عمود «الإدارة الأصلية» في ملفه (original_admin).
    """
    q = (args.get("q") or "").strip()
    region = (args.get("region") or "").strip()
    department = (args.get("department") or "").strip()
    admin = (args.get("admin") or "").strip()
    include_placeholders = args.get("placeholders") == "1"
    # البحث بيشوف الساري والمنتهي خدمته الاتنين؛ القايمة من غير بحث بتعرض الساري بس
    status = (args.get("status") or "").strip()
    where = ["active=1"] if status != "terminated" else ["active=0"]
    # «أنواع المتغيرات» (سركي، نقاط الشحن…) سجلات حقيقية بمرفقاتها، بس مش موظفين:
    # ما بتظهرش في قايمة الموظفين ولا بيان الأعداد، وبتظهر في البحث وفي شاشتها.
    if status != "variables":
        where.append("COALESCE(record_kind,'employee')<>'variable'")
    if q and not status:
        # منتهي الخدمة ليه تبويبه؛ البحث السريع في القايمة ما يعرضهوش
        where = ["active=1", "COALESCE(record_kind,'employee')<>'variable'"]
    params = []
    if not include_placeholders:
        where.append("COALESCE(is_placeholder,0)=0")
    if q:
        where.append("(name LIKE ? OR code LIKE ? OR national_id LIKE ? OR mobile LIKE ?)")
        params += ["%" + q + "%"] * 4
    # خانات منفصلة: رقم الأداء لوحده، والاسم لوحده — AND مع بعض
    s_code = (args.get("s_code") or "").strip()
    s_name = (args.get("s_name") or "").strip()
    if s_code:
        where.append("code LIKE ?")
        params.append("%" + s_code + "%")
    if s_name:
        where.append("name LIKE ?")
        params.append("%" + s_name + "%")
    if region:
        where.append("region=?")
        params.append(region)
    if department:
        where.append("department=?")
        params.append(department)
    if admin == NO_ADMIN:
        # «بدون تبعية»: الموظفين اللي عمود التبعية الفنية عندهم فاضي — بيظهروا مش بيتشالوا
        where.append("TRIM(COALESCE(technical_dep,''))=''")
    elif admin:
        where.append("TRIM(COALESCE(technical_dep,''))=?")
        params.append(admin)
    return {"q": q, "s_code": s_code, "s_name": s_name,
            "region": region, "department": department, "admin": admin,
            "status": status, "include_placeholders": include_placeholders,
            "sql": "SELECT * FROM employees WHERE " + " AND ".join(where), "params": params}


@bp.route("/employees")
def list_view():
    filters = employee_filters(request.args)
    q = filters["q"]
    region = filters["region"]
    department = filters["department"]
    admin = filters["admin"]
    params = filters["params"]
    page = max(int(request.args.get("page") or 1), 1)
    include_placeholders = filters["include_placeholders"]
    conn = _connect()
    sql = filters["sql"]
    total = conn.execute("SELECT COUNT(*) c FROM (%s)" % sql, params).fetchone()["c"]
    rows = conn.execute(sql + " ORDER BY name LIMIT 50 OFFSET ?",
                        params + [(page - 1) * 50]).fetchall()
    regions = conn.execute("SELECT DISTINCT region FROM employees WHERE region<>'' ORDER BY region").fetchall()
    departments = conn.execute("SELECT DISTINCT department FROM employees WHERE department<>'' ORDER BY department").fetchall()
    admins = conn.execute("SELECT TRIM(COALESCE(technical_dep,'')) a, COUNT(*) c FROM employees"
                          " WHERE active=1 AND COALESCE(is_placeholder,0)=0"
                          " GROUP BY 1 ORDER BY (a=''), a").fetchall()
    placeholders_count = conn.execute("SELECT COUNT(*) c FROM employees"
                                      " WHERE active=1 AND COALESCE(is_placeholder,0)=1").fetchone()["c"]
    conn.close()
    return render_template("employees.html", rows=rows, q=q, region=region, department=department,
                           s_code=(request.args.get("s_code") or "").strip(),
                           s_name=(request.args.get("s_name") or "").strip(),
                           admin=admin, admins=admins, no_admin=NO_ADMIN,
                           regions=regions, departments=departments, page=page,
                           include_placeholders=include_placeholders,
                           placeholders_count=placeholders_count,
                           pages=max((total + 49) // 50, 1), total=total)


def placeholder_candidates(conn):
    """موظفون شكلهم سجل بديل (بيتحط عشان يتربط بيه بيانات) مش موظف حقيقي.

    مفيش تخمين خفي: الشاشة بتعرضهم بأسبابهم والمستخدم هو اللي يعلّمهم.
    """
    rows = conn.execute("SELECT * FROM employees WHERE active=1 ORDER BY name").fetchall()
    out = []
    for row in rows:
        reasons = []
        if not (row["national_id"] or "").strip():
            reasons.append("من غير رقم قومي")
        if not (row["hire_date"] or "").strip():
            reasons.append("من غير تاريخ تعيين")
        if not (row["experience_start"] or "").strip():
            reasons.append("من غير تاريخ بداية خبرة")
        code = (row["code"] or "").strip()
        if code and (not code.isdigit() or len(code) < 4):
            reasons.append("رقم أداء غير قياسي (%s)" % code)
        name = (row["name"] or "").strip()
        for word in ("تكليف", "بدون", "مؤقت", "وهمي", "تجريب", "غير محدد", "غير معروف", "اختبار"):
            if word in name:
                reasons.append("الاسم فيه «%s»" % word)
                break
        if reasons:
            out.append({"row": row, "reasons": reasons})
    return out


@bp.route("/employees/placeholders")
def placeholders():
    """شاشة مراجعة السجلات البديلة: المستخدم يعلّم أو يشيل العلامة بنفسه."""
    conn = _connect()
    items = placeholder_candidates(conn)
    flagged = conn.execute("SELECT * FROM employees WHERE active=1 AND COALESCE(is_placeholder,0)=1"
                           " ORDER BY name").fetchall()
    conn.close()
    return render_template("placeholders.html", items=items, flagged=flagged)


@bp.route("/employees/placeholder", methods=["POST"])
def set_placeholder():
    """تعليم/إلغاء تعليم سجلات كبديلة — فردي أو بالجملة."""
    raw = request.form.get("ids") or ""
    ids = [int(part) for part in re.split(r"[,\s]+", raw) if part.strip().isdigit()]
    value = 1 if (request.form.get("value") or "1") == "1" else 0
    conn = _connect()
    changed = 0
    for emp_id in ids:
        cur = conn.execute("UPDATE employees SET is_placeholder=?, updated_at=? WHERE id=?",
                           (value, db.now(), emp_id))
        changed += cur.rowcount or 0
    db.audit(conn, session["user"]["username"], "update", "employees", "",
             "placeholder=%d count=%d" % (value, changed))
    conn.commit()
    conn.close()
    flash("تم تعليم %d موظف كسجل بديل" % changed if value else "تم إلغاء تعليم %d موظف" % changed, "ok")
    back = request.form.get("next") or url_for("employees.list_view")
    return redirect(back if back.startswith("/") and not back.startswith("//") else url_for("employees.list_view"))


@bp.route("/employees/new", methods=["GET", "POST"])
@bp.route("/employees/<int:emp_id>/edit", methods=["GET", "POST"])
def form_view(emp_id=None):
    conn = _connect()
    row = None
    if emp_id:
        row = conn.execute("SELECT * FROM employees WHERE id=?", (emp_id,)).fetchone()
        if row is None:
            conn.close()
            flash("الموظف غير موجود", "error")
            return redirect(url_for("employees.list_view"))
    if request.method == "POST":
        data = {name: (request.form.get(name) or "").strip() for name, *_ in FIELDS}
        if not data.get("name"):
            flash("الاسم مطلوب", "error")
        else:
            data["updated_at"] = db.now()
            if row is None:
                data["created_at"] = db.now()
                cols = ", ".join(data.keys())
                marks = ", ".join("?" for _ in data)
                cur = conn.execute("INSERT INTO employees (%s) VALUES (%s)" % (cols, marks),
                                   list(data.values()))
                db.audit(conn, session["user"]["username"], "create", "employees", cur.lastrowid,
                         data["name"])
                new_id = cur.lastrowid
            else:
                sets = ", ".join("%s=?" % k for k in data)
                conn.execute("UPDATE employees SET %s WHERE id=?" % sets,
                             list(data.values()) + [emp_id])
                db.audit(conn, session["user"]["username"], "update", "employees", emp_id, data["name"])
                new_id = emp_id
            conn.commit()
            conn.close()
            flash("تم الحفظ", "ok")
            return redirect(url_for("employees.view_view", emp_id=new_id))
    options = {
        "job_codes": [dict(r) for r in conn.execute("SELECT title, code, years_required FROM job_codes ORDER BY title")],
        "regions": [r["name"] for r in conn.execute("SELECT name FROM regions ORDER BY name")],
        "departments": [r["name"] for r in conn.execute("SELECT name FROM departments ORDER BY name")],
    }
    conn.close()
    return render_template("employee_form.html", fields=FIELDS, groups=GROUPS, row=row,
                           emp_id=emp_id, options=options)


PHOTO_EXTS = (".jpg", ".jpeg", ".png", ".webp", ".gif")


def display_path(path):
    """مسار للعرض على الشاشة: نسبي لمجلد البرنامج لو جواه، وإلا المسار كامل."""
    try:
        rel = os.path.relpath(path, db.BASE_DIR)
    except ValueError:
        return path
    if rel.startswith(".."):
        return path
    return rel.replace(os.sep, "\\")


def _photo_names(code):
    """أسماء الملفات المقبولة للصورة: رقم الأداء، وبالصيغ اللي بيطلعها تصدير Access."""
    raw = str(code).strip()
    if not raw or os.sep in raw or "/" in raw:
        return None
    base = raw[:-2] if raw.endswith(".0") and raw[:-2].replace(".", "").isdigit() else raw
    return {raw.lower(), base.lower(), (base + ".0").lower()}


def _inside(root, path):
    real = os.path.realpath(path)
    return real.startswith(os.path.realpath(root) + os.sep) and os.path.isfile(path)


def _find_top_level(root, names):
    """المستوى الأول بس: نفس البحث القديم (لجذر المرفقات)."""
    for name in sorted(names):
        for ext in PHOTO_EXTS:
            candidate = os.path.join(root, name + ext)
            if _inside(root, candidate):
                return os.path.realpath(candidate)
    for entry in sorted(os.listdir(root)):
        stem, ext = os.path.splitext(entry)
        if ext.lower() in PHOTO_EXTS and stem.strip().lower() in names:
            candidate = os.path.join(root, entry)
            if _inside(root, candidate):
                return os.path.realpath(candidate)
    return None


def _find_recursive(root, names):
    """مجلد الصور ومجلداته الفرعية: ترتيب ثابت — الامتداد الأول (.jpg قبل .png)،
    وبعدها أقصر مسار ثم أبجديًا، فالصورة اللي تظهر ثابتة مش حسب ترتيب القرص."""
    if not os.path.isdir(root):
        return None
    found = {}
    for folder, dirs, files in os.walk(root):
        dirs.sort()
        for entry in sorted(files):
            stem, ext = os.path.splitext(entry)
            ext = ext.lower()
            if ext not in PHOTO_EXTS or stem.strip().lower() not in names:
                continue
            path = os.path.join(folder, entry)
            if not _inside(root, path):
                continue
            found.setdefault(ext, []).append(os.path.realpath(path))
    for ext in PHOTO_EXTS:
        paths = sorted(found.get(ext) or [], key=lambda item: (len(item), item))
        if paths:
            return paths[0]
    return None


def employee_photo(code, conn=None):
    """صورة الموظف: ملف اسمه رقم الأداء نفسه (801269.jpg).

    الترتيب: مجلد الصور (data/photos أو اللي في الإعدادات) ومجلداته الفرعية،
    وبعده جذر المرفقات كما كان. نقبل الرقم بلاحقة «.0» اللي بيتركها تصدير Access
    والمسافات حول الاسم وحروف الامتداد الكبيرة. مفيش نسخ ولا نقل ولا إعادة تسمية،
    ومفيش قراءة خارج الجذرين: المسار النهائي لازم يكون جواهم.
    """
    if not code:
        return None
    names = _photo_names(code)
    if not names:
        return None
    opened = False
    if conn is None:
        try:
            conn = _connect()
            opened = True
        except RuntimeError:          # خارج سياق الطلب (اختبار أو سكربت)
            conn = None
    try:
        photos = db.photos_root(conn)
        attachments = db.attachments_root(conn)
        found = _find_recursive(photos, names)
        if found:
            return found
        if os.path.isdir(attachments):
            found = _find_top_level(attachments, names)
            if found:
                return found
        # آخر مصدر: مسارات الصور المسجّلة في ملفه الأصلي (جدول Images) — بتتقرا من
        # مكانها على الجهاز زي ما هي، من غير أي نسخ (طلب المستخدم ٢١/١٢)
        if conn is not None:
            try:
                import archive_images
                for item in archive_images.for_employee(conn, code):
                    if item.get("exists") and item.get("path"):
                        return item["path"]
            except Exception:      # noqa: BLE001 — جدول الصور مش موجود؟ نكمّل عادي
                pass
    finally:
        if opened and conn is not None:
            conn.close()
    return None


@bp.route("/employees/<int:emp_id>")
def view_view(emp_id):
    conn = _connect()
    row = conn.execute("SELECT * FROM employees WHERE id=?", (emp_id,)).fetchone()
    if row is None:
        conn.close()
        flash("الموظف غير موجود", "error")
        return redirect(url_for("employees.list_view"))
    files = conn.execute(
        "SELECT * FROM files WHERE owner_type='employee' AND owner_id=? ORDER BY id DESC", (emp_id,)).fetchall()
    decisions = conn.execute(
        "SELECT * FROM decisions WHERE employee_code=? ORDER BY from_date DESC LIMIT 50",
        (row["code"],)).fetchall()
    promotions = conn.execute(
        "SELECT * FROM promotions WHERE employee_code=? ORDER BY as_of_date DESC LIMIT 20",
        (row["code"],)).fetchall()

    # كل ما سُجّل للموظف: معاملات وقرارات في قائمة واحدة مرتبة بالتاريخ
    transactions = conn.execute(
        "SELECT * FROM transactions WHERE code=? ORDER BY COALESCE(NULLIF(from_date,''),"
        " created_at) DESC, id DESC LIMIT 300", (row["code"],)).fetchall()
    all_decisions = conn.execute(
        "SELECT * FROM decisions WHERE employee_code=? ORDER BY COALESCE(NULLIF(from_date,''),"
        " created_at) DESC, id DESC LIMIT 300", (row["code"],)).fetchall()

    timeline = []
    for item in transactions:
        timeline.append({
            "kind": "معاملة", "date": item["from_date"] or (item["created_at"] or "")[:10],
            "label": item["department"] or "—", "detail": item["subject"] or "",
            "state": item["answer"] or "", "answer_date": item["date_answer"] or "",
            "end_date": item["end_date"] or "", "direction": item["direction"] or "",
            "url": url_for("crud.edit_view", entity_name="transactions", row_id=item["id"])})
    for item in all_decisions:
        timeline.append({
            "kind": "قرار", "date": item["from_date"] or (item["created_at"] or "")[:10],
            "label": item["decision_type"] or "—", "detail": item["decision_no"] or "",
            "state": item["to_date"] or "", "answer_date": "", "end_date": item["to_date"] or "",
            "direction": "", "url": url_for("crud.edit_view", entity_name="decisions",
                                             row_id=item["id"])})
    timeline.sort(key=lambda entry: (entry["date"] or "", entry["kind"]), reverse=True)

    # حضور الموظف (آخر ٣٠ صف) وتفريغيه وقرارات أوراكل — أقسام صفحة الموظف
    attendance = conn.execute(
        "SELECT * FROM attendance WHERE code=? ORDER BY COALESCE(from_date,'') DESC LIMIT 30",
        (row["code"],)).fetchall()
    attendance_count = conn.execute("SELECT COUNT(*) FROM attendance WHERE code=?",
                                    (row["code"],)).fetchone()[0]
    tafreegh = conn.execute(
        "SELECT * FROM tafreegh_codes WHERE TRIM(employee_code)=? ORDER BY work_date DESC LIMIT 30",
        (row["code"].strip(),)).fetchall()
    tafreegh_count = conn.execute(
        "SELECT COUNT(*) FROM tafreegh_codes WHERE TRIM(employee_code)=?",
        (row["code"].strip(),)).fetchone()[0]
    tafreegh_totals = conn.execute(
        "SELECT SUM(CASE WHEN kind='minutes' THEN value ELSE 0 END) AS minutes,"
        " SUM(CASE WHEN kind='permits' THEN value ELSE 0 END) AS permits"
        " FROM variable_map WHERE TRIM(employee_code)=?", (row["code"].strip(),)).fetchone()
    oracle = conn.execute(
        "SELECT * FROM oracle_decisions WHERE TRIM(employee_code)=? ORDER BY COALESCE(from_date,'')"
        " DESC, id DESC LIMIT 30", (row["code"].strip(),)).fetchall()
    oracle_count = conn.execute("SELECT COUNT(*) FROM oracle_decisions WHERE TRIM(employee_code)=?",
                                (row["code"].strip(),)).fetchone()[0]
    import monthly as monthly_mod
    minutes_month = (request.args.get("month") or db.today_cairo()[:7])[:7]
    minutes = monthly_mod.minutes_summary(conn, row["code"], minutes_month)
    totals = {
        "attendance": attendance_count,
        "tafreegh": tafreegh_count,
        "oracle": oracle_count,
        "transactions": len(transactions),
        "decisions": len(all_decisions),
        "incoming": sum(1 for t in transactions if (t["direction"] or "") == "وارد"),
        "outgoing": sum(1 for t in transactions if (t["direction"] or "") == "صادر"),
        "pending": sum(1 for t in transactions
                       if (t["answer"] or "") in ("", "لم يتم الرد")),
        "last": timeline[0]["date"] if timeline else "",
        "files": len(files),
    }
    photo = employee_photo(row["code"])
    conn.close()
    conn = _connect()
    override = db.retire_override(conn)
    import experience
    photos_hint = display_path(db.photos_root(conn))
    item = experience.adjustments(conn, [row["code"]]).get(experience.norm_code(row["code"])) or {}
    leaves = experience.leave_summary(conn, row["code"])
    settlements = [entry for entry in experience.detail_rows(conn, [row["code"]])
                   if entry["kind"] == "settlement"]
    import archive_images
    archive_photos = archive_images.for_employee(conn, row["code"])
    archive_unlinked = archive_images.unlinked_for_employee(conn, row["code"])
    conn.close()
    held_ids = {entry["decision_id"] for entry in item.get("held") or []}
    applied = len([step for step in item.get("steps") or []
                   if step.get("decision_id") not in held_ids])
    adjust = {"adjusted": item.get("adjusted"), "note": item.get("note") or "",
              "held": item.get("held") or [], "applied": applied}
    service_start = adjust.get("adjusted") or row["experience_start"]
    return render_template("employee_view.html", viewer_hidden=VIEWER_HIDDEN, row=row, files=files,
                           attendance=attendance, tafreegh=tafreegh, oracle=oracle,
                           tafreegh_totals=tafreegh_totals,
                           archive_photos=archive_photos, archive_unlinked=archive_unlinked,
                           decisions=decisions, promotions=promotions, fields=FIELDS,
                           timeline=timeline, totals=totals, has_photo=bool(photo),
                           minutes=minutes, minutes_month=minutes_month,
                           age_text=agecalc.age_text(row["birth_date"]),
                           service_text=agecalc.service_text(service_start),
                           experience_adjust=adjust, leaves=leaves, settlements=settlements,
                           is_placeholder=bool(row["is_placeholder"]),
                           photos_hint=photos_hint,
                           retire=agecalc.retirement_date(row["birth_date"], override))


@bp.route("/employee")
def by_key():
    """فتح صفحة موظف من الرئيسية بالكود أو الاسم."""
    key = (request.args.get("key") or "").strip()
    if not key:
        return redirect(url_for("employees.list_view"))
    return by_code(key)


@bp.route("/employee/<path:key>")
def by_code(key):
    """صفحة الموظف برقم الأداء (أو الاسم لو مطابق واحد) — /employee/801269."""
    conn = _connect()
    key = (key or "").strip()
    row = conn.execute("SELECT id FROM employees WHERE TRIM(code)=? OR code=?",
                       (key, key)).fetchone()
    if row is None:
        matches = conn.execute(
            "SELECT id, code, name FROM employees WHERE name LIKE ? ORDER BY code LIMIT 6",
            ("%" + key + "%",)).fetchall()
        conn.close()
        if len(matches) == 1:
            return redirect(url_for("employees.view_view", emp_id=matches[0]["id"]))
        if matches:
            return redirect(url_for("employees.list_view", q=key))
        flash("مفيش موظف بالكود أو الاسم ده: %s" % key, "error")
        return redirect(url_for("employees.list_view"))
    conn.close()
    return redirect(url_for("employees.view_view", emp_id=row["id"]))


@bp.route("/employees/<int:emp_id>/delete", methods=["POST"])
def delete_view(emp_id):
    """أرشفة الموظف = حذف ناعم: يظهر في المحذوفات ويرجع بضغطة مع مرفقاته."""
    conn = _connect()
    import trash
    trash_id = trash.soft_delete(conn, "employees", emp_id, session["user"]["username"])
    db.audit(conn, session["user"]["username"], "archive", "employees", emp_id,
             "trash=%s" % trash_id)
    conn.commit()
    conn.close()
    flash("تمت أرشفة الموظف — بيرجع من شاشة المحذوفات", "ok")
    return redirect(url_for("employees.list_view"))


@bp.route("/employees/<int:emp_id>/inquiry.pdf")
def inquiry_pdf(emp_id):
    """PDF للاستعلام: نفس بيانات الشاشة لنفس الموظف، جاهز للطباعة."""
    conn = _connect()
    row = conn.execute("SELECT * FROM employees WHERE id=?", (emp_id,)).fetchone()
    if row is None:
        conn.close()
        flash("الموظف غير موجود", "error")
        return redirect(url_for("employees.list_view"))
    transactions = conn.execute(
        "SELECT * FROM transactions WHERE code=? ORDER BY COALESCE(NULLIF(from_date,''),"
        " created_at) DESC, id DESC", (row["code"],)).fetchall()
    decisions = conn.execute(
        "SELECT * FROM decisions WHERE employee_code=? ORDER BY COALESCE(NULLIF(from_date,''),"
        " created_at) DESC, id DESC", (row["code"],)).fetchall()
    conn.close()

    fields = [(label, row[name]) for name, label, _kind, _group in FIELDS
              if row[name] not in (None, "")]
    # السن ومدة الخدمة بيتحسبوا وقت الطباعة، مش من الأعمدة المحفوظة
    conn = _connect()
    override = db.retire_override(conn)
    conn.close()
    retire = agecalc.retirement_date(row["birth_date"], override)
    import experience
    conn = _connect()
    leaves = experience.leave_summary(conn, row["code"])
    settlements = [entry for entry in experience.detail_rows(conn, [row["code"]])
                   if entry["kind"] == "settlement"]
    adjust = experience.effective(conn, [row["code"]]).get(experience.norm_code(row["code"])) or {}
    conn.close()
    leave_line = "مفيش إجازات أو إيقاف مسجل"
    if leaves["days_total"]:
        leave_line = "%s يوم (%s) — كاملة %d يوم، نص مدة %d يوم" % (
            leaves["days_total"], leaves["years_text"], leaves["days_full"], leaves["days_half"])
    adjust_line = "—"
    if adjust.get("adjusted"):
        adjust_line = "%s (%s)" % (adjust["adjusted"].isoformat(), adjust.get("note") or "")
    fields = [("السن (محسوب اليوم)", agecalc.age_text(row["birth_date"]) or "تاريخ الميلاد غير مسجل"),
              ("مدة الخدمة (محسوبة اليوم)",
               agecalc.service_text((adjust or {}).get("adjusted") or row["experience_start"])
               or "تاريخ بداية الخبرة غير مسجل"),
              ("بداية الخبرة بعد التعديل", adjust_line),
              ("الإجازات والإيقاف المسجلة", leave_line),
              ("تاريخ المعاش",
               ("%s (السن %d — %s)" % (retire["date"].isoformat(), retire["age"], retire["stage"]))
               if retire else "تاريخ الميلاد غير مسجل")] + fields
    transaction_rows = [[item["direction"], item["from_date"], item["department"],
                         item["subject"], item["answer"], item["date_answer"],
                         item["end_date"]] for item in transactions]
    decision_rows = [[item["decision_type"], item["decision_no"], item["from_date"],
                      item["to_date"], item["notes"]] for item in decisions]
    subtitle = "رقم الأداء %s — تاريخ الطباعة %s" % (
        row["code"] or "—", datetime.now().strftime("%Y-%m-%d %H:%M"))
    buf = employee_pdf_bytes("استعلام موظف — %s" % (row["name"] or ""), subtitle,
                             employee_photo(row["code"]), fields, transaction_rows,
                             decision_rows,
                             empty_texts={"transactions": "لا توجد معاملات مسجلة لهذا الموظف.",
                                          "decisions": "لا توجد قرارات مسجلة لهذا الموظف."})
    return send_file(buf, mimetype="application/pdf", as_attachment=False,
                     download_name="employee-%s.pdf" % (row["code"] or emp_id))


@bp.route("/employees/<int:emp_id>/photo")
def photo(emp_id):
    """يعرض صورة الموظف من مجلد المرفقات (ملف باسم رقم الأداء) دون نسخها أو نقلها."""
    conn = _connect()
    row = conn.execute("SELECT code FROM employees WHERE id=?", (emp_id,)).fetchone()
    conn.close()
    if row is None:
        abort(404)
    path = employee_photo(row["code"])
    if not path:
        abort(404)
    return send_file(path)


@bp.route("/employees/<int:emp_id>/files", methods=["POST"])
def upload_file(emp_id):
    upload = request.files.get("file")
    if not upload or not upload.filename:
        flash("اختر ملفًا أولًا", "error")
        return redirect(url_for("employees.view_view", emp_id=emp_id))
    import record_files
    conn = _connect()
    employee = conn.execute("SELECT code, department FROM employees WHERE id=?",
                            (emp_id,)).fetchone()
    code = employee["code"] if employee else ""
    department = (employee["department"] if employee else "") or ""
    saved, rejected = record_files.save_uploads(
        [upload], record_files.folder_parts(code, department,
                                            record_files.display_date(db.today_cairo())),
        department, root=db.attachments_root(conn))
    if not saved:
        conn.close()
        flash("الملف اترفض: " + "، ".join("%s (%s)" % (item["name"], item["reason"])
                                          for item in rejected), "error")
        return redirect(url_for("employees.view_view", emp_id=emp_id))
    item = saved[0]
    original, stored = item["original_name"], item["stored_name"]
    conn.execute(
        "INSERT INTO files(owner_type, owner_id, category, original_name, stored_name,"
        " rel_path, note, added_at) VALUES('employee',?,?,?,?,?,?,?)",
        (emp_id, request.form.get("category") or "", original, stored, item["rel_path"],
         request.form.get("note") or "", db.now()))
    db.audit(conn, session["user"]["username"], "upload", "employees", emp_id, original)
    conn.commit()
    conn.close()
    flash("تم رفع الملف", "ok")
    return redirect(url_for("employees.view_view", emp_id=emp_id))


@bp.route("/files/<int:file_id>")
def download_file(file_id):
    conn = _connect()
    row = conn.execute("SELECT * FROM files WHERE id=?", (file_id,)).fetchone()
    conn.close()
    if row is None:
        flash("الملف غير موجود", "error")
        return redirect(url_for("employees.list_view"))
    import record_files
    path = record_files.resolve(row, db.attachments_root(conn))
    if not path or not os.path.exists(path):
        flash("الملف غير موجود على القرص", "error")
        return redirect(url_for("employees.list_view"))
    return send_file(path, as_attachment=True, download_name=row["original_name"])


@bp.route("/files/<int:file_id>/view")
def view_file(file_id):
    """يفتح الملف جوه المتصفح: الصور وPDF بتتعرض، وWord وExcel بيتفتحوا ببرنامج الجهاز."""
    import record_files
    conn = _connect()
    row = conn.execute("SELECT * FROM files WHERE id=?", (file_id,)).fetchone()
    conn.close()
    if row is None:
        flash("الملف غير موجود", "error")
        return redirect(url_for("employees.list_view"))
    path = record_files.resolve(row, db.attachments_root(conn))
    if not path or not os.path.exists(path):
        flash("الملف غير موجود على القرص", "error")
        return redirect(url_for("employees.list_view"))
    return send_file(path,
                     mimetype=record_files.mime_for_path(path, row["original_name"] or ""),
                     as_attachment=False, download_name=row["original_name"] or "")


@bp.route("/archive-images/<int:file_id>/view")
def archive_image_view(file_id):
    """صورة من جدول صور الأكسس — بتفتح بحجمها الكامل جوه المتصفح."""
    import archive_images
    conn = _connect()
    path, name = archive_images.path_for(conn, file_id)
    conn.close()
    if not path:
        flash("الصورة مش موجودة على القرص — المسار القديم مش متاح على الجهاز ده", "error")
        return redirect(request.referrer or url_for("employees.list_view"))
    import record_files
    return send_file(path, mimetype=record_files.mime_for_path(path, name or ""),
                     as_attachment=False, download_name=name or "")


@bp.route("/archive-images/<int:file_id>/link", methods=["POST"])
def archive_image_link(file_id):
    """ربط يدوي لصورة قديمة بسجل — المستخدم بيكتب رقم السجل بنفسه."""
    import archive_images
    entry_id = (request.form.get("entry_id") or "").strip()
    code = (request.form.get("employee_code") or "").strip()
    conn = _connect()
    ok, message = archive_images.link_to_record(conn, file_id, entry_id,
                                                session["user"]["username"], code)
    conn.commit()
    conn.close()
    flash(message, "ok" if ok else "error")
    return redirect(request.referrer or url_for("employees.list_view"))


@bp.route("/archive-images/<int:file_id>/download")
def archive_image_download(file_id):
    import archive_images
    conn = _connect()
    path, name = archive_images.path_for(conn, file_id)
    conn.close()
    if not path:
        flash("الصورة مش موجودة على القرص — المسار القديم مش متاح على الجهاز ده", "error")
        return redirect(request.referrer or url_for("employees.list_view"))
    return send_file(path, as_attachment=True, download_name=name)


@bp.route("/files/<int:file_id>/delete", methods=["POST"])
def delete_file(file_id):
    conn = _connect()
    row = conn.execute("SELECT * FROM files WHERE id=?", (file_id,)).fetchone()
    if row:
        # حذف ناعم: الملف يفضل على القرص لحد الحذف النهائي من شاشة المحذوفات
        import trash
        trash.soft_delete(conn, "files", file_id, session["user"]["username"])
        conn.commit()
    conn.close()
    flash("تم حذف الملف — بيرجع من شاشة المحذوفات", "ok")
    return redirect(request.referrer or url_for("employees.list_view"))


@bp.route("/employees/import", methods=["POST"])
@imports_guard.import_guard
def import_view():
    """خطوة 1: معاينة الملف وتصنيف الصفوف قبل أي كتابة."""
    upload = request.files.get("file")
    if not upload or not upload.filename:
        flash("اختر ملف Excel أولًا", "error")
        return redirect(url_for("employees.list_view"))
    token = uuid.uuid4().hex
    folder = os.path.join(db.DATA_DIR, "imports")
    os.makedirs(folder, exist_ok=True)
    path = os.path.join(folder, token + ".xlsx")
    upload.save(path)
    import imports
    records, unknown = imports.parse_workbook(path)
    conn = _connect()
    ok, update, blocked = imports.classify(conn, records)
    conn.close()
    if not records:
        flash("الملف لا يحتوي صفوفًا مقروءة. راجع العناوين أو استخدم نموذج الاستيراد.", "error")
        return redirect(url_for("employees.list_view"))
    return render_template("import_preview.html", token=token, ok=ok, update=update,
                           blocked=blocked, unknown=unknown, total=len(records))


@bp.route("/employees/import/confirm", methods=["POST"])
@imports_guard.import_guard
def import_confirm():
    """خطوة 2: كتابة الصفوف السليمة فقط، بالوضع الذي اختاره المستخدم."""
    token = request.form.get("token") or ""
    mode = request.form.get("mode") or "safe"
    if not token or not token.isalnum():
        flash("جلسة استيراد غير صالحة، أعد رفع الملف", "error")
        return redirect(url_for("employees.list_view"))
    path = os.path.join(db.DATA_DIR, "imports", token + ".xlsx")
    if not os.path.exists(path):
        flash("ملف الاستيراد لم يعد موجودًا، أعد رفعه", "error")
        return redirect(url_for("employees.list_view"))
    import imports
    records, _unknown = imports.parse_workbook(path)
    conn = _connect()
    ok, update, blocked = imports.classify(conn, records)
    # الاستيراد تحديث وإضافة دايمًا، ومفيش حذف: الموجود بيتحدث والجديد بيتضاف
    rows = ok + update
    counts = imports.apply(conn, rows, mode="update")
    file_codes = {rec.get("code", "").strip() for rec in records if rec.get("code", "").strip()}
    not_in_file = 0
    for row in conn.execute("SELECT code FROM employees WHERE active=1"):
        if str(row["code"] or "").strip() not in file_codes:
            not_in_file += 1
    skipped = [{"row": rec.get("_row"), "code": (rec.get("code") or "").strip(),
                "name": (rec.get("name") or "").strip(), "reason": reason}
               for rec, reason in blocked]
    db.audit(conn, session["user"]["username"], "import", "employees", "",
             "inserted=%d updated=%d skipped=%d not_in_file=%d"
             % (counts["inserted"], counts["updated"], len(skipped), not_in_file))
    conn.commit()
    conn.close()
    try:
        os.remove(path)
    except OSError:
        pass
    return render_template("import_result.html", counts=counts, skipped=skipped,
                           not_in_file=not_in_file)


@bp.route("/employees/export.xlsx")
def export_xlsx():
    conn = _connect()
    filters = employee_filters(request.args)
    rows = conn.execute(filters["sql"] + " ORDER BY name", filters["params"]).fetchall()
    conn.close()
    headers = ["رقم الأداء", "الاسم", "الرقم القومي", "المنطقة", "القسم", "الوظيفة",
               "الوظائف", "تاريخ بداية الخبرة", "تاريخ آخر ترقية", "الموبايل"]
    data = [[r["code"], r["name"], r["national_id"], r["region"], r["department"], r["job_title"],
             r["job_code_title"], r["experience_start"], r["last_promotion_date"], r["mobile"]]
            for r in rows]
    buf = xlsx_bytes("بيانات الموظفين", headers, data, sheet_name="الموظفون")
    return send_file(buf, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     as_attachment=True, download_name="employees.xlsx")


@bp.route("/employees/export.pdf")
def export_pdf():
    conn = _connect()
    filters = employee_filters(request.args)
    rows = conn.execute(filters["sql"] + " ORDER BY name", filters["params"]).fetchall()
    conn.close()
    headers = ["رقم الأداء", "الاسم", "المنطقة", "القسم", "الوظيفة", "تاريخ بداية الخبرة"]
    data = [[r["code"], r["name"], r["region"], r["department"], r["job_title"],
             r["experience_start"]] for r in rows]
    buf = pdf_bytes("بيانات الموظفين", headers, data, subtitle="عدد الموظفين: %d" % len(rows))
    return send_file(buf, mimetype="application/pdf", as_attachment=True,
                     download_name="employees.pdf")


@bp.route("/employees/template.xlsx")
def template_xlsx():
    headers = [label for _n, label, _t, _g in FIELDS]
    buf = import_template_bytes("نموذج استيراد الموظفين", headers, instructions=[
        "الصف الأول هو أسماء الأعمدة. ابدأ البيانات من الصف الثاني ولا تغيّر العناوين.",
        "لعمل رقم الأداء داخل شاشة الإدخال تكفي ثلاثة أعمدة: رقم الاداء، الاسم، المنطقة.",
        "رقم الأداء مطلوب في كل صف، والاسم مطلوب، والمنطقة تُجلب للعرض فقط.",
        "لا تكرر رقم الأداء في أكثر من صف: الصفوف المكررة تُوقف للمراجعة ولا تُكتب.",
        "بقية الأعمدة اختيارية ويمكن تركها فارغة.",
        "الملف يجب أن يكون بصيغة xlsx (Excel 2007 وما بعده).",
    ], sheet_name="نموذج")
    return send_file(buf, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     as_attachment=True, download_name="employees-template.xlsx")

@bp.route("/employees/terminated")
def terminated():
    """الموظفون المنتهية خدمتهم — بره قايمة الموظفين وبره بيان الأعداد، وليهم شاشتهم."""
    q = (request.args.get("q") or "").strip()
    where, params = ["active=0"], []
    if q:
        where.append("(name LIKE ? OR code LIKE ? OR national_id LIKE ?)")
        params += ["%" + q + "%"] * 3
    conn = _connect()
    rows = conn.execute("SELECT * FROM employees WHERE " + " AND ".join(where) +
                        " ORDER BY COALESCE(end_date,'') DESC, name", params).fetchall()
    active_total = conn.execute("SELECT COUNT(*) c FROM employees WHERE active=1").fetchone()["c"]
    conn.close()
    return render_template("employees_terminated.html", rows=rows, q=q,
                           total=len(rows), active_total=active_total)


@bp.route("/employees/terminated/sync", methods=["POST"])
def terminated_sync():
    """يحسب منتهي الخدمة من المعاملات (انهاء الخدمة / انتهاء للوفاة / ترقيه للوفاة)."""
    import ended_service
    conn = _connect()
    result = ended_service.sync(conn)
    db.audit(conn, session["user"]["username"], "update", "employees", "",
             "ended-sync: %d ended, %d transactions, %d ambiguous"
             % (result["ended_employees"], result["used_transactions"], len(result["ambiguous"])))
    conn.commit()
    conn.close()
    flash("منتهي الخدمة: %d موظف (من %d معاملة) — الفاعلين بقوا %d"
          % (result["ended_employees"], result["used_transactions"], result["after_active"]), "ok")
    return redirect(url_for("employees.terminated"))


@bp.route("/employees/<int:emp_id>/rehire", methods=["POST"])
def rehire(emp_id):
    """يرجّع الموظف ساري تاني (لو اتعيّن من جديد) — ويتسجل في سجل الحركات."""
    conn = _connect()
    row = conn.execute("SELECT * FROM employees WHERE id=?", (emp_id,)).fetchone()
    if row is None:
        conn.close()
        flash("الموظف مش موجود", "error")
        return redirect(url_for("employees.terminated"))
    conn.execute("UPDATE employees SET active=1, end_date='', end_reason='',"
                 " end_decision_no='', updated_at=? WHERE id=?", (db.now(), emp_id))
    db.audit(conn, session["user"]["username"], "rehire", "employees", emp_id,
             "رجوع للخدمة: %s (%s) — كان منتهي الخدمة %s" %
             (row["name"], row["code"], row["end_reason"] or ""))
    conn.commit()
    conn.close()
    flash("رجّعت %s للخدمة — بقى في قايمة الموظفين تاني" % row["name"], "ok")
    return redirect(url_for("employees.terminated"))

@bp.route("/employees/variable-types")
def variable_types():
    """أنواع المتغيرات (سركي، نقاط الشحن، مذكرات ادارية…): سجلات حقيقية مش موظفين.

    ليها معاملات ومرفقات زي أي سجل، بس مستثناة من قايمة الموظفين وبيان الأعداد
    والترقيات، وبتفضل ظاهرة في البحث.
    """
    q = (request.args.get("q") or "").strip()
    where, params = ["COALESCE(record_kind,'employee')='variable'"], []
    if q:
        where.append("(name LIKE ? OR code LIKE ?)")
        params += ["%" + q + "%"] * 2
    conn = _connect()
    rows = conn.execute("SELECT * FROM employees WHERE " + " AND ".join(where) +
                        " ORDER BY name", params).fetchall()
    # عدد السجلات المربوطة بكل واحد (معاملات + مرفقات) عشان يبان إنها مش مجرد أسماء
    counts = {}
    for row in rows:
        code = (row["code"] or "").strip()
        counts[row["id"]] = {
            "transactions": conn.execute("SELECT COUNT(*) c FROM transactions WHERE TRIM(code)=?",
                                         (code,)).fetchone()["c"] if code else 0,
            "files": conn.execute("SELECT COUNT(*) c FROM files WHERE owner_type='employee'"
                                  " AND owner_id=?", (row["id"],)).fetchone()["c"],
        }
    candidates = _variable_candidates(conn)
    conn.close()
    return render_template("employees_variable_types.html", rows=rows, q=q,
                           counts=counts, candidates=candidates)


def _variable_candidates(conn):
    """مرشحون: صفوف شكلها نوع متغير مش موظف (من غير رقم قومي ولا تعيين ولا خبرة)."""
    out = []
    for row in conn.execute(
            "SELECT * FROM employees WHERE active=1"
            " AND COALESCE(record_kind,'employee')<>'variable'").fetchall():
        if (row["national_id"] or "").strip() or (row["hire_date"] or "").strip() \
                or (row["experience_start"] or "").strip():
            continue
        code = (row["code"] or "").strip()
        used = conn.execute("SELECT COUNT(*) c FROM transactions WHERE TRIM(code)=?",
                            (code,)).fetchone()["c"] if code else 0
        out.append({"row": row, "transactions": used})
    return out


@bp.route("/employees/<int:emp_id>/record-kind", methods=["POST"])
def set_record_kind(emp_id):
    """يحوّل السجل لنوع متغير أو يرجّعه موظف — من غير ما يمسح مرفقاته أو معاملاته."""
    kind = "variable" if request.form.get("kind") == "variable" else "employee"
    conn = _connect()
    row = conn.execute("SELECT * FROM employees WHERE id=?", (emp_id,)).fetchone()
    if row is None:
        conn.close()
        flash("السجل مش موجود", "error")
        return redirect(url_for("employees.list_view"))
    conn.execute("UPDATE employees SET record_kind=?, updated_at=? WHERE id=?",
                 (kind, db.now(), emp_id))
    db.audit(conn, session["user"]["username"], "record_kind", "employees", emp_id,
             "%s → %s" % (row["record_kind"] or "employee", kind))
    conn.commit()
    conn.close()
    flash("اتعلّم «%s» ك%s" % (row["name"], "نوع متغير" if kind == "variable" else "موظف"), "ok")
    return redirect(request.referrer or url_for("employees.variable_types"))



# ---------------------------------------------------------------------------
# CV عربي لكل موظف — نفس تقسيم النموذج الإنجليزي: عمود جانبي + عمود رئيسي
# ---------------------------------------------------------------------------

# قرار المستخدم ٢٠/١٢: الهوايات اتشالت من الـCV — فاضل النبذة والدورات واللغات والمهارات
CV_KINDS = ("summary", "courses", "languages", "skills")


def _cv_sections(conn, code):
    row = conn.execute("SELECT * FROM employee_cv WHERE employee_code=?", (code,)).fetchone()
    sections = {kind: "" for kind in CV_KINDS}
    if row:
        for kind in CV_KINDS:
            sections[kind] = row[kind] or ""
    return sections


def _cv_experience(conn, code):
    """سطور الخبرة: من المعاملات والقرارات (نقل/ندب/تكليف/تسكين/ترقية) بالتاريخ."""
    lines = []
    rows = conn.execute(
        "SELECT subject, department, region, from_date, end_date, decision_no, created_at"
        " FROM transactions WHERE TRIM(code)=? ORDER BY COALESCE(NULLIF(from_date,''), created_at) DESC"
        " LIMIT 40", (code,)).fetchall()
    for row in rows:
        start = row["from_date"] or (row["created_at"] or "")[:10]
        end = row["end_date"] or ""
        lines.append({"title": (row["subject"] or "").strip() or "معاملة",
                      "place": (row["department"] or row["region"] or "").strip(),
                      "start": start, "end": end, "no": row["decision_no"] or ""})
    rows = conn.execute(
        "SELECT decision_type, region, from_date, to_date, decision_no"
        " FROM decisions WHERE TRIM(employee_code)=? ORDER BY COALESCE(NULLIF(from_date,''),"
        " created_at) DESC LIMIT 40", (code,)).fetchall()
    for row in rows:
        lines.append({"title": (row["decision_type"] or "").strip() or "قرار",
                      "place": (row["region"] or "").strip(),
                      "start": row["from_date"] or "", "end": row["to_date"] or "",
                      "no": row["decision_no"] or ""})
    return lines


def _cv_employee(conn, key):
    key = (key or "").strip()
    row = conn.execute("SELECT * FROM employees WHERE TRIM(code)=? OR code=?",
                       (key, key)).fetchone()
    if row is None:
        row = conn.execute("SELECT * FROM employees WHERE name=? LIMIT 1", (key,)).fetchone()
    return row


@bp.route("/employee/<path:key>/cv")
def cv_view(key):
    conn = _connect()
    row = _cv_employee(conn, key)
    if row is None:
        conn.close()
        flash("مفيش موظف بالكود ده", "error")
        return redirect(url_for("employees.list_view"))
    sections = _cv_sections(conn, row["code"])
    experience = _cv_experience(conn, row["code"])
    # الصورة من نفس مكان صور الموظفين (ملف باسم رقم الأداء) — مش من عمود photo_path
    has_photo = bool(employee_photo(row["code"], conn))
    conn.close()
    return render_template("employee_cv.html", row=row, sections=sections,
                           experience=experience, has_photo=has_photo,
                           saved=request.args.get("saved") == "1")


@bp.route("/employee/<path:key>/cv/edit")
def cv_edit(key):
    """تعديل الأقسام الاختيارية في صفحة لوحدها — السي في نفسه صفحة عرض نضيفة."""
    conn = _connect()
    row = _cv_employee(conn, key)
    if row is None:
        conn.close()
        flash("مفيش موظف بالكود ده", "error")
        return redirect(url_for("employees.list_view"))
    sections = _cv_sections(conn, row["code"])
    conn.close()
    return render_template("employee_cv_edit.html", row=row, sections=sections)


@bp.route("/employee/<path:key>/cv", methods=["POST"])
def cv_save(key):
    conn = _connect()
    row = _cv_employee(conn, key)
    if row is None:
        conn.close()
        flash("مفيش موظف بالكود ده", "error")
        return redirect(url_for("employees.list_view"))
    values = [(request.form.get(kind) or "").strip() for kind in CV_KINDS]
    conn.execute("INSERT INTO employee_cv(employee_code, summary, courses, languages,"
                 " skills, updated_at) VALUES(?,?,?,?,?,?)"
                 " ON CONFLICT(employee_code) DO UPDATE SET summary=excluded.summary,"
                 " courses=excluded.courses, languages=excluded.languages,"
                 " skills=excluded.skills, updated_at=excluded.updated_at",
                 [row["code"]] + values + [db.now()])
    db.audit(conn, session["user"]["username"], "update", "employee_cv", row["code"],
             "حفظ أقسام السيرة الذاتية")
    conn.commit()
    conn.close()
    flash("اتحفظت أقسام السيرة الذاتية", "ok")
    return redirect(url_for("employees.cv_view", key=row["code"], saved="1"))


@bp.route("/employee/<path:key>/cv.pdf")
def cv_pdf_view(key):
    conn = _connect()
    row = _cv_employee(conn, key)
    if row is None:
        conn.close()
        flash("مفيش موظف بالكود ده", "error")
        return redirect(url_for("employees.list_view"))
    sections = _cv_sections(conn, row["code"])
    experience = _cv_experience(conn, row["code"])
    found = employee_photo(row["code"], conn)
    conn.close()
    import reports
    employee = dict(row)
    if found and not employee.get("photo_path"):
        employee["photo_path"] = found
    data = reports.cv_pdf(employee, sections, experience)
    from flask import send_file
    return send_file(data, mimetype="application/pdf", as_attachment=False,
                     download_name="cv-%s.pdf" % row["code"])
