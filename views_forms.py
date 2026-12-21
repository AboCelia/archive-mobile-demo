"""النماذج الإدارية: مكتبة نماذج يرفعها المستخدم ويشوفها من الشاشة.

الصور وPDF بتتعرض جوه الشاشة. Word وExcel مفيش متصفح بيعرضهم، فبيظهروا بشارة نوع
وزرار يفتح الملف ببرنامج الجهاز — مفيش تحويل ولا معاينة مزيفة.
الملفات بتتخزن في نفس مجلد المرفقات: data/files/forms، وكل ملف بياخد اسم تخزين فريد
فمفيش ملف بيستبدل ملف تاني بنفس الاسم.
"""
import datetime
import os
import re
import uuid

from flask import (Blueprint, abort, current_app, flash, jsonify, redirect, render_template,
                   request, send_file, session, url_for)

import db

bp = Blueprint("forms_library", __name__)

MAX_BYTES = 25 * 1024 * 1024          # 25 ميجا للملف الواحد

KINDS = {
    "image": ("صورة", ("jpg", "jpeg", "png", "gif", "webp")),
    "pdf": ("PDF", ("pdf",)),
    "word": ("Word", ("doc", "docx")),
    "excel": ("Excel", ("xls", "xlsx")),
}
KIND_LABELS = {key: value[0] for key, value in KINDS.items()}
EXTENSIONS = {ext: key for key, (_label, exts) in KINDS.items() for ext in exts}
PREVIEWABLE = ("image", "pdf")

# ترتيب القائمة: الأحدث تاريخًا أولًا، وبعدهم النماذج اللي من غير تاريخ
ORDERS = {
    "newest": ("(form_date IS NULL OR TRIM(form_date)=''), form_date DESC, id DESC",
               "الأحدث تاريخًا أولًا"),
    "oldest": ("(form_date IS NULL OR TRIM(form_date)=''), form_date ASC, id DESC",
               "الأقدم تاريخًا أولًا"),
    "added": ("id DESC", "الأحدث إضافة أولًا"),
}

DATE_SHAPE = re.compile(r"^\d{4}-\d{2}-\d{2}$")
DIGITS = {ord("٠") + i: ord("0") + i for i in range(10)}
DIGITS.update({ord("۰") + i: ord("0") + i for i in range(10)})


def clean_date(value):
    """تاريخ النموذج: يقبل الأرقام العربية، وفاضي = من غير تاريخ (ما بنخترعش تاريخ)."""
    text = (value or "").translate(DIGITS).replace("٫", ".").strip()
    if not text:
        return "", ""
    if not DATE_SHAPE.match(text):
        return "", "تاريخ النموذج لازم يكون بالشكل 2026-12-31 (أو سيب الخانة فاضية)"
    try:
        datetime.date.fromisoformat(text)
    except ValueError:
        return "", "تاريخ النموذج غير صحيح: %s" % text
    return text, ""


def _connect():
    return db.connect(current_app.config["DB_PATH"])


def _folder():
    conn = db.connect(current_app.config["DB_PATH"])
    try:
        root = db.attachments_root(conn)
    finally:
        conn.close()
    path = os.path.join(root, "forms")
    os.makedirs(path, exist_ok=True)
    return path


def kind_of(filename):
    ext = (filename.rsplit(".", 1)[-1] if "." in filename else "").lower()
    return EXTENSIONS.get(ext), ext


def safe_name(filename):
    """اسم آمن للعرض والتخزين: يشيل أي مسار ورموز غريبة."""
    base = os.path.basename(filename or "").replace("\\", "/").split("/")[-1]
    base = re.sub(r"[^\w\u0600-\u06FF .()\-]", "_", base).strip() or "form"
    return base[:120]


def human_size(size):
    size = int(size or 0)
    if size >= 1024 * 1024:
        return "%.1f ميجا" % (size / (1024 * 1024))
    if size >= 1024:
        return "%d كيلو" % round(size / 1024)
    return "%d بايت" % size


@bp.route("/forms")
def index():
    q = (request.args.get("q") or "").strip()
    kind = (request.args.get("kind") or "").strip()
    start = (request.args.get("start") or "").strip()
    end = (request.args.get("end") or "").strip()
    undated = (request.args.get("undated") or "").strip()
    order_key = (request.args.get("order") or "newest").strip()
    if order_key not in ORDERS:
        order_key = "newest"
    conn = _connect()
    sql = "SELECT * FROM forms_library WHERE 1=1"
    params = []
    if q:
        sql += (" AND (title LIKE ? OR filename LIKE ? OR note LIKE ? OR category LIKE ?"
                " OR form_date LIKE ?)")
        params += ["%" + q + "%"] * 5
    if kind in KINDS:
        sql += " AND kind = ?"
        params.append(kind)
    if start:
        sql += " AND form_date >= ?"
        params.append(start)
    if end:
        sql += " AND form_date <= ?"
        params.append(end)
    if undated == "1":
        sql += " AND (form_date IS NULL OR TRIM(form_date)='')"
    rows = conn.execute(sql + " ORDER BY " + ORDERS[order_key][0], params).fetchall()
    counts = {key: conn.execute("SELECT COUNT(*) c FROM forms_library WHERE kind=?",
                                (key,)).fetchone()["c"] for key in KINDS}
    total = conn.execute("SELECT COUNT(*) c FROM forms_library").fetchone()["c"]
    undated_count = conn.execute("SELECT COUNT(*) c FROM forms_library"
                                 " WHERE form_date IS NULL OR TRIM(form_date)=''").fetchone()["c"]
    conn.close()
    items = []
    for row in rows:
        item = dict(row)
        item["size_text"] = human_size(row["size_bytes"])
        item["kind_label"] = KIND_LABELS.get(row["kind"], row["kind"])
        item["previewable"] = row["kind"] in PREVIEWABLE
        item["form_date"] = (row["form_date"] or "").strip()
        items.append(item)
    return render_template("forms.html", items=items, q=q, kind=kind, start=start, end=end,
                           undated=undated, order_key=order_key, orders=ORDERS,
                           counts=counts, undated_count=undated_count,
                           total=total, kinds=KINDS, kind_labels=KIND_LABELS,
                           extensions=sorted(EXTENSIONS), max_mb=MAX_BYTES // (1024 * 1024),
                           folder="data/files/forms")


@bp.route("/forms/upload", methods=["POST"])
def upload():
    files = [f for f in request.files.getlist("files") if f and f.filename]
    note = (request.form.get("note") or "").strip()
    category = (request.form.get("category") or "").strip()
    form_date, date_problem = clean_date(request.form.get("form_date"))
    if date_problem:
        flash(date_problem, "error")
        return redirect(url_for("forms_library.index"))
    if not files:
        flash("اختر ملف واحد على الأقل", "error")
        return redirect(url_for("forms_library.index"))
    conn = _connect()
    saved = 0
    rejected = []
    for upload_file in files:
        kind, ext = kind_of(upload_file.filename)
        if kind is None:
            rejected.append("%s (نوع غير مسموح)" % safe_name(upload_file.filename))
            continue
        data = upload_file.read()
        if len(data) > MAX_BYTES:
            rejected.append("%s (أكبر من %d ميجا)"
                            % (safe_name(upload_file.filename), MAX_BYTES // (1024 * 1024)))
            continue
        original = safe_name(upload_file.filename)
        stored = uuid.uuid4().hex + "." + ext          # اسم فريد: مفيش استبدال لملف موجود
        with open(os.path.join(_folder(), stored), "wb") as handle:
            handle.write(data)
        title = os.path.splitext(original)[0][:120]
        conn.execute(
            "INSERT INTO forms_library(title, note, category, kind, filename, stored_name,"
            " size_bytes, uploaded_at, uploaded_by, form_date) VALUES(?,?,?,?,?,?,?,?,?,?)",
            (title, note, category, kind, original, stored, len(data), db.now(),
             session["user"]["username"], form_date or None))
        saved += 1
    if saved:
        db.audit(conn, session["user"]["username"], "create", "forms_library", "",
                 "added=%d rejected=%d" % (saved, len(rejected)))
    conn.commit()
    conn.close()
    message = "تم إضافة %d نموذج." % saved
    if rejected:
        message += " واترفض: " + "، ".join(rejected)
    if request.headers.get("X-Requested-With") == "fetch":
        # الرفع من الشاشة نفسها: بنرجّع النتيجة JSON عشان القايمة تتحدّث في مكانها
        return jsonify({"ok": bool(saved), "message": message, "saved": saved,
                        "rejected": rejected})
    flash(message, "ok" if saved else "error")
    return redirect(url_for("forms_library.index"))


@bp.route("/forms/<int:form_id>/edit", methods=["POST"])
def edit(form_id):
    conn = _connect()
    row = conn.execute("SELECT * FROM forms_library WHERE id=?", (form_id,)).fetchone()
    if row is None:
        conn.close()
        flash("النموذج غير موجود", "error")
        return redirect(url_for("forms_library.index"))
    title = (request.form.get("title") or "").strip() or row["title"]
    form_date, date_problem = clean_date(request.form.get("form_date"))
    if date_problem:
        conn.close()
        flash(date_problem, "error")
        return redirect(url_for("forms_library.index"))
    conn.execute("UPDATE forms_library SET title=?, note=?, category=?, form_date=? WHERE id=?",
                 (title, (request.form.get("note") or "").strip(),
                  (request.form.get("category") or "").strip(), form_date or None, form_id))
    db.audit(conn, session["user"]["username"], "update", "forms_library", form_id, title)
    conn.commit()
    conn.close()
    flash("تم حفظ بيانات النموذج", "ok")
    return redirect(url_for("forms_library.index", q=request.form.get("q") or ""))


@bp.route("/forms/<int:form_id>/delete", methods=["POST"])
def delete(form_id):
    conn = _connect()
    row = conn.execute("SELECT * FROM forms_library WHERE id=?", (form_id,)).fetchone()
    if row is None:
        conn.close()
        flash("النموذج غير موجود", "error")
        return redirect(url_for("forms_library.index"))
    import trash
    trash.soft_delete(conn, "forms_library", form_id, session["user"]["username"])
    db.audit(conn, session["user"]["username"], "delete", "forms_library", form_id,
             row["filename"])
    conn.commit()
    conn.close()
    flash("تم حذف النموذج — بيرجع من شاشة المحذوفات", "ok")
    return redirect(url_for("forms_library.index"))


def _row(form_id):
    conn = _connect()
    row = conn.execute("SELECT * FROM forms_library WHERE id=?", (form_id,)).fetchone()
    conn.close()
    if row is None:
        abort(404)
    return row


@bp.route("/forms/<int:form_id>/file")
def file_inline(form_id):
    row = _row(form_id)
    path = os.path.join(_folder(), row["stored_name"])
    if not os.path.exists(path):
        abort(404)
    return send_file(path, mimetype=_mime(row["kind"], row["filename"]), as_attachment=False,
                     download_name=row["filename"])


@bp.route("/forms/<int:form_id>/download")
def download(form_id):
    row = _row(form_id)
    path = os.path.join(_folder(), row["stored_name"])
    if not os.path.exists(path):
        abort(404)
    return send_file(path, mimetype=_mime(row["kind"], row["filename"]), as_attachment=True,
                     download_name=row["filename"])


def _mime(kind, filename):
    ext = (filename.rsplit(".", 1)[-1] if "." in filename else "").lower()
    known = {
        "jpg": "image/jpeg", "jpeg": "image/jpeg", "png": "image/png",
        "gif": "image/gif", "webp": "image/webp", "pdf": "application/pdf",
        "doc": "application/msword",
        "docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        "xls": "application/vnd.ms-excel",
        "xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    }
    return known.get(ext, "application/octet-stream")


mime_for = _mime          # نفس التحويل بيستخدمه مرفقات المعاملات والقرارات
