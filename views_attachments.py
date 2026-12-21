"""مرفقات أي شاشة: عرض + رفع فوري في نفس الصفحة (بدون ما تسيب الشاشة).

الراوت واحد لكل الأنواع: transaction / decision / employee / form. بيرجع JSON
بالقائمة المحدّثة (الاسم + لينك الفتح)، والشاشة بتستبدل القائمة في مكانها.
"""
from flask import Blueprint, current_app, jsonify, request, session, url_for

import db
import record_files

bp = Blueprint("attachments", __name__)

OWNERS = {
    "transaction": {"table": "transactions", "label": "معاملة", "category": "مرفق معاملة"},
    "decision": {"table": "decisions", "label": "قرار", "category": "مرفق قرار"},
    "employee": {"table": "employees", "label": "موظف", "category": ""},
    "form": {"table": "forms_library", "label": "نموذج", "category": ""},
}


def _connect():
    return db.connect(current_app.config["DB_PATH"])


def _value(row, *names):
    keys = row.keys()
    for name in names:
        if name in keys:
            return row[name] or ""
    return ""


def _folder(conn, owner, row):
    """مجلد الحفظ بنفس عادات ملفه: كود/قسم/تاريخ."""
    code = _value(row, "employee_code", "code")
    department = _value(row, "department")
    when = _value(row, "from_date")
    return record_files.folder_parts(code, department,
                                     record_files.display_date(when or db.today_cairo())), \
        department


@bp.route("/attachments/<owner>/<int:owner_id>", methods=["GET", "POST"])
def files(owner, owner_id):
    spec = OWNERS.get(owner)
    if spec is None:
        return jsonify({"ok": False, "error": "نوع غير معروف"}), 404
    conn = _connect()
    row = conn.execute("SELECT * FROM %s WHERE id=?" % spec["table"], (owner_id,)).fetchone()
    if row is None:
        conn.close()
        return jsonify({"ok": False, "error": "السجل غير موجود"}), 404
    rejected = []
    if request.method == "POST":
        uploads = request.files.getlist("file") or request.files.getlist("entry_file")
        if uploads:
            parts, prefix = _folder(conn, owner, row)
            saved, rejected = record_files.save_uploads(uploads, parts, prefix,
                                                        root=db.attachments_root(conn))
            if saved:
                record_files.attach(conn, owner, owner_id, saved, spec["category"])
                db.audit(conn, session["user"]["username"], "upload", spec["table"], owner_id,
                         "files=%d" % len(saved))
                conn.commit()
    items = record_files.for_owner(conn, owner, owner_id)
    conn.close()
    return jsonify({"ok": True,
                    "rejected": [{"name": item["name"], "reason": item["reason"]}
                                 for item in rejected],
                    "files": [{"id": item["id"], "name": item["original_name"],
                               "url": url_for("employees.download_file", file_id=item["id"]),
                               "view_url": url_for("employees.view_file", file_id=item["id"]),
                               "kind": item["kind_label"], "size": item["size_text"]}
                              for item in items]})
