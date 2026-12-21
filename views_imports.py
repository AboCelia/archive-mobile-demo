"""استيراد الحضور والحافز من Excel: معاينة أولًا، ثم إضافة الصفوف السليمة فقط."""
import os
import uuid

from flask import (Blueprint, current_app, flash, redirect, render_template,
                   request, session, url_for)

import archive_images
import db
import record_files
import imports_guard
import imports

bp = Blueprint("imports_ui", __name__)

TITLES = {
    "attendance": {"title": "استيراد الحضور", "singular": "سجل حضور",
                   "columns": "رقم_الأداء، الاســــــــــم، الجنس، الديانه، المنطقة، الموقع، حضور، انصراف، ملاحظات_حضور، من_تاريخ، الى_تاريخ"},
    "store_moves": {"title": "استيراد الحافز", "singular": "حركة حافز",
                    "columns": "idd_hafiz، name_hafiz، edara، elmanteka، elhafiz، hafiz_month"},
    "transactions": {"title": "استيراد المعاملات (tpl_entry)", "singular": "معاملة",
                     "columns": "id_fred، id، alersaal، IDD، nam_employ، manteka، "
                                "geha_alersaal، elqessm، from_date، almoda، interval، "
                                "end_date، Subject، note، answer، rqm_krara، date_answer، sarky"},
    "archive_images": {"title": "استيراد صور السجلات (Images)", "singular": "صورة",
                       "columns": "id، IDD، id2، path، alqesm"},
    "decisions": {"title": "استيراد القرارات (kararat)", "singular": "قرار",
                  "columns": "رقم الاداء، الاسم، نوع القرار، من تاريخ، الى تاريخ، ملاحظات، "
                             "رقم القرار، المنطقة"},
}


def _connect():
    return db.connect(current_app.config["DB_PATH"])


@bp.route("/import/<entity>")
def page(entity):
    if entity not in imports.TABLE_SPECS:
        return redirect(url_for("dashboard"))
    return render_template("import_table.html", entity=entity, info=TITLES[entity], preview=None)


@bp.route("/import/<entity>/preview", methods=["POST"])
@imports_guard.import_guard
def preview(entity):
    if entity not in imports.TABLE_SPECS:
        return redirect(url_for("dashboard"))
    upload = request.files.get("file")
    if not upload or not upload.filename:
        flash("اختر ملف Excel أولًا", "error")
        return redirect(url_for("imports_ui.page", entity=entity))
    token = uuid.uuid4().hex
    folder = os.path.join(db.DATA_DIR, "imports")
    os.makedirs(folder, exist_ok=True)
    path = os.path.join(folder, "%s_%s.xlsx" % (entity, token))
    upload.save(path)
    spec = imports.TABLE_SPECS[entity]
    records, unknown = imports.parse_table_workbook(path, spec)
    conn = _connect()
    ok, blocked = imports.classify_table(conn, records, spec)
    conn.close()
    return render_template("import_table.html", entity=entity, info=TITLES[entity], preview=True,
                           token=token, ok=ok, blocked=blocked, unknown=unknown, total=len(records))


@bp.route("/import/archive_images/report")
def image_report():
    """تقرير الاستيراد: صور مش مربوطة بسجل + زرار «اربط بسجل» ببحث برقم الأداء/رقم السجل."""
    q = (request.args.get("q") or "").strip()
    conn = _connect()
    numbers = archive_images.counts(conn)
    photos = archive_images.unlinked(conn, limit=300)
    records = []
    if q:
        like = "%" + q + "%"
        records = conn.execute(
            "SELECT id, entry_id, code, name, department, from_date FROM transactions"
            " WHERE TRIM(COALESCE(entry_id,''))=? OR code LIKE ? OR name LIKE ?"
            " ORDER BY id DESC LIMIT 20", (q, like, like)).fetchall()
        records = [dict(row) for row in records]
    conn.close()
    return render_template("import_images_report.html", info=TITLES["archive_images"],
                           numbers=numbers, photos=photos, q=q, records=records)


@bp.route("/import/archive_images/disk")
def image_disk_report():
    """تشخيص: كام صف، كام ملف موجود على القرص، كام مسار مسجَّل والملف مش موجود، وكام فولدر فاضي."""
    conn = _connect()
    report = archive_images.disk_report(conn)
    missing = archive_images.missing_rows(conn, limit=500)
    conn.close()
    return render_template("import_images_disk.html", info=TITLES["archive_images"],
                           report=report, missing=missing, plan=None, result=None)


@bp.route("/import/archive_images/disk/copy", methods=["GET", "POST"])
def image_disk_copy():
    """نسخ الملفات من مجلد قديم لمكانها في مجلد المرفقات، مع خيار حذف الأصل بعد النسخ."""
    source = (request.form.get("source_root") or request.args.get("source_root") or "").strip()
    delete_original = (request.form.get("delete_original") or "") in ("1", "on", "true")
    stage = request.form.get("stage") or ""
    conn = _connect()
    report = archive_images.disk_report(conn)
    plan = None
    result = None
    if stage == "preview":
        plan = archive_images.plan_copy(conn, source)
    elif stage == "run":
        plan = archive_images.plan_copy(conn, source)
        rows = [{"original_path": item["match"], "rel_path": item["rel_path"]}
                for item in plan["exact"] + plan["by_name"]]
        result = record_files.copy_from_folder(source, rows,
                                               root=db.attachments_root(conn),
                                               delete_original=delete_original)
        user = session["user"]["username"]
        for item in result["copied"]:
            db.audit(conn, user, "copy", "archive_files", 0,
                     "%s -> %s" % (item["original_path"], item["rel_path"]))
        for item in result["deleted"]:
            db.audit(conn, user, "delete_original", "archive_files", 0, item["original_path"])
        for item in result["failed"]:
            db.audit(conn, user, "copy_failed", "archive_files", 0,
                     "%s: %s" % (item["original_path"], item["reason"]))
        conn.commit()
        report = archive_images.disk_report(conn)
    conn.close()
    return render_template("import_images_disk.html", info=TITLES["archive_images"],
                           report=report, missing=[], plan=plan, result=result,
                           source=source, delete_original=delete_original)


@bp.route("/import/<entity>/confirm", methods=["POST"])
@imports_guard.import_guard
def confirm(entity):
    if entity not in imports.TABLE_SPECS:
        return redirect(url_for("dashboard"))
    token = request.form.get("token") or ""
    if not token or not token.isalnum():
        flash("جلسة استيراد غير صالحة", "error")
        return redirect(url_for("imports_ui.page", entity=entity))
    path = os.path.join(db.DATA_DIR, "imports", "%s_%s.xlsx" % (entity, token))
    if not os.path.exists(path):
        flash("ملف الاستيراد لم يعد موجودًا، أعد رفعه", "error")
        return redirect(url_for("imports_ui.page", entity=entity))
    spec = imports.TABLE_SPECS[entity]
    records, _unknown = imports.parse_table_workbook(path, spec)
    conn = _connect()
    ok, blocked = imports.classify_table(conn, records, spec)
    inserted = imports.insert_rows(conn, spec, ok)
    db.audit(conn, session["user"]["username"], "import", spec["table"], "",
             "inserted=%d blocked=%d" % (inserted, len(blocked)))
    conn.commit()
    conn.close()
    try:
        os.remove(path)
    except OSError:
        pass
    message = ("تمت إضافة %d صفًا. %d صفًا لم يُضف (مكرر أو ناقص أو موجود بالفعل)."
               % (inserted, len(blocked)))
    if entity == "archive_images":
        conn = _connect()
        archive_images.clear_index()          # صور جديدة: الفهرس يتجدد
        numbers = archive_images.counts(conn)
        disk = archive_images.disk_report(conn)   # على نفس الاتصال المفتوح — مقفولش قبله
        conn.close()
        message += (" الصور المربوطة بسجل: %d، الصور مش المربوطة: %d — شوف قايمة "
                    "«صور مش مربوطة بسجل» من صفحة الاستيراد."
                    % (numbers["linked"], numbers["unlinked"]))
        if disk["missing"]:
            message += (" و%d صورة ملفها مش موجود على القرص — شوف «مرفقات مش موجودة على القرص»."
                        % disk["missing"])
    flash(message, "ok")
    return redirect(url_for("crud.list_view", entity_name=entity))
