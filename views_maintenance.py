"""شاشة الصيانة: أحجام مجلدات البرنامج، وتنظيف آمن للي مش محتاج.

القاعدة اللي الشاشة ماشية عليها:
- **بيانات العمل ممنوعة**: archive.db و files و photos بتتعرض للعرض بس، ومفيش أي زر يمسها.
- **النسخ الاحتياطية للعرض بس** — البرنامج ما بيمسحش أي نسخة تلقائيًا ولا من الشاشة
  (قرار المستخدم ٢١/١٢: هو اللي بيمسح القديم بإيده من مجلد النسخ).
- اللي ينفع يتشال من هنا: ملفات الاستيراد المؤقتة القديمة بس (الاستيراد الناجح بيمسح
  ملفه بنفسه، فالمتبقي بقايا).
- قبل أي حذف: نسخة احتياطية، وتأكيد من المستخدم، وبعد الحذف بيقول اتحذف كام وفكّت كام.
"""
import os
import time

from flask import (Blueprint, current_app, flash, redirect, render_template, request,
                   session, url_for)

import backup
import db

bp = Blueprint("maintenance", __name__)

# ممنوع يتلمس — للعرض والتحذير بس
FORBIDDEN = ("archive.db", "files", "photos")

DEFAULT_IMPORT_HOURS = 24


def _connect():
    return db.connect(current_app.config["DB_PATH"])


def folder_size(path):
    """حجم مجلد أو ملف بالبايت — من غير تتبّع أي لينك."""
    if not path:
        return 0
    if os.path.isfile(path):
        try:
            return os.path.getsize(path)
        except OSError:
            return 0
    total = 0
    for root, _dirs, names in os.walk(path, followlinks=False):
        for name in names:
            try:
                total += os.path.getsize(os.path.join(root, name))
            except OSError:
                continue
    return total


def folder_count(path):
    count = 0
    if not path or not os.path.isdir(path):
        return 0
    for _root, _dirs, names in os.walk(path, followlinks=False):
        count += len(names)
    return count


def _backup_files(dest, subfolder=None):
    """نسخ القاعدة الموجودة في مجلد «بيانات» بالوجهة، الأحدث الأول."""
    folder = os.path.join(dest or "", subfolder or backup.DB_FOLDER)
    if not os.path.isdir(folder):
        return []
    out = []
    for name in sorted(os.listdir(folder), reverse=True):
        if not name.startswith("archive_") or not name.endswith(".db"):
            continue
        path = os.path.join(folder, name)
        try:
            stat = os.stat(path)
        except OSError:
            continue
        out.append({"name": name, "size": stat.st_size,
                    "when": time.strftime("%d-%m-%Y %H:%M", time.localtime(stat.st_mtime))})
    return out


def _import_files(hours):
    """ملفات الاستيراد المؤقتة الأقدم من عدد ساعات — الأقدم الأول."""
    folder = os.path.join(db.DATA_DIR, "imports")
    if not os.path.isdir(folder):
        return []
    limit = time.time() - hours * 3600
    out = []
    for name in sorted(os.listdir(folder)):
        path = os.path.join(folder, name)
        if not os.path.isfile(path):
            continue
        try:
            stat = os.stat(path)
        except OSError:
            continue
        if stat.st_mtime > limit:
            continue
        out.append({"name": name, "size": stat.st_size, "old": True,
                    "when": time.strftime("%d-%m-%Y %H:%M", time.localtime(stat.st_mtime))})
    return out


def _snapshot(conn):
    """أحجام كل حاجة في مكان واحد."""
    data_root = db.DATA_DIR
    files_root = db.attachments_root(conn)
    photos_root = db.photos_root(conn)
    dest = backup.destination(conn)
    items = [
        {"key": "db", "label": "قاعدة البيانات (archive.db)",
         "path": current_app.config["DB_PATH"], "bytes": folder_size(current_app.config["DB_PATH"]),
         "files": 1, "protected": True,
         "note": "كل بيانات العمل — ممنوع يتلمس"},
        {"key": "files", "label": "المرفقات (files)",
         "path": files_root, "bytes": folder_size(files_root),
         "files": folder_count(files_root), "protected": True,
         "note": "مستندات وصور مرتبطة بالسجلات — ممنوع تتلمس"},
        {"key": "photos", "label": "صور الموظفين (photos)",
         "path": photos_root, "bytes": folder_size(photos_root),
         "files": folder_count(photos_root), "protected": True,
         "note": "صور الموظفين — ممنوع تتلمس"},
        {"key": "imports", "label": "ملفات الاستيراد المؤقتة (imports)",
         "path": os.path.join(data_root, "imports"),
         "bytes": folder_size(os.path.join(data_root, "imports")),
         "files": folder_count(os.path.join(data_root, "imports")), "protected": False,
         "note": "ملفات الرفع المؤقتة — الاستيراد الناجح بيمسح ملفه، والباقي بقايا"},
        {"key": "backups", "label": "النسخ الاحتياطية (backups)",
         "path": dest, "bytes": folder_size(dest),
         "files": folder_count(dest), "protected": False,
         "note": "نسخ القاعدة بتواريخها — آخر عدد بس اللي بيتحفظ"},
    ]
    total = sum(item["bytes"] for item in items)
    return items, total


@bp.route("/maintenance")
def index():
    conn = _connect()
    try:
        items, total = _snapshot(conn)
        dest = backup.destination(conn)
        status = backup.status(conn)
        files_root = db.attachments_root(conn)
        db_path = current_app.config["DB_PATH"]
    finally:
        conn.close()
    try:
        hours = max(int(request.args.get("hours") or DEFAULT_IMPORT_HOURS), 1)
    except ValueError:
        hours = DEFAULT_IMPORT_HOURS
    backups = _backup_files(dest)
    fallback_dir = backup.fallback_folder()
    fallback = _backup_files(fallback_dir)
    imports = _import_files(hours)
    return render_template(
        "maintenance.html", items=items, total=total, backups=backups, imports=imports,
        fallback=fallback, fallback_dir=fallback_dir,
        fallback_bytes=sum(item["size"] for item in fallback),
        actions=backup.list_backups(dest, backup.ACTIONS_FOLDER),
        hours=hours, dest=dest, status=status, db_path=db_path,
        files_root=files_root, forbidden=FORBIDDEN,
        backups_bytes=sum(item["size"] for item in backups),
        imports_bytes=sum(item["size"] for item in imports))


def _guard():
    """الحذف للإدارة بس — ومحتاج تأكيد من المستخدم."""
    if not session.get("user"):
        return "لازم تسجل دخول الأول"
    user = session["user"]
    if user.get("role") not in ("admin", "manager") and not user.get("can_edit"):
        return "الحذف من شاشة الصيانة للإدارة بس"
    if (request.form.get("confirm") or "").strip() != "1":
        return "لازم تعلّم «أوافق على الحذف» الأول"
    return None


def _before_delete(conn, label):
    """نسخة احتياطية قبل الحذف — عشان الحذف يبقى رجوعه ممكن."""
    root = db.attachments_root(conn)
    report = backup.run_auto(conn, current_app.config["DB_PATH"], root, kind=label)
    return report


@bp.route("/maintenance/clean-imports", methods=["POST"])
def clean_imports():
    problem = _guard()
    if problem:
        flash(problem, "error")
        return redirect(url_for("maintenance.index", hours=request.form.get("hours") or ""))
    try:
        hours = max(int(request.form.get("hours") or DEFAULT_IMPORT_HOURS), 1)
    except ValueError:
        hours = DEFAULT_IMPORT_HOURS
    folder = os.path.join(db.DATA_DIR, "imports")
    targets = _import_files(hours)
    if not targets:
        flash("مفيش ملفات استيراد مؤقتة أقدم من %d ساعة — مفيش حاجة اتحذفت." % hours, "ok")
        return redirect(url_for("maintenance.index", hours=hours))
    conn = _connect()
    try:
        report = _before_delete(conn, "قبل تنظيف الاستيراد")
        if report is not None and not report.get("ok"):
            flash("النسخة الاحتياطية قبل الحذف ما تمتش (%s) — مفيش حذف."
                  % report.get("message", ""), "error")
            conn.close()
            return redirect(url_for("maintenance.index", hours=hours))
        deleted, freed = 0, 0
        for item in targets:
            path = os.path.join(folder, item["name"])
            try:
                freed += os.path.getsize(path)
                os.remove(path)
                deleted += 1
            except OSError:
                continue
        db.audit(conn, session["user"]["username"], "delete", "imports", folder,
                 "deleted=%d freed=%d hours=%d" % (deleted, freed, hours))
        conn.commit()
    finally:
        conn.close()
    flash("اتحذف %d ملف استيراد مؤقت وفكّت %s." % (deleted, backup.human_size(freed)), "ok")
    return redirect(url_for("maintenance.index", hours=hours))
