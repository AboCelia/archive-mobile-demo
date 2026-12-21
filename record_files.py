"""مرفقات المعاملات والقرارات: أكتر من ملف في الحفظ الواحد.

نفس قواعد مكتبة النماذج: صور وPDF وWord وExcel، 25 ميجا للملف الواحد. كل ملف
بياخد اسم تخزين فريد، فمفيش ملف بيستبدل ملف تاني بنفس الاسم. في الدفعة متعددة
الموظفين الملفات بتتخزن مرة واحدة وتتربط بكل سجل اتسجل.

حذف مرفق من سجل بيشيل الربط بس، والملف بيتشال من القرص لو مفيش سجل تاني بيشاور
عليه. ونفس القاعدة بتشتغل لما سجل كامل بيتحذف.
"""
import hashlib
import os
import re
import shutil
import uuid

import db
from views_forms import MAX_BYTES, KIND_LABELS, human_size, kind_of, mime_for, safe_name

__all__ = ["MAX_BYTES", "save_uploads", "save_batch", "copy_into", "verify_copy",
           "attach", "for_owner", "counts", "delete_row", "purge_owner", "limits_text",
           "copy_from_folder"]

OWNER_TYPES = {"transactions": "transaction", "decisions": "decision"}


NO_CODE = "_بدون-كود"
NO_DEPARTMENT = "_بدون-قسم"
NO_DATE = "_بدون-تاريخ"


def _clean_part(text, fallback):
    """اسم مجلد آمن: حروف عربي/إنجليزي وأرقام ومسافة و- و_، وبس."""
    text = (text or "").strip()
    text = re.sub(r"[\\/:*?\"<>|]", "_", text)
    text = re.sub(r"\s+", " ", text).strip(" .")
    text = text[:60].strip(" .")
    return text or fallback


def folder_parts(code, department, when):
    """مجلد الملف: كود الموظف، ثم القسم/الموضوع، ثم التاريخ (DD-MM-YYYY زي ملفه).

    القيم الناقصة بتاخد مجلدًا صريحًا (_بدون-كود / _بدون-قسم / _بدون-تاريخ) بدل ما
    الملف يتكدس في الجذر أو يختفي.
    """
    return [_clean_part(code, NO_CODE), _clean_part(department, NO_DEPARTMENT),
            _clean_part(when, NO_DATE)]


def display_date(value):
    """التاريخ في مجلد الملف بصيغة DD-MM-YYYY، ولو مش معروف يرجع None."""
    import datetime
    text = str(value or "").strip()[:10]
    for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y"):
        try:
            return datetime.datetime.strptime(text, fmt).strftime("%d-%m-%Y")
        except ValueError:
            continue
    return None


def _unique_path(folder, stem, ext):
    """اسم ملف فريد داخل مجلده: الاسم، ولو موجود (1) (2)... — مفيش استبدال لملف."""
    candidate = "%s.%s" % (stem, ext) if ext else stem
    counter = 0
    while os.path.exists(os.path.join(folder, candidate)):
        counter += 1
        candidate = "%s(%d).%s" % (stem, counter, ext) if ext else "%s(%d)" % (stem, counter)
    return candidate


def limits_text():
    """نص الحدود اللي بيتعرض للمستخدم جنب خانة الرفع."""
    return ("صور (jpg / png / gif / webp) أو PDF أو Word أو Excel — %d ميجا للملف الواحد،"
            " وأكتر من ملف في المرة الواحدة." % (MAX_BYTES // (1024 * 1024)))


def save_uploads(uploads, parts=None, name_prefix="", root=None):
    """يحفظ الملفات السليمة مرة واحدة داخل مجلدها. يرجع (المحفوظ، المرفوض).

    parts: أجزاء المجلد (كود، قسم، تاريخ). الاسم على القرص = <البادئة>_<الاسم الأصلي>،
    ولو الاسم موجود في نفس المجلد بيتضاف (1) (2) — فمفيش ملف بيستبدل ملف.
    """
    saved, rejected = [], []
    root = root or db.attachments_root()
    parts = parts or [NO_CODE, NO_DEPARTMENT, NO_DATE]
    folder = os.path.join(root, *parts)
    os.makedirs(folder, exist_ok=True)
    for upload in uploads or []:
        if not upload or not upload.filename:
            continue
        kind, ext = kind_of(upload.filename)
        if kind is None:
            rejected.append({"name": safe_name(upload.filename), "reason": "نوع غير مسموح"})
            continue
        data = upload.read()
        if not data:
            rejected.append({"name": safe_name(upload.filename), "reason": "ملف فاضي"})
            continue
        if len(data) > MAX_BYTES:
            rejected.append({"name": safe_name(upload.filename),
                             "reason": "أكبر من %d ميجا" % (MAX_BYTES // (1024 * 1024))})
            continue
        original = safe_name(upload.filename)
        stem = os.path.splitext(original)[0] or "ملف"
        prefix = _clean_part(name_prefix, "")
        stem = _clean_part("%s_%s" % (prefix, stem) if prefix else stem, stem) or "ملف"
        stored = _unique_path(folder, stem, ext)
        with open(os.path.join(folder, stored), "wb") as handle:
            handle.write(data)
        rel_path = "/".join(parts + [stored])
        saved.append({"stored_name": stored, "original_name": original,
                      "rel_path": rel_path, "kind": kind, "size": len(data)})
    return saved, rejected


def _sha256(path):
    digest = hashlib.sha256()
    with open(path, "rb") as handle:
        for block in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


def verify_copy(source, target):
    """يتأكد إن النسخة اتكتبت صح: نفس الحجم ونفس البصمة. لو أي حاجة مش مطابقة يرفض."""
    try:
        if os.path.getsize(source) != os.path.getsize(target):
            return False
        return _sha256(source) == _sha256(target)
    except OSError:
        return False


def copy_into(item, parts, name_prefix="", root=None, source_path=None):
    """ينسخ ملفًا محفوظًا لمجلد موظف تاني بنفس نظام الموظف الواحد.

    الاسم على القرص = <البادئة>_<الاسم الأصلي>، ولو موجود (1) (2) — مفيش استبدال.
    بيرجع عنصرًا جديدًا بمساره الجديد، أو None لو المصدر مش موجود.
    """
    root = root or db.attachments_root()
    source = source_path or os.path.join(root, *(item.get("rel_path") or item["stored_name"]).split("/"))
    if not os.path.exists(source):
        return None
    folder = os.path.join(root, *parts)
    os.makedirs(folder, exist_ok=True)
    original = item.get("original_name") or item["stored_name"]
    stem, ext = os.path.splitext(original)
    stem = stem or "ملف"
    prefix = _clean_part(name_prefix, "")
    stem = _clean_part("%s_%s" % (prefix, stem) if prefix else stem, stem) or "ملف"
    ext = (ext or "").lstrip(".").lower()
    stored = _unique_path(folder, stem, ext)
    target = os.path.join(folder, stored)
    shutil.copyfile(source, target)
    if not verify_copy(source, target):
        try:
            os.remove(target)
        except OSError:
            pass
        return None
    new_item = dict(item)
    new_item.update({"stored_name": stored, "rel_path": "/".join(list(parts) + [stored])})
    return new_item


def save_batch(uploads, targets, name_prefix="", root=None):
    """الدفعة متعددة الموظفين: الملف يتقرأ مرة واحدة، وكل موظف ياخد نسخته في مجلده.

    targets: قائمة (المفتاح، أجزاء المجلد) — المفتاح بيرجع مع النسخ عشان كل سجل
    يربط نسخته هو. المجلد المؤقت بيتشال بعد النسخ.
    """
    root = root or db.attachments_root()
    staging = os.path.join(root, "_دفعة", "staging-%s" % uuid.uuid4().hex)
    saved, rejected = save_uploads(uploads, ["_دفعة", os.path.basename(staging)],
                                   name_prefix, root=root)
    per_target = {}
    try:
        for key, parts in targets or []:
            copies = []
            for item in saved:
                source = os.path.join(root, *(item["rel_path"]).split("/"))
                copied = copy_into(item, parts, name_prefix, root=root, source_path=source)
                if copied is not None:
                    copies.append(copied)
            per_target[key] = copies
    finally:
        shutil.rmtree(staging, ignore_errors=True)
        parent = os.path.dirname(staging)
        try:
            os.rmdir(parent)          # مجلد _دفعة يتشال لو فضل فاضي
        except OSError:
            pass
    return per_target, rejected


def copy_from_folder(source_root, rows, root=None, delete_original=False, verify=None):
    """ينسخ ملفات من مجلد قديم (مسار الأكسس) لمكانها في مجلد المرفقات.

    rows: قائمة عناصر فيها original_path (المسار القديم) وrel_path (مكان الحفظ).
    الملف بيتنسخ ويتحقق منه، والأصل ما بيتحذفش لو النسخ أو التحقق فشل.
    بيرجع (copied، missing، failed، deleted).
    """
    root = root or db.attachments_root()
    copied, missing, failed, deleted = [], [], [], []
    for row in rows or []:
        original = (row.get("original_path") or "").strip()
        rel = (row.get("rel_path") or "").strip()
        if not original or not rel:
            failed.append({"original_path": original, "rel_path": rel, "reason": "مسار ناقص"})
            continue
        if not os.path.exists(original):
            missing.append({"original_path": original, "rel_path": rel})
            continue
        target = os.path.join(root, *rel.split("/"))
        os.makedirs(os.path.dirname(target), exist_ok=True)
        try:
            if not os.path.exists(target):
                shutil.copyfile(original, target)
            ok = verify_copy(original, target) if verify is None else bool(verify(original, target))
        except OSError as exc:
            failed.append({"original_path": original, "rel_path": rel, "reason": str(exc)})
            continue
        if not ok:
            failed.append({"original_path": original, "rel_path": rel,
                           "reason": "النسخة مش مطابقة للأصل"})
            continue
        copied.append({"original_path": original, "rel_path": rel})
        if delete_original:
            try:
                os.remove(original)
                deleted.append({"original_path": original, "rel_path": rel})
            except OSError as exc:
                failed.append({"original_path": original, "rel_path": rel,
                               "reason": "النسخة اتحفظت بس الأصل مااتحذفش: %s" % exc})
    return {"copied": copied, "missing": missing, "failed": failed, "deleted": deleted}


def attach(conn, owner_type, owner_id, saved, category="مرفق", note=""):
    """يربط الملفات المحفوظة بسجل. نفس الملف ممكن يتربط بأكتر من سجل (دفعة).

    الملف اللي مش موجود على القرص ما بيتسجلش مرفقًا محفوظًا — بيرجع في «missing»
    عشان الشاشة تقول للمستخدم إنه مش موجود بدل ما تدّي إحساس كاذب بالحفظ.
    """
    root = db.attachments_root(conn)
    attached, missing = 0, []
    for item in saved or []:
        rel = item.get("rel_path") or item["stored_name"]
        path = os.path.join(root, *rel.split("/"))
        if not os.path.exists(path):
            missing.append(item.get("original_name") or item.get("stored_name") or "")
            continue
        conn.execute(
            "INSERT INTO files(owner_type, owner_id, category, original_name, stored_name,"
            " rel_path, note, added_at) VALUES(?,?,?,?,?,?,?,?)",
            (owner_type, owner_id, category, item["original_name"], item["stored_name"],
             rel, note, db.now()))
        attached += 1
    return {"attached": attached, "missing": missing}


def resolve(row, root=None):
    """مسار الملف على القرص من المسار النسبي المخزَّن، مع رجوع للملفات القديمة.

    الملفات القديمة اتخزنت في جذر data/files باسم واحد، فلو مفيش rel_path أو المسار
    الجديد مش موجود بنجرب الاسم المسطّح — فمفيش لينك قديم بيتكسر.
    """
    root = root or db.attachments_root()
    rel = (row["rel_path"] if "rel_path" in row.keys() else "") or ""
    name = row["stored_name"] or ""
    candidates = []
    if rel:
        candidates.append(os.path.join(root, *rel.split("/")))
    if name:
        candidates.append(os.path.join(root, name))
    for path in candidates:
        if path and os.path.exists(path):
            return path
    return candidates[0] if candidates else ""


_MAGIC = ((b"\xff\xd8\xff", "image/jpeg"), (b"\x89PNG\r\n\x1a\n", "image/png"),
          (b"GIF8", "image/gif"), (b"BM", "image/bmp"),
          (b"II*\x00", "image/tiff"), (b"MM\x00*", "image/tiff"),
          (b"%PDF", "application/pdf"))


def sniff_mime(path):
    """نوع الملف من أول بايتاته — أسماء الأكسس كتير منها من غير امتداد،
    والامتداد الغلط بيخلي المتصفح يعرض أيقونة مكسورة بدل الصورة."""
    try:
        with open(path, "rb") as handle:
            head = handle.read(16)
    except OSError:
        return ""
    for magic, mime in _MAGIC:
        if head.startswith(magic):
            return mime
    return ""


def mime_for_path(path, name=""):
    """mimetype للعرض: من محتوى الملف، وبعدين من امتداد المسار، وبعدين الاسم."""
    sniffed = sniff_mime(path or "")
    if sniffed:
        return sniffed
    for candidate in (os.path.basename(path or ""), name or ""):
        if candidate and "." in candidate:
            mime = mime_for("", candidate)
            if mime and mime != "application/octet-stream":
                return mime
    return "application/octet-stream"


def kind_for_path(path, name=""):
    """نوع الملف (صورة/PDF/…) من المسار الحقيقي لو الاسم مخزَّن من غير امتداد."""
    mime = mime_for_path(path, name)
    if mime.startswith("image/"):
        return "image", mime.rsplit("/", 1)[-1]
    if mime == "application/pdf":
        return "pdf", "pdf"
    return None, ""


def _describe(row, root=None):
    item = dict(row)
    path = resolve(row, root)
    exists = os.path.exists(path)
    try:
        size = os.path.getsize(path) if exists else 0
    except OSError:
        size = 0
    kind, _ext = kind_of(item.get("original_name") or item["stored_name"])
    if not kind and exists:
        kind, _ext = kind_for_path(path, item.get("original_name") or "")
    item.update({"kind": kind or "", "kind_label": KIND_LABELS.get(kind, "ملف"),
                 "size_bytes": size, "size_text": human_size(size) if exists else "—",
                 "inline": kind in ("image", "pdf"), "exists": exists})
    return item


def for_owner(conn, owner_type, owner_id):
    """مرفقات سجل واحد، بوصف النوع والحجم وحالة الملف على القرص."""
    rows = conn.execute("SELECT * FROM files WHERE owner_type=? AND owner_id=? ORDER BY id",
                        (owner_type, owner_id)).fetchall()
    root = db.attachments_root(conn)
    return [_describe(row, root) for row in rows]


def counts(conn, owner_type, ids):
    """عدد المرفقات لكل سجل، لصفوف القائمة."""
    ids = [item for item in ids or []]
    if not ids:
        return {}
    marks = ",".join("?" for _ in ids)
    return {row["owner_id"]: row["c"] for row in conn.execute(
        "SELECT owner_id, COUNT(*) c FROM files WHERE owner_type=? AND owner_id IN (%s)"
        " GROUP BY owner_id" % marks, [owner_type] + list(ids))}


def delete_row(conn, file_id):
    """يحذف ربط ملف بسجل. الملف من القرص بيتشال لو مفيش سجل تاني بيشاور عليه."""
    row = conn.execute("SELECT * FROM files WHERE id=?", (file_id,)).fetchone()
    if row is None:
        return False
    path = resolve(row, db.attachments_root(conn))
    conn.execute("DELETE FROM files WHERE id=?", (file_id,))
    still_used = conn.execute(
        "SELECT COUNT(*) c FROM files WHERE stored_name=? AND COALESCE(rel_path, '')=?",
        (row["stored_name"], (row["rel_path"] or "") if "rel_path" in row.keys() else "")).fetchone()["c"]
    if not still_used and os.path.exists(path):
        try:
            os.remove(path)
        except OSError:
            pass
    return True


def purge_owner(conn, owner_type, owner_id):
    """قبل حذف سجل: يشيل صفوف مرفقاته، والملفات المشتركة تفضل لسجلاتها التانية."""
    ids = [row["id"] for row in conn.execute(
        "SELECT id FROM files WHERE owner_type=? AND owner_id=?", (owner_type, owner_id))]
    for file_id in ids:
        delete_row(conn, file_id)
    return len(ids)
