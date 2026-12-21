"""صور الموظف القديمة (جدول Images في الأكسس): عرض وتنزيل.

جدول الصور في الأكسس فيه رقم الأداء والقسم والمسار — مفيش معرف مستند،
فالصور بتتعرض على الموظف، وما بنقولش إنها مربوطة بمستند معيّن.
"""
import os

import db
import record_files


_INDEX_CACHE = {"root": None, "map": {}}


def _name_index(root):
    """فهرس اسم الملف → مساره جوه مجلد المرفقات (بحث متكرر في كل المجلدات الفرعية)."""
    root = os.path.abspath(root) if root else ""
    if not root or not os.path.isdir(root):
        return {}
    if _INDEX_CACHE["root"] == root and _INDEX_CACHE["map"]:
        return _INDEX_CACHE["map"]
    index = {}
    for folder, _dirs, files in os.walk(root):
        for name in files:
            index.setdefault(name.lower(), os.path.join(folder, name))
    _INDEX_CACHE["root"] = root
    _INDEX_CACHE["map"] = index
    return index


def clear_index():
    _INDEX_CACHE["root"] = None
    _INDEX_CACHE["map"] = {}


def _archive_root(conn):
    """مجلد صور الأكسس الأصلي (زي D:\\tanfizya) — من الإعدادات، مش تخمين."""
    try:
        return (db.get_setting(conn, "archive_root", "") or "").strip()
    except Exception:                 # noqa: BLE001
        return ""


def _candidates(row, root, extra_root=""):
    """كل المسارات اللي ندوّر فيها على الملف، بالترتيب اللي اتفق عليه.

    ١) المسار الكامل زي ما هو في الأكسس.
    ٢) المسار النسبي جوه مجلد المرفقات.
    ٣) اسم الملف بس جوه مجلد المرفقات (بحث متكرر في كل المجلدات الفرعية، مش حساس
       للحروف) — آخر حل، لأنه ممكن يلاقي ملف تاني بنفس الاسم في مجلد تاني.
    ٤) نفس المسار النسبي جوه مجلد الأكسس المحدد في الإعدادات (لو متسجل).
    """
    rel = (row["rel_path"] or "").strip().replace("\\", "/")
    original = (row["path_original"] or "").strip().replace("\\", "/")
    name = original.rsplit("/", 1)[-1] if original else ""
    if not name and rel:
        name = rel.rsplit("/", 1)[-1]
    candidates = []
    if original:
        candidates.append(original)
    if rel:
        candidates.append(os.path.join(root, *rel.split("/")))
    if name:
        # البحث بالاسم آخر حل: ممكن يلاقي ملف تاني بنفس الاسم في مجلد تاني
        found = _name_index(root).get(name.lower())
        if found:
            candidates.append(found)
    if extra_root:
        if rel:
            candidates.append(os.path.join(extra_root, *rel.split("/")))
        if name:
            candidates.append(os.path.join(extra_root, name))
    seen, ordered = set(), []
    for path in candidates:
        path = os.path.normpath(path) if path else ""
        if path and path not in seen:
            seen.add(path)
            ordered.append(path)
    return ordered


def _resolve(row, root, extra_root=""):
    """مسار الملف على القرص: النسبي، ثم الأصلي، ثم مجلد الأكسس المحدد في الإعدادات."""
    for path in _candidates(row, root, extra_root):
        if os.path.isfile(path):
            return path
    return ""

def for_employee(conn, code):
    """صور الموظف: كل صف في جدول الصور، مع حالته على القرص."""
    code = (code or "").strip()
    if not code:
        return []
    rows = conn.execute(
        "SELECT * FROM archive_files WHERE TRIM(COALESCE(employee_code,''))=?"
        " ORDER BY COALESCE(department,''), id", (code,)).fetchall()
    root = db.attachments_root(conn)
    extra_root = _archive_root(conn)
    items = []
    for row in rows:
        path = _resolve(row, root, extra_root)
        name = row["file_name"] or (row["path_original"] or "").rsplit("\\", 1)[-1].rsplit("/", 1)[-1]
        kind, _ext = record_files.kind_of(name or "")
        if not kind and path:
            kind, _ext = record_files.kind_for_path(path, name or "")
        size = os.path.getsize(path) if path else 0
        items.append({"id": row["id"], "name": name or "صورة", "department": row["department"] or "",
                      "path_original": row["path_original"] or "", "exists": bool(path),
                      "path": path, "tried": _candidates(row, root, extra_root),
                      "kind": kind or "", "size_text": record_files.human_size(size) if path else "—"})
    return items


def for_record(conn, record):
    """صور سجل واحد: نفس رقم السجل + نفس رقم الأداء + نفس القسم — من غير تخمين.

    المفتاح اللي في ملف الأكسس: images.id2 = tpl_entry.id، مع IDD (رقم الأداء)
    و alqesm (القسم). لو رقم السجل مش محفوظ، بنرجّع قايمة فاضية مش تخمين.
    """
    if record is None:
        return []
    entry_id = str(record["entry_id"] or "").strip() if "entry_id" in record.keys() else ""
    code = str((record["code"] if "code" in record.keys() else record["employee_code"]) or "").strip()
    department = str(record["department"] or "").strip() if "department" in record.keys() else ""
    if not entry_id:
        return []
    rows = conn.execute(
        "SELECT * FROM archive_files WHERE TRIM(COALESCE(record_source_id,''))=?"
        " AND TRIM(COALESCE(employee_code,''))=?", (entry_id, code)).fetchall()
    root = db.attachments_root(conn)
    extra_root = _archive_root(conn)
    items = []
    for row in rows:
        if department and (row["department"] or "").strip() and \
                (row["department"] or "").strip() != department:
            continue                      # القسم مختلف: مش صورة السجل ده
        path = _resolve(row, root, extra_root)
        name = row["file_name"] or (row["path_original"] or "").rsplit("\\", 1)[-1].rsplit("/", 1)[-1]
        kind, _ext = record_files.kind_of(name or "")
        if not kind and path:
            kind, _ext = record_files.kind_for_path(path, name or "")
        size = os.path.getsize(path) if path else 0
        items.append({"id": row["id"], "name": name or "صورة",
                      "department": row["department"] or "", "exists": bool(path),
                      "path": path, "tried": _candidates(row, root, extra_root),
                      "kind": kind or "", "size_text": record_files.human_size(size) if path else "—",
                      "path_original": row["path_original"] or ""})
    return items


def unlinked_for_employee(conn, code, limit=200):
    """صور الموظف اللي ملهاش سجل مربوط — تتعرض بقايمة عشان يربطها بإيده."""
    code = (code or "").strip()
    if not code:
        return []
    rows = conn.execute(
        "SELECT * FROM archive_files WHERE TRIM(COALESCE(employee_code,''))=?"
        " AND (TRIM(COALESCE(record_source_id,''))=''"
        "      OR TRIM(COALESCE(record_source_id,'')) NOT IN"
        "      (SELECT TRIM(COALESCE(entry_id,'')) FROM transactions"
        "       WHERE TRIM(COALESCE(entry_id,''))<>''))"
        " ORDER BY COALESCE(department,''), id LIMIT ?", (code, limit)).fetchall()
    root = db.attachments_root(conn)
    extra_root = _archive_root(conn)
    items = []
    for row in rows:
        path = _resolve(row, root)
        items.append({"id": row["id"], "name": row["file_name"] or "", "exists": bool(path),
                      "department": row["department"] or "", "record_source_id": row["record_source_id"] or "",
                      "path_original": row["path_original"] or ""})
    return items


def link_to_record(conn, file_id, entry_id, user, code=""):
    """ربط يدوي لصورة بسجل — بيتسجّل في سجل النشاط وبيتعلّم إنه يدوي."""
    entry_id = str(entry_id or "").strip()
    if not entry_id:
        return False, "اكتب رقم السجل"
    row = conn.execute("SELECT * FROM archive_files WHERE id=?", (file_id,)).fetchone()
    if row is None:
        return False, "الصورة غير موجودة"
    record = conn.execute("SELECT * FROM transactions WHERE TRIM(COALESCE(entry_id,''))=?"
                          " LIMIT 1", (entry_id,)).fetchone()
    if record is None:
        return False, "مفيش سجل بالرقم ده"
    if code and (record["code"] or "").strip() != code.strip():
        return False, "السجل ده لموظف تاني (رقم الأداء مختلف)"
    conn.execute("UPDATE archive_files SET record_source_id=?, link_manual=1 WHERE id=?",
                 (entry_id, file_id))
    db.audit(conn, user, "link", "archive_files", file_id,
             "record=%s manual=1" % entry_id)
    return True, "اتربطت بالسجل %s" % entry_id


def unlinked(conn, limit=50):
    """صور مش مربوطة بسجل: رقم السجل فاضي أو مفيش سجل مطابق — للتقارير."""
    rows = conn.execute(
        "SELECT * FROM archive_files WHERE TRIM(COALESCE(record_source_id,''))=''"
        " OR TRIM(COALESCE(record_source_id,'')) NOT IN"
        " (SELECT TRIM(COALESCE(entry_id,'')) FROM transactions"
        "  WHERE TRIM(COALESCE(entry_id,''))<>'') LIMIT ?", (limit,)).fetchall()
    return [{"id": row["id"], "name": row["file_name"] or "", "employee_code": row["employee_code"],
             "department": row["department"], "record_source_id": row["record_source_id"]}
            for row in rows]


def counts(conn):
    """أرقام تقرير الاستيراد: كام صورة، كام مربوطة، وكام مش مربوطة وليه."""
    total = conn.execute("SELECT COUNT(*) AS c FROM archive_files").fetchone()["c"]
    no_id2 = conn.execute(
        "SELECT COUNT(*) AS c FROM archive_files"
        " WHERE TRIM(COALESCE(record_source_id,''))=''").fetchone()["c"]
    linked = conn.execute(
        "SELECT COUNT(*) AS c FROM archive_files"
        " WHERE TRIM(COALESCE(record_source_id,''))<>''"
        " AND TRIM(record_source_id) IN (SELECT TRIM(entry_id) FROM transactions"
        "  WHERE TRIM(COALESCE(entry_id,''))<>'')").fetchone()["c"]
    no_record = total - linked - no_id2
    manual = conn.execute(
        "SELECT COUNT(*) AS c FROM archive_files WHERE link_manual=1").fetchone()["c"]
    return {"total": total, "linked": linked, "no_id2": no_id2,
            "no_record": no_record, "unlinked": no_id2 + no_record, "manual": manual}


def app_path(row, root):
    """مكان الملف جوه مجلد مرفقات البرنامج (مش المسار القديم على الأسطوانة)."""
    rel = (row["rel_path"] or "").strip()
    if not rel:
        return ""
    path = os.path.join(root, *rel.split("/"))
    return path if os.path.isfile(path) else ""


def missing_rows(conn, limit=5000):
    """الصور اللي ملفها مش موجود جوه مجلد مرفقات البرنامج.

    لو الملف موجود على المسار القديم بس (D:\tanfizya...) فده «لسه مااتنسخش»،
    وبيتعرض في التقرير بنفس المسار الأصلي عشان يتنسخ أو يترفع.
    """
    root = db.attachments_root(conn)
    extra_root = _archive_root(conn)
    rows = conn.execute("SELECT * FROM archive_files ORDER BY COALESCE(employee_code,''), id"
                        ).fetchall()
    out = []
    for row in rows:
        if app_path(row, root):
            continue
        original = (row["path_original"] or "").strip().replace(chr(92), "/")
        out.append({"id": row["id"], "employee_code": row["employee_code"] or "",
                    "department": row["department"] or "",
                    "path_original": row["path_original"] or "",
                    "rel_path": row["rel_path"] or "",
                    "record_source_id": row["record_source_id"] or "",
                    "exists_original": bool(original and os.path.isfile(original))})
        if len(out) >= limit:
            break
    return out


def empty_folders(root):
    """فولدرات في مجلد المرفقات مفيهاش أي ملف — أثر الشجرة اللي اتعملت من غير نسخ."""
    empty = []
    for folder, _dirs, files in os.walk(root):
        if files:
            continue
        if os.path.abspath(folder) == os.path.abspath(root):
            continue
        empty.append(os.path.relpath(folder, root).replace(os.sep, "/"))
    return sorted(empty)


def disk_report(conn):
    """تقرير التشخيص: كام صف، كام ملف موجود، كام مش موجود، وكام فولدر فاضي."""
    root = db.attachments_root(conn)
    extra_root = _archive_root(conn)
    rows = conn.execute("SELECT * FROM archive_files").fetchall()
    found = 0
    for row in rows:
        if app_path(row, root):
            found += 1
    pending = missing_rows(conn, limit=len(rows) + 1)
    legacy = sum(1 for item in pending if item["exists_original"])
    empties = empty_folders(root)
    return {"root": root, "rows": len(rows), "found": found,
            "missing": len(rows) - found, "legacy_only": legacy,
            "nowhere": len(rows) - found - legacy,
            "empty_folders": len(empties), "empty_examples": empties[:20]}


def _tail(path):
    """ذيل المسار بعد حرف الاسطوانة: D:\tanfizya\images\a.jpg → tanfizya/images/a.jpg"""
    text = (path or "").replace(chr(92), "/")
    parts = [part for part in text.split("/") if part]
    if parts and len(parts[0]) == 2 and parts[0][1] == ":":
        parts = parts[1:]
    return "/".join(parts)


def plan_copy(conn, source_root, limit=5000):
    """يخطط نسخ الملفات الناقصة من مجلد قديم: مطابقة بالمسار أو بالاسم لو وحيد."""
    source_root = (source_root or "").strip().strip('"')
    plan = {"source_root": source_root, "rows": 0, "exact": [], "by_name": [],
            "ambiguous": [], "not_found": [], "source_ok": bool(source_root and
                                                               os.path.isdir(source_root))}
    index = {}
    if plan["source_ok"]:
        for folder, _dirs, files in os.walk(source_root):
            for name in files:
                index.setdefault(name, []).append(os.path.join(folder, name))
    for row in missing_rows(conn, limit=limit):
        plan["rows"] += 1
        if not row.get("rel_path"):
            name = (row.get("path_original") or "").replace(chr(92), "/").rsplit("/", 1)[-1]
            row["rel_path"] = "/".join(part for part in
                                       (record_files._clean_part(row.get("employee_code"), "_بدون-كود"),
                                        record_files._clean_part(row.get("department"), "_بدون-قسم"),
                                        record_files._clean_part(name, "ملف")) if part)
        original = row["path_original"]
        candidate = ""
        if original and os.path.exists(original):
            candidate = original
        elif plan["source_ok"]:
            tail = _tail(original)
            if tail:
                direct = os.path.join(source_root, *tail.split("/"))
                if os.path.exists(direct):
                    candidate = direct
        if candidate:
            plan["exact"].append(dict(row, match=candidate))
            continue
        name = (original.replace(chr(92), "/").rsplit("/", 1)[-1]) if original else ""
        hits = index.get(name) or []
        if len(hits) == 1:
            plan["by_name"].append(dict(row, match=hits[0]))
        elif len(hits) > 1:
            plan["ambiguous"].append(dict(row, matches=hits[:5]))
        else:
            plan["not_found"].append(row)
    plan["ready"] = len(plan["exact"]) + len(plan["by_name"])
    return plan


def path_for(conn, file_id):
    row = conn.execute("SELECT * FROM archive_files WHERE id=?", (file_id,)).fetchone()
    if row is None:
        return None, ""
    path = _resolve(row, db.attachments_root(conn), _archive_root(conn))
    name = row["file_name"] or (row["path_original"] or "").rsplit("\\", 1)[-1]
    return (path or None), (name or "image")
