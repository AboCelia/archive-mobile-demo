"""سلة المحذوفات: الحذف بقى ناعم، والاسترجاع من شاشة «المحذوفات».

كل حذف من أي شاشة بياخد نسخة كاملة من الصف (كل أعمدته) + صفوف مرفقاته قبل الحذف،
ويحفظها في جدول `deleted_records`. الاسترجاع بيرجّع الصف بنفس رقمه (ولو الرقم اتاخد
بعد الحذف بيرجع برقم جديد وتربطه مرفقاته)، والمرفقات بترجع معاه.

الحذف النهائي من شاشة المحذوفات بس، وبعد تأكيد: بيمسح صف المحذوفات والملفات
الفيزيائية اللي مش سجل تاني بيستخدمها. الملفات الفيزيائية مش بتتمسح وقت الحذف الناعم،
عشان الاسترجاع يلاقيها.
"""
import json
import os

import db
import record_files

# جدول → (اسم للعرض، نوع المرفقات في جدول files أو None)
TRASH_TABLES = {
    "decisions": ("قرار", "decision"),
    "oracle_decisions": ("قرار أوراكل", None),
    "transactions": ("معاملة", "transaction"),
    "employees": ("موظف", "employee"),
    "forms_library": ("نموذج إداري", None),
    "files": ("مرفق", None),
    "store_moves": ("حركة حافز", None),
    "attendance": ("سجل حضور", None),
    "departments": ("قسم", None),
    "regions": ("منطقة", None),
    "authorities": ("جهة إرسال", None),
    "job_codes": ("وظيفة (كود الوظائف)", None),
    "note_types": ("نوع ملاحظة", None),
    "sarky_types": ("نوع سركي", None),
    "sarky_entries": ("تكليف سركي", None),
    "sarky_docs": ("مستند سركي", None),
    "daily_batches": ("بيان يومي", None),
}

# جداول الاسترجاع فيها تحديث حالة بدل إعادة إدخال
RESTORE_BY_UPDATE = {"employees"}

# الجداول اللي ليها أبناء بيتحفظوا معاها
CHILD_TABLES = {
    "daily_batches": (("daily_rows", "batch_id"), ("daily_results", "batch_id")),
    # حذف مستند السركي بيشيل كل تكليفاته معاه، والاسترجاع بيرجّعهم
    "sarky_docs": (("sarky_entries", "doc_id"),),
}

LABEL_KEYS = ("employee_name", "name", "title", "subject", "filename", "decision_type",
              "direction", "code", "employee_code", "from_date", "month", "work_month")


def describe(table, row):
    """وصف قصير للسجل في شاشة المحذوفات: أول قيمتين أو ثلاثة موجودة."""
    kind = TRASH_TABLES.get(table, (table, None))[0]
    parts = []
    for key in LABEL_KEYS:
        value = row.get(key)
        if value in (None, ""):
            continue
        parts.append(str(value).strip())
        if len(parts) == 3:
            break
    return ("%s: " % kind) + " — ".join(parts) if parts else kind


def _json(value):
    return json.dumps(value, ensure_ascii=False, default=str)


def _files_for(conn, table, row_id):
    owner = TRASH_TABLES.get(table, (None, None))[1]
    if not owner:
        return []
    rows = conn.execute("SELECT * FROM files WHERE owner_type=? AND owner_id=?",
                        (owner, row_id)).fetchall()
    return [dict(row) for row in rows]


def _children_for(conn, table, row_id):
    children = {}
    for child_table, key in CHILD_TABLES.get(table, ()):
        rows = conn.execute("SELECT * FROM %s WHERE %s=?" % (child_table, key),
                            (row_id,)).fetchall()
        children[child_table] = [dict(row) for row in rows]
    return children


def soft_delete(conn, table, row_id, user, extra_label=""):
    """يحذف حذفًا ناعمًا: نسخة كاملة في المحذوفات، وبعدها الحذف الفعلي للصف.

    بيرجع رقم صف المحذوفات، أو None لو الصف مش موجود أصلًا.
    """
    if table not in TRASH_TABLES:
        raise ValueError("جدول غير مدعوم في المحذوفات: %s" % table)
    row = conn.execute("SELECT * FROM %s WHERE id=?" % table, (row_id,)).fetchone()
    if row is None:
        return None
    payload = dict(row)
    files = _files_for(conn, table, row_id)
    children = _children_for(conn, table, row_id)
    label = describe(table, payload) + (extra_label or "")
    cur = conn.execute(
        "INSERT INTO deleted_records(table_name, row_id, label, payload, files_payload,"
        " children_payload, deleted_at, deleted_by) VALUES(?,?,?,?,?,?,?,?)",
        (table, row_id, label, _json(payload), _json(files), _json(children), db.now(), user))
    trash_id = cur.lastrowid
    owner = TRASH_TABLES[table][1]
    if owner and files:
        conn.execute("DELETE FROM files WHERE owner_type=? AND owner_id=?", (owner, row_id))
    for child_table, key in CHILD_TABLES.get(table, ()):
        conn.execute("DELETE FROM %s WHERE %s=?" % (child_table, key), (row_id,))
    if table in RESTORE_BY_UPDATE:
        conn.execute("UPDATE %s SET active=0, updated_at=? WHERE id=?" % table,
                     (db.now(), row_id))
    else:
        conn.execute("DELETE FROM %s WHERE id=?" % table, (row_id,))
    return trash_id


def _insert_row(conn, table, row, keep_id=True):
    """إدخال صف من نسخته. بيرجع (الرقم، هل رجع بنفس الرقم)."""
    data = {key: value for key, value in row.items()}
    columns = list(data.keys())
    marks = ", ".join("?" for _ in columns)
    sql = "INSERT INTO %s (%s) VALUES (%s)" % (table, ", ".join(columns), marks)
    if keep_id and "id" in data:
        try:
            conn.execute(sql, list(data.values()))
            return data["id"], True
        except Exception:
            pass
    data.pop("id", None)
    columns = list(data.keys())
    marks = ", ".join("?" for _ in columns)
    cur = conn.execute("INSERT INTO %s (%s) VALUES (%s)" % (table, ", ".join(columns), marks),
                       list(data.values()))
    return cur.lastrowid, False


def restore(conn, trash_id, user):
    """يرجّع السجل ومرفقاته. بيرجع (نجح؟، رسالة)."""
    entry = conn.execute("SELECT * FROM deleted_records WHERE id=?", (trash_id,)).fetchone()
    if entry is None:
        return False, "السجل مش موجود في المحذوفات"
    table = entry["table_name"]
    if table not in TRASH_TABLES:
        return False, "نوع السجل ده مش مدعوم في الاسترجاع: %s" % table
    payload = json.loads(entry["payload"] or "{}")
    files = json.loads(entry["files_payload"] or "[]")
    children = json.loads(entry["children_payload"] or "{}")
    row_id = entry["row_id"]
    try:
        if table in RESTORE_BY_UPDATE:
            conn.execute("UPDATE %s SET active=1, updated_at=? WHERE id=?" % table,
                         (db.now(), row_id))
            new_id, same_id = row_id, True
        else:
            new_id, same_id = _insert_row(conn, table, payload)
        for child_table, key in CHILD_TABLES.get(table, ()):
            for child in children.get(child_table) or []:
                child = dict(child)
                child[key] = new_id
                _insert_row(conn, child_table, child)
        owner = TRASH_TABLES[table][1]
        if owner:
            for item in files:
                item = dict(item)
                item["owner_id"] = new_id
                _insert_row(conn, "files", item)
    except Exception as exc:              # لا نكسر الشاشة: نقول السبب
        return False, "الاسترجاع فشل: %s" % exc
    conn.execute("DELETE FROM deleted_records WHERE id=?", (trash_id,))
    return True, ("تم استرجاع «%s»%s" % (entry["label"] or table,
                                         "" if same_id else " برقم جديد"))


def _physical_path(conn, item):
    try:
        return record_files.resolve(item, db.attachments_root(conn))
    except Exception:
        return ""


def purge(conn, trash_id, user):
    """حذف نهائي: صف المحذوفات + الملفات اللي مبقى حد بيستخدمها."""
    entry = conn.execute("SELECT * FROM deleted_records WHERE id=?", (trash_id,)).fetchone()
    if entry is None:
        return False, "السجل مش موجود في المحذوفات"
    table = entry["table_name"]
    payload = json.loads(entry["payload"] or "{}")
    files = json.loads(entry["files_payload"] or "[]")
    removed = 0
    for item in files:
        stored = item.get("stored_name")
        if not stored:
            continue
        shared = conn.execute("SELECT COUNT(*) c FROM files WHERE stored_name=?",
                              (stored,)).fetchone()["c"]
        if shared:
            continue
        path = _physical_path(conn, item)
        if path and os.path.exists(path):
            try:
                os.remove(path)
                removed += 1
            except OSError:
                pass
    if table == "files":
        stored = payload.get("stored_name")
        if stored:
            shared = conn.execute("SELECT COUNT(*) c FROM files WHERE stored_name=?",
                                  (stored,)).fetchone()["c"]
            path = _physical_path(conn, payload)
            if not shared and path and os.path.exists(path):
                try:
                    os.remove(path)
                    removed += 1
                except OSError:
                    pass
    if table == "forms_library":
        stored = payload.get("stored_name")
        if stored:
            path = os.path.join(db.attachments_root(conn), "forms", stored)
            if os.path.exists(path):
                try:
                    os.remove(path)
                    removed += 1
                except OSError:
                    pass
    conn.execute("DELETE FROM deleted_records WHERE id=?", (trash_id,))
    return True, "تم الحذف النهائي (%d ملف من القرص)" % removed


def entries(conn, kind="", term=""):
    """قائمة المحذوفات: الأحدث أولًا، مع فلترة بالنوع أو البحث في الوصف."""
    sql = "SELECT * FROM deleted_records WHERE 1=1"
    params = []
    if kind:
        sql += " AND table_name=?"
        params.append(kind)
    if term:
        sql += " AND (label LIKE ? OR deleted_by LIKE ?)"
        params += ["%" + term + "%", "%" + term + "%"]
    rows = conn.execute(sql + " ORDER BY id DESC", params).fetchall()
    items = []
    for row in rows:
        item = dict(row)
        item["kind_label"] = TRASH_TABLES.get(row["table_name"], (row["table_name"], None))[0]
        item["files_count"] = len(json.loads(row["files_payload"] or "[]"))
        items.append(item)
    return items


def counts(conn):
    rows = conn.execute("SELECT table_name, COUNT(*) c FROM deleted_records"
                        " GROUP BY table_name ORDER BY c DESC").fetchall()
    return [{"table": row["table_name"],
             "label": TRASH_TABLES.get(row["table_name"], (row["table_name"], None))[0],
             "count": row["c"]} for row in rows]
