"""الملاحظات: مقارنة قائمة «أنواع الملاحظات» بالقيم اللي فعلاً في السجلات.

الشاشة بتعرض كل قيمة ملاحظة متكررة في السجلات بعددها، وبتقول منها إيه موجود في القائمة
وإيه ناقص. الإضافة بيد المستخدم (يختار اللي يضيفه) — مفيش إضافة تلقائية لكل قيمة،
ومفيش حذف ولا دمج.
"""
from flask import (Blueprint, current_app, flash, redirect, render_template, request,
                   session, url_for)

import db
from textnorm import normalize

bp = Blueprint("notes_check", __name__)

# كل عمود بيخزّن ملاحظة على سجل
NOTE_COLUMNS = [("transactions", "note"), ("decisions", "notes"),
                ("daily_rows", "note"), ("sarky_entries", "note"),
                ("store_moves", "note")]


def _connect():
    return db.connect(current_app.config["DB_PATH"])


def _counts(conn):
    counts = {}
    for table, column in NOTE_COLUMNS:
        try:
            rows = conn.execute(
                "SELECT TRIM(%s) v, COUNT(*) c FROM %s WHERE %s IS NOT NULL AND TRIM(%s)<>''"
                " GROUP BY TRIM(%s)" % (column, table, column, column, column)).fetchall()
        except Exception:
            continue
        for row in rows:
            value = (row["v"] or "").strip()
            if value:
                counts[value] = counts.get(value, 0) + row["c"]
    return counts


def compare(conn):
    counts = _counts(conn)
    listed = [row["title"] for row in conn.execute("SELECT title FROM note_types ORDER BY title")]
    listed_set = set(listed)
    listed_norm = {normalize(name) for name in listed}
    values = [{"value": value, "count": count, "in_list": value in listed_set,
               "variant_of_list": value not in listed_set and normalize(value) in listed_norm}
              for value, count in sorted(counts.items(), key=lambda item: (-item[1], item[0]))]
    missing = [row for row in values if not row["in_list"]]
    unused = [name for name in listed if name not in counts]
    buckets = {}
    for name in listed:
        buckets.setdefault(normalize(name), []).append({"name": name, "source": "القائمة"})
    for row in values:
        buckets.setdefault(normalize(row["value"]), []).append(
            {"name": row["value"], "source": "السجلات", "count": row["count"]})
    variants = [{"key": key, "items": items} for key, items in buckets.items()
                if len({item["name"] for item in items}) > 1]
    return {"values": values, "listed": listed, "missing": missing, "unused": unused,
            "variants": variants,
            "summary": {"record_values": len(values), "listed": len(listed),
                        "missing": len(missing), "unused": len(unused),
                        "variants": len(variants)}}


@bp.route("/note_types/check")
def check():
    conn = _connect()
    data = compare(conn)
    conn.close()
    return render_template("notes_check.html", data=data)


@bp.route("/note_types/add", methods=["POST"])
def add():
    chosen = [value.strip() for value in request.form.getlist("value") if value.strip()]
    conn = _connect()
    added, skipped = [], []
    existing = {row["title"] for row in conn.execute("SELECT title FROM note_types")}
    for value in chosen:
        if value in existing:
            skipped.append(value)
            continue
        conn.execute("INSERT INTO note_types(title, body, origin) VALUES(?, '', 'records')",
                     (value,))
        existing.add(value)
        added.append(value)
    if added:
        db.audit(conn, session["user"]["username"], "create", "note_types", "",
                 "added=%d: %s" % (len(added), "، ".join(added[:10])))
        conn.commit()
    conn.close()
    message = "تمت إضافة %d ملاحظة." % len(added)
    if skipped:
        message += " و%d كانت موجودة بالفعل." % len(skipped)
    flash(message, "ok" if added else "error")
    return redirect(url_for("notes_check.check"))


# ---------------------------------------------------------------------------
# استيراد جدول الملاحظات (tpl_NOTS) — مطابقة على مفتاح الأكسس ids
# ---------------------------------------------------------------------------

NOTE_IMPORT_MAP = {
    "ids": "source_id", "id": "source_id", "المفتاح": "source_id", "الكود": "source_id",
    "title": "title", "العنوان": "title", "الملاحظة": "title",
    "nots": "instructions", "notes": "instructions", "التعليمات": "instructions",
    "النص": "body", "body": "body",
    "date": "d", "التاريخ": "d",
}


def _clean_text(value):
    """تنضيف نصوص الأكسس: _x000d_ و\r\n وسط النص يبقوا سطر حقيقي."""
    import re
    text = "" if value is None else str(value)
    text = text.replace("_x000d_", "\n").replace("_x000D_", "\n")
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = re.sub(r"[ \t]+\n", "\n", text)
    return text.strip()


def parse_notes_file(path):
    """يقرأ xlsx أو csv ويحوّل العناوين لأسماء الأعمدة عندنا."""
    rows = []
    if path.lower().endswith(".csv"):
        import csv
        with open(path, newline="", encoding="utf-8-sig") as handle:
            reader = csv.reader(handle)
            data = list(reader)
        header = [str(cell or "").strip() for cell in (data[0] if data else [])]
        body = data[1:]
    else:
        from openpyxl import load_workbook
        wb = load_workbook(path, data_only=True)
        ws = wb.active
        all_rows = list(ws.iter_rows(values_only=True))
        header = [str(cell or "").strip() for cell in (all_rows[0] if all_rows else [])]
        body = all_rows[1:]
    columns = [NOTE_IMPORT_MAP.get(name) or NOTE_IMPORT_MAP.get(name.lower()) for name in header]
    for index, values in enumerate(body, start=2):
        record = {"_row": index}
        for value, column in zip(values, columns):
            if column and value not in (None, ""):
                record[column] = _clean_text(value) if isinstance(value, str) else value
        if any(key != "_row" for key in record):
            rows.append(record)
    return rows


def apply_notes_import(conn, rows):
    """تحديث الموجود على source_id (أو العنوان لو مفيش مفتاح)، وإضافة الجديد، بدون تكرار."""
    added = updated = 0
    skipped = []
    for record in rows:
        data = {key: value for key, value in record.items() if key != "_row"}
        source_id = str(data.get("source_id") or "").strip()
        title = str(data.get("title") or "").strip()
        found = None
        if source_id:
            found = conn.execute("SELECT id FROM note_types WHERE source_id=?",
                                 (source_id,)).fetchone()
        if found is None and title:
            found = conn.execute("SELECT id FROM note_types WHERE TRIM(title)=?",
                                 (title,)).fetchone()
        if found is None and not title and not source_id:
            skipped.append({"row": record.get("_row"), "reason": "بدون مفتاح وبدون عنوان"})
            continue
        if found:
            changed = {key: value for key, value in data.items()
                       if not (isinstance(value, str) and not value.strip())}
            if changed:
                if source_id:
                    changed.setdefault("origin", "nots")
                sets = ", ".join("%s=?" % key for key in changed)
                conn.execute("UPDATE note_types SET %s WHERE id=?" % sets,
                             list(changed.values()) + [found["id"]])
            updated += 1
        else:
            data.setdefault("body", "")
            data.setdefault("origin", "nots")      # جاي من ملف tpl_NOTS
            keys = ", ".join(data.keys())
            marks = ", ".join("?" for _ in data)
            conn.execute("INSERT INTO note_types (%s) VALUES (%s)" % (keys, marks),
                         list(data.values()))
            added += 1
    return {"added": added, "updated": updated, "skipped": skipped}


@bp.route("/note_types/import", methods=["GET", "POST"])
def import_notes():
    if request.method == "GET":
        return render_template("notes_import.html", result=None)
    upload = request.files.get("file")
    if not upload or not upload.filename:
        flash("اختر ملف Excel أو CSV أولًا", "error")
        return redirect(url_for("notes_check.import_notes"))
    import os
    import uuid
    folder = os.path.join(db.DATA_DIR, "imports")
    os.makedirs(folder, exist_ok=True)
    suffix = os.path.splitext(upload.filename)[1].lower() or ".xlsx"
    path = os.path.join(folder, "notes-" + uuid.uuid4().hex + suffix)
    upload.save(path)
    rows = parse_notes_file(path)
    conn = _connect()
    result = apply_notes_import(conn, rows)
    result["total"] = len(rows)
    db.audit(conn, session["user"]["username"], "import", "note_types", "",
             "added=%d updated=%d skipped=%d" % (result["added"], result["updated"],
                                                 len(result["skipped"])))
    conn.commit()
    conn.close()
    try:
        os.remove(path)
    except OSError:
        pass
    return render_template("notes_import.html", result=result)
