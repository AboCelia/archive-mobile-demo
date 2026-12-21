"""شاشة الصناديق: الوظائف القيادية الثلاثة — مدير عام مساعد، مدير إدارة، رئيس قسم.

نطاق العدّ:
- **مدير عام مساعد**: على المنطقة بس، من غير إدارة.
- **مدير إدارة** و**رئيس قسم**: على المنطقة + الإدارة اللي بيقع فيها، لأن كل واحد
  فيهم جوه إدارة معيّنة، والشاغر لازم يبان في الإدارة اللي هو فيها.

وكل مستوى من التلاتة له **أساسي** و**فرعي**، بيفرقوا بكلمة «بـ» الزيادة في المسمّى
(«رئيس قسم الشئون الإدارية» أساسي، «رئيس قسم بقسم الشئون الإدارية» فرعي)، وكل واحد
صفّه لوحده بعدده، والفرعي بيتجمّع فوق الأساسي في سطر الإجمالي (مع الفرعي).

الصندوق = (منطقة + إدارة + مستوى). العدد المعتمد بيدخله المستخدم بنفسه، لأن ملف
Access ما فيهوش أي جدول للوظائف المعتمدة أو الشواغر. المشغول بيتحسب من ملف الموظفين
كل مرة (نشط، مش سجل بديل)، والشاغر = المعتمد − المشغول، والزيادة بتظهر صريحة.
المطابقة على **مستوى الوظيفة** مش على النص بالحرف، وأي تصحيح يدوي (title_level_map)
بيغلب القاعدة. أي مسمّى مش داخل في التلاتة بيتساب بره الشاشة وبيظهر في قايمة لوحده.
الشاشة ما بتكتبش على ملف الموظفين ولا على أي سجل موظف.
"""
import io
import re

from flask import (Blueprint, current_app, flash, redirect, render_template, request,
                   send_file, session, url_for)
from openpyxl import load_workbook

import db
from reports import xlsx_bytes

bp = Blueprint("positions", __name__)

# (المفتاح المخزَّن، الاسم المعروض، المستوى الأصلي)
SLOTS = (
    ("assistant_main", "مدير عام مساعد", "assistant"),
    ("assistant_ndb", "مدير عام مساعد ندب", "assistant"),
    ("manager_main", "مدير إدارة", "manager"),
    ("manager_sub", "مدير إدارة بإدارة (فرعي)", "manager"),
    ("head_main", "رئيس قسم", "head"),
    ("head_sub", "رئيس قسم بقسم (فرعي)", "head"),
)
LEVEL_NAMES = {key: name for key, name, _level in SLOTS}
SLOT_LEVEL = {key: level for key, _name, level in SLOTS}
MAIN_SLOT = {"assistant": "assistant_main", "manager": "manager_main", "head": "head_main"}
# مدير عام مساعد مالهاش فرعي خالص؛ مدير إدارة ورئيس قسم لهم أساسي وفرعي
SUB_SLOT = {"manager": "manager_sub", "head": "head_sub"}
# العدد المعتمد للصندوق الأساسي ثابت 1 (مدير إدارة أو رئيس قسم أو مدير عام مساعد)،
# والفرعي بس هو اللي ممكن يكون أكتر من واحد
MAIN_APPROVED = 1
# مفاتيح النسخ القديمة (قبل تقسيم الأساسي/الفرعي) — تتقرأ على الأساسي
LEGACY_LEVELS = {"assistant": "assistant_main", "manager": "manager_main", "head": "head_main"}
# المستويات اللي بتتعدّ على المنطقة + الإدارة
DEPARTMENT_SCOPED = ("manager", "head")
DEPARTMENT_SLOTS = ("manager_main", "manager_sub", "head_main", "head_sub")
REGION_SLOTS = ("assistant_main", "assistant_ndb")
NO_DEPARTMENT_LABEL = "بدون إدارة"

IMPORT_HEADERS = ["المنطقة", "الإدارة", "المستوى", "عدد الصناديق", "ملاحظة"]
IMPORT_ALIASES = {
    "المنطقة": "region", "منطقة": "region", "region": "region",
    "الإدارة": "department", "الادارة": "department", "إدارة": "department",
    "ادارة": "department", "department": "department",
    "المستوى": "level", "الوظيفة": "level", "المستوى الوظيفي": "level", "level": "level",
    "عدد الصناديق": "boxes", "العدد": "boxes", "boxes": "boxes",
    "ملاحظة": "note", "ملاحظات": "note", "note": "note",
}


def _connect():
    return db.connect(current_app.config["DB_PATH"])


def _norm(text):
    value = (text or "").strip()
    value = (value.replace("أ", "ا").replace("إ", "ا").replace("آ", "ا")
             .replace("ى", "ي").replace("ة", "ه").replace("ـ", ""))
    return re.sub(r"\s+", " ", value)


def classify(title, overrides=None):
    """الصندوق اللي المسمّى بيقع فيه: assistant / manager_main / manager_sub /
    head_main / head_sub، أو "" لو مش من التلاتة.

    الأساسي والفرعي بيفرقوا بكلمة «بـ» الزيادة في المسمّى:
    «رئيس قسم الشئون الإدارية» أساسي، و«رئيس قسم بقسم الشئون الإدارية» فرعي.
    «مدير إدارة الشئون» أساسي، و«مدير إدارة بإدارة الشئون» فرعي.
    المطابقة على الكلمات نفسها مش على أي جزء من النص.
    """
    raw = (title or "").strip()
    if not raw:
        return ""
    if overrides and raw in overrides:
        return overrides[raw]
    text = _norm(raw)
    tokens = [word[2:] if len(word) > 3 and word.startswith("ال") else word
              for word in text.split(" ")]
    clean = " ".join(tokens)
    sub = any(word == "بقسم" or word.startswith("بإدار") or word.startswith("بادار")
              for word in tokens)
    if "مدير عام مساعد" in clean or "مساعد مدير عام" in clean:
        # مالهاش فرعي، لكن فيه فرق بين المساعد والمساعد ندب — كل واحد صندوق لوحده
        if "ندب" in clean or "منتدب" in clean:
            return "assistant_ndb"
        return "assistant_main"
    if "مدير اداره" in clean:
        return "manager_sub" if sub else "manager_main"
    if "رئيس قسم" in clean or "رئيسه قسم" in clean:
        return "head_sub" if sub else "head_main"
    return ""


def is_main(level):
    """الأساسي: مدير عام مساعد / مدير إدارة / رئيس قسم — عدده المعتمد ثابت 1."""
    return SLOT_LEVEL.get((level or "").strip()) in ("assistant", "manager", "head") \
        and not (level or "").endswith("_sub")


def overrides(conn):
    return {row["job_title"]: row["level"] for row in
            conn.execute("SELECT job_title, level FROM title_level_map")}


def _department_of(row):
    try:
        return (row["department"] or "").strip()
    except (IndexError, KeyError):
        return ""


def _employees(conn, region, department=None):
    """موظفين المنطقة (نشطين، مش سجلات بديلة). department=None يعني كل الإدارات."""
    sql = ("SELECT code, name, TRIM(job_title) AS job_title,"
           " TRIM(COALESCE(department,'')) AS department FROM employees"
           " WHERE active=1 AND COALESCE(is_placeholder,0)=0"
           " AND TRIM(COALESCE(region,''))=?")
    params = [region]
    if department is not None:
        sql += " AND TRIM(COALESCE(department,''))=?"
        params.append(department)
    return conn.execute(sql, params).fetchall()


def _scope_rows(conn, region, department, slots):
    """صفوف الصناديق لنطاق واحد: (منطقة + إدارة) لمدير إدارة ورئيس قسم،
    أو (منطقة) لمدير عام مساعد. الإدارة بتتجاهل للمساعد.
    """
    mapping = overrides(conn)
    region_only = any(SLOT_LEVEL[key] == "assistant" for key in slots)
    holders = {key: [] for key in slots}
    for row in _employees(conn, region, None if region_only else department):
        slot = classify(row["job_title"], mapping)
        if slot in holders:
            holders[slot].append(row["name"] or row["code"] or "")
    approved, notes, ids, stored_main = {}, {}, {}, {}
    scope_department = "" if region_only else department
    for row in conn.execute("SELECT * FROM position_boxes WHERE TRIM(region)=?"
                            " AND TRIM(COALESCE(department,''))=?", (region, scope_department)):
        key = (row["level"] or "").strip()
        key = LEGACY_LEVELS.get(key, key)
        if key not in slots:
            continue
        count = int(row["boxes"] or 0)
        if is_main(key):
            # الأساسي ثابت 1؛ أي عدد قديم مختلف بيتسجل في ملاحظة بدل ما يتنفّذ
            if count != MAIN_APPROVED:
                stored_main[key] = count
        else:
            approved[key] = approved.get(key, 0) + count
        ids.setdefault(key, []).append(row["id"])
        if (row["note"] or "").strip():
            notes.setdefault(key, []).append((row["note"] or "").strip())
    rows = []
    for key, name, level in SLOTS:
        if key not in slots:
            continue
        count = MAIN_APPROVED if is_main(key) else approved.get(key)
        occupied = len(holders.get(key, []))
        row = {"level": key, "name": name, "level_key": level, "approved": count,
               "occupied": occupied, "holders": sorted(holders.get(key, [])),
               "note": " · ".join(notes.get(key, [])), "ids": ids.get(key, []),
               "department": scope_department, "vacant": None, "extra": 0, "status": "",
               "is_main": is_main(key), "fixed": is_main(key),
               "approved_total": count, "occupied_total": occupied, "sub": ""}
        if SUB_SLOT.get(level) == key:
            row["main_key"] = MAIN_SLOT[level]
        if MAIN_SLOT.get(level) == key and level in SUB_SLOT:
            row["sub"] = SUB_SLOT[level]
        rows.append(row)
    by_key = {row["level"]: row for row in rows}
    for row in rows:
        sub_key = row.get("sub")
        if not sub_key or sub_key not in by_key:
            continue
        sub = by_key[sub_key]
        if sub["approved"] is None and sub["occupied"] == 0:
            # الفرعي فاضي ومشغولش حد: الإجمالي هو عدد الأساسي بس
            row["approved_total"] = row["approved"]
        elif sub["approved"] is None:
            # فيه شاغلين في الفرعي وعددهم المعتمد ما اتدخلش: يفضل «غير معرّف»
            row["approved_total"] = None
        else:
            row["approved_total"] = (row["approved"] or 0) + sub["approved"]
        row["occupied_total"] = row["occupied"] + sub["occupied"]
        row["sub_name"] = sub["name"]
        row["sub_approved"] = sub["approved"]
        row["sub_occupied"] = sub["occupied"]
    for row in rows:
        old = stored_main.get(row["level"])
        if old is not None:
            note = "عدد محفوظ سابقًا %d — القاعدة دلوقتي إن الأساسي 1" % old
            row["note"] = (row["note"] + " · " + note).strip(" ·")
    for row in rows:
        _apply_status(row)
    return rows


def _departments(conn, region):
    """الإدارات اللي ليها حسابات في المنطقة: من الموظفين ومن الأعداد المحفوظة."""
    names = []
    for row in conn.execute(
            "SELECT DISTINCT TRIM(COALESCE(department,'')) d FROM employees"
            " WHERE active=1 AND COALESCE(is_placeholder,0)=0"
            " AND TRIM(COALESCE(region,''))=? ORDER BY 1", (region,)):
        names.append(row["d"])
    for row in conn.execute(
            "SELECT DISTINCT TRIM(COALESCE(department,'')) d FROM position_boxes"
            " WHERE TRIM(region)=? ORDER BY 1", (region,)):
        if row["d"] not in names:
            names.append(row["d"])
    return names


def _summary(rows):
    return {
        "approved": sum(row["approved"] or 0 for row in rows),
        "occupied": sum(row["occupied"] for row in rows),
        "vacant": sum((row["approved_total"] - (row["occupied_total"] or 0))
                      for row in rows if row["approved_total"] is not None
                      and row["approved_total"] > (row["occupied_total"] or 0)),
        "undefined": sum(1 for row in rows if row["approved"] is None),
        "over": sum(1 for row in rows if row["status"] == "زيادة عن العدد المعتمد"),
    }


def build_region(conn, region):
    """الشاشة كاملة لمنطقة: صفوف المساعد (على المنطقة)، ومجموعة لكل إدارة
    فيها صفوف مدير الإدارة ورئيس القسم (أساسي وفرعي)، والإجمالي.
    """
    assistant_rows = _scope_rows(conn, region, "", REGION_SLOTS)
    groups = []
    departments = [d for d in _departments(conn, region) if d]
    if "" in _departments(conn, region):
        departments.append("")          # «بدون إدارة» في الآخر
    for department in departments:
        rows = _scope_rows(conn, region, department, DEPARTMENT_SLOTS)
        if not any(row["occupied"] or row["approved"] is not None for row in rows):
            continue
        groups.append({"department": department,
                       "label": department or NO_DEPARTMENT_LABEL, "rows": rows})
    def _totals(rows):
        return {"approved": sum(row["approved"] or 0 for row in rows),
                "occupied": sum(row["occupied"] or 0 for row in rows),
                "vacant": sum(row["vacant"] or 0 for row in rows),
                "boxes": len(rows)}

    assistant_totals = _totals(assistant_rows)
    for group in groups:
        group["totals"] = _totals(group["rows"])
    flat = list(assistant_rows)
    for group in groups:
        flat.extend(group["rows"])
    return {"assistant": assistant_rows, "groups": groups, "summary": _summary(flat),
            "flat": flat, "assistant_totals": assistant_totals}


def build_rows(conn, region, department=None):
    """صفوف مسطّحة (للتصدير والاختبارات): كل الصفوف في المنطقة، أو صفوف إدارة واحدة."""
    data = build_region(conn, region)
    if department is None:
        return data["flat"], data["summary"]
    rows = []
    if department == "":
        rows = list(data["assistant"])
    for group in data["groups"]:
        if group["department"] == department:
            rows.extend(group["rows"])
    return rows, _summary(rows)


def _apply_status(row):
    """الحالة على إجمالي الصندوق (عدده + الفرعي اللي تحته لو فيه).

    الأساسي عدده 1، فلو عليه أكتر من واحد بتظهر «زيادة» على طول — ما بنسيبش
    الحالة دي مستخبية ورا «غير معرّف» بتاع الفرعي.
    """
    approved = row.get("approved_total")
    occupied = row.get("occupied_total") or 0
    row["vacant"] = None
    row["extra"] = 0
    if row.get("is_main") and (row.get("occupied") or 0) > MAIN_APPROVED:
        row["status"] = "زيادة عن العدد المعتمد"
        row["extra"] = (row.get("occupied") or 0) - MAIN_APPROVED
        return row
    if approved is None:
        row["status"] = "غير معرّف"
    elif occupied > approved:
        row["status"] = "زيادة عن العدد المعتمد"
        row["extra"] = occupied - approved
    elif occupied == approved:
        row["status"] = "مكتمل"
    else:
        row["status"] = "فيه شاغر"
        row["vacant"] = approved - occupied
    return row


def title_map(conn, region=""):
    """مسمّيات الموظفين ومستواها: اللي اتحسب واللي بره التلاتة — للمراجعة والتصحيح."""
    mapping = overrides(conn)
    sql = ("SELECT TRIM(job_title) title, COUNT(*) n FROM employees"
           " WHERE active=1 AND COALESCE(is_placeholder,0)=0 AND TRIM(COALESCE(job_title,''))<>''")
    params = []
    if region:
        sql += " AND TRIM(COALESCE(region,''))=?"
        params.append(region)
    sql += " GROUP BY 1 ORDER BY n DESC"
    rows = []
    for row in conn.execute(sql, params):
        title = row["title"]
        level = classify(title, mapping)
        rows.append({"title": title, "count": row["n"], "level": level,
                     "level_name": LEVEL_NAMES.get(level, ""),
                     "manual": title in mapping})
    inside = [row for row in rows if row["level"]]
    outside = [row for row in rows if not row["level"]]
    return inside, outside


def set_override(conn, title, level):
    title = (title or "").strip()
    if not title:
        return False, "المسمّى مطلوب"
    if level and level not in LEVEL_NAMES:
        return False, "المستوى غير معروف"
    conn.execute("INSERT INTO title_level_map(job_title, level, updated_at) VALUES(?,?,?)"
                 " ON CONFLICT(job_title) DO UPDATE SET level=excluded.level,"
                 " updated_at=excluded.updated_at", (title, level, db.now()))
    return True, "تم ضبط «%s» على «%s»" % (title, LEVEL_NAMES.get(level, "مستبعد"))


def needs_department(level):
    return SLOT_LEVEL.get((level or "").strip()) in DEPARTMENT_SCOPED


def save_boxes(conn, region, department, level, boxes, note=""):
    region = (region or "").strip()
    level = (level or "").strip()
    department = (department or "").strip()
    level = LEGACY_LEVELS.get(level, level)
    if not region or level not in LEVEL_NAMES:
        return False, "المنطقة والمستوى مطلوبين"
    if is_main(level):
        return False, ("الصندوق الأساسي («%s») عدده المعتمد 1 ثابت. عدّل عدد الفرعي بس."
                       % LEVEL_NAMES[level])
    if needs_department(level) and not department:
        return False, "«%s» بيتعدّ على إدارة، لازم تحدد الإدارة" % LEVEL_NAMES[level]
    if not needs_department(level):
        department = ""
    try:
        count = int(str(boxes).strip() or 0)
    except (TypeError, ValueError):
        return False, "عدد الصناديق لازم يكون رقمًا صحيحًا"
    if count < 0:
        return False, "عدد الصناديق مش ينفع يكون بالسالب"
    found = conn.execute(
        "SELECT id FROM position_boxes WHERE TRIM(region)=?"
        " AND TRIM(COALESCE(department,''))=? AND level=?",
        (region, department, level)).fetchone()
    if found:
        conn.execute("UPDATE position_boxes SET boxes=?, note=?, updated_at=? WHERE id=?",
                     (count, (note or "").strip(), db.now(), found["id"]))
    else:
        conn.execute("INSERT INTO position_boxes(region, department, level, boxes, note,"
                     " created_at, updated_at) VALUES(?,?,?,?,?,?,?)",
                     (region, department, level, count, (note or "").strip(),
                      db.now(), db.now()))
    where = "إدارة «%s» في %s" % (department, region) if department else region
    return True, "تم حفظ %d صندوق لـ«%s» في %s" % (count, LEVEL_NAMES[level], where)


def adopt_occupants(conn, region):
    """يعتمد عدد الصناديق = عدد الشاغلين الحاليين للمستويات اللي مالهاش عدد معتمد."""
    data = build_region(conn, region)
    added = 0
    for row in data["flat"]:
        if is_main(row["level"]):
            continue                     # الأساسي ثابت 1، ما بنكتبلوش صف
        if row["approved"] is not None or not row["occupied"]:
            continue
        conn.execute("INSERT INTO position_boxes(region, department, level, boxes, note,"
                     " created_at, updated_at) VALUES(?,?,?,?,?,?,?)",
                     (region, row["department"], row["level"], row["occupied"],
                      "مقترح من الشاغلين الحاليين", db.now(), db.now()))
        added += 1
    return added


def _regions(conn):
    names = [row["name"] for row in conn.execute("SELECT name FROM regions ORDER BY name")]
    for row in conn.execute("SELECT DISTINCT TRIM(region) r FROM employees"
                            " WHERE TRIM(COALESCE(region,''))<>'' ORDER BY 1"):
        if row["r"] not in names:
            names.append(row["r"])
    return names


@bp.route("/positions")
def index():
    conn = _connect()
    regions = _regions(conn)
    region = (request.args.get("region") or (regions[0] if regions else "")).strip()
    data = {"assistant": [], "groups": [], "summary": {}, "flat": []}
    inside, outside = ([], [])
    if region:
        data = build_region(conn, region)
        inside, outside = title_map(conn, region)
    conn.close()
    return render_template("positions.html", regions=regions, region=region,
                           assistant_rows=data["assistant"], groups=data["groups"],
                           assistant_totals=data.get("assistant_totals", {}),
                           summary=data["summary"],
                           levels=[(key, name) for key, name, _l in SLOTS],
                           inside=inside, outside=outside)


@bp.route("/positions/save", methods=["POST"])
def save():
    region = (request.form.get("region") or "").strip()
    department = (request.form.get("department") or "").strip()
    conn = _connect()
    ok, message = save_boxes(conn, region, department, request.form.get("level"),
                             request.form.get("boxes"), request.form.get("note"))
    if ok:
        db.audit(conn, session["user"]["username"], "update", "position_boxes", "",
                 "%s | %s | %s" % (region, department or "-", request.form.get("level")))
    conn.commit()
    conn.close()
    flash(message, "ok" if ok else "error")
    return redirect(url_for("positions.index", region=region))


@bp.route("/positions/adopt", methods=["POST"])
def adopt():
    region = (request.form.get("region") or "").strip()
    conn = _connect()
    added = adopt_occupants(conn, region)
    db.audit(conn, session["user"]["username"], "update", "position_boxes", "",
             "adopt region=%s added=%d" % (region, added))
    conn.commit()
    conn.close()
    flash("تم اعتماد %d مستوى بعدد شاغليه الحاليين — راجع الأعداد وعدّلها" % added, "ok")
    return redirect(url_for("positions.index", region=region))


@bp.route("/positions/map", methods=["POST"])
def map_title():
    """تصحيح ربط مسمّى بمستوى (أو استبعاده) — بيغلب قاعدة المطابقة."""
    title = request.form.get("title")
    level = (request.form.get("level") or "").strip()
    region = (request.form.get("region") or "").strip()
    conn = _connect()
    ok, message = set_override(conn, title, level)
    if ok:
        db.audit(conn, session["user"]["username"], "update", "title_level_map", "",
                 "%s → %s" % (title, level or "مستبعد"))
    conn.commit()
    conn.close()
    flash(message, "ok" if ok else "error")
    return redirect(url_for("positions.index", region=region))


@bp.route("/positions/delete", methods=["POST"])
def delete():
    box_id = request.form.get("box_id")
    region = (request.form.get("region") or "").strip()
    conn = _connect()
    conn.execute("DELETE FROM position_boxes WHERE id=?", (box_id,))
    db.audit(conn, session["user"]["username"], "delete", "position_boxes", box_id or "", region)
    conn.commit()
    conn.close()
    flash("تم حذف العدد المعتمد — المستوى رجع «غير معرّف»", "ok")
    return redirect(url_for("positions.index", region=region))


@bp.route("/positions/template.xlsx")
def template():
    data = [["غرب طنطا", "", "مدير عام مساعد", 1, "على المنطقة كلها، من غير إدارة"],
            ["غرب طنطا", "الشئون الإدارية", "مدير إدارة", 1, ""],
            ["غرب طنطا", "الشئون الإدارية", "مدير إدارة بإدارة (فرعي)", 2, ""],
            ["غرب طنطا", "الشئون الإدارية", "رئيس قسم", 4, ""],
            ["غرب طنطا", "الشئون الإدارية", "رئيس قسم بقسم (فرعي)", 8, ""]]
    buf = xlsx_bytes("نموذج الصناديق", IMPORT_HEADERS, data, sheet_name="الصناديق")
    return send_file(buf, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     as_attachment=True, download_name="positions-template.xlsx")


@bp.route("/positions/import", methods=["POST"])
def import_boxes():
    upload = request.files.get("file")
    if not upload or not upload.filename:
        flash("اختر ملف Excel", "error")
        return redirect(url_for("positions.index"))
    workbook = load_workbook(io.BytesIO(upload.read()), data_only=True)
    sheet = workbook.active
    header = [str(cell.value).strip() if cell.value is not None else "" for cell in sheet[1]]
    columns = [IMPORT_ALIASES.get(name) for name in header]
    if "region" not in columns or "level" not in columns or "boxes" not in columns:
        flash("الملف لازم يحتوي أعمدة: المنطقة، المستوى، عدد الصناديق", "error")
        return redirect(url_for("positions.index"))
    conn = _connect()
    saved, skipped = 0, []
    for index, values in enumerate(sheet.iter_rows(min_row=2, values_only=True), start=2):
        record = {}
        for position, name in enumerate(columns):
            if name and position < len(values):
                record[name] = values[position]
        region = str(record.get("region") or "").strip()
        department = str(record.get("department") or "").strip()
        level_text = str(record.get("level") or "").strip()
        level = ""
        for key, name, _level in SLOTS:
            if level_text == name or level_text == key:
                level = key
                break
        level = LEGACY_LEVELS.get(level, level)
        if not level:
            level = classify(level_text, overrides(conn))
        if not region or not level:
            skipped.append({"row": index, "reason": "منطقة أو مستوى غير معروف"})
            continue
        ok, message = save_boxes(conn, region, department, level, record.get("boxes"),
                                 str(record.get("note") or ""))
        if ok:
            saved += 1
        else:
            skipped.append({"row": index, "reason": message})
    db.audit(conn, session["user"]["username"], "import", "position_boxes", "",
             "saved=%d skipped=%d" % (saved, len(skipped)))
    conn.commit()
    conn.close()
    text = "تم حفظ %d صف من الملف" % saved
    if skipped:
        text += " — و%d صف متخطى (%s)" % (len(skipped), "؛ ".join(
            "صف %d: %s" % (item["row"], item["reason"]) for item in skipped[:5]))
    flash(text, "ok" if saved else "error")
    return redirect(url_for("positions.index"))


@bp.route("/positions/export.xlsx")
def export():
    conn = _connect()
    regions = _regions(conn)
    chosen = (request.args.get("region") or "").strip()
    targets = [chosen] if chosen else regions
    headers = ["المنطقة", "الإدارة", "الصندوق", "العدد المعتمد", "المشغول", "الشاغر",
               "الحالة", "الإجمالي (مع الفرعي)", "الشاغلون", "ملاحظة"]
    data = []
    for region in targets:
        rows, _summary = build_rows(conn, region)
        for row in rows:
            data.append([region,
                         row["department"] or ("—" if row["level_key"] == "assistant"
                                               else NO_DEPARTMENT_LABEL),
                         row["name"],
                         row["approved"] if row["approved"] is not None else "",
                         row["occupied"], row["vacant"] if row["vacant"] is not None else "",
                         row["status"],
                         row["approved_total"] if row["approved_total"] is not None else "",
                         "، ".join(row["holders"]), row["note"]])
        # سطر إجمالي لكل منطقة: مجموع الشاغر في كل صناديقها
        vacant_total = sum(row["vacant"] or 0 for row in rows)
        approved_total = sum(row["approved"] or 0 for row in rows
                             if row["approved"] is not None)
        occupied_total = sum(row["occupied"] or 0 for row in rows)
        data.append([region, "الإجمالي", "%d صندوق" % len(rows), approved_total,
                     occupied_total, vacant_total, "", "", "", "الشاغر = المعتمد − المشغول"])
    conn.close()
    buf = xlsx_bytes("الصناديق — مدير عام مساعد / مدير إدارة / رئيس قسم", headers, data,
                     sheet_name="الصناديق")
    return send_file(buf, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     as_attachment=True, download_name="positions.xlsx")


def slot_employees(conn, region, department, level):
    """الموظفين اللي بيدخلوا في صندوق معيّن — بنفس نطاق الصندوق (منطقة/إدارة).

    لو الصندوق ليه فرعي، بيتضم اللي في الفرعي كمان لأن الإجمالي بيجمعهم،
    وكل واحد بيبان في أي مستوى.
    """
    keys = [level]
    for key, name, slot_level in SLOTS:
        if MAIN_SLOT.get(slot_level) == level and SUB_SLOT.get(slot_level):
            keys.append(SUB_SLOT[slot_level])
    if SLOT_LEVEL.get(level) == "assistant":
        scope_department = None
    else:
        scope_department = department
    mapping = overrides(conn)
    found = []
    for row in _employees(conn, region, scope_department):
        key = classify(row["job_title"], mapping)
        if key not in keys:
            continue
        extra = conn.execute("SELECT TRIM(COALESCE(technical_dep,'')) AS dep,"
                             " TRIM(COALESCE(region,'')) AS reg FROM employees WHERE code=?",
                             (row["code"],)).fetchone()
        found.append({"employee_code": row["code"], "employee_name": row["name"],
                      "job_title": row["job_title"], "region": extra["reg"] if extra else region,
                      "technical_dep": extra["dep"] if extra else "",
                      "level": key, "level_name": dict((k, n) for k, n, _l in SLOTS).get(key, "")})
    found.sort(key=lambda item: (item["level"], str(item["employee_code"] or "")))
    return found


def _box_name(level):
    return dict((key, name) for key, name, _l in SLOTS).get(level, level)


@bp.route("/positions/details")
def details():
    """أسماء الموظفين المحسوبين في صندوق واحد — للتأكد مين داخل في العدد."""
    conn = _connect()
    region = (request.args.get("region") or "").strip()
    department = (request.args.get("department") or "").strip()
    level = (request.args.get("level") or "").strip()
    people = slot_employees(conn, region, department, level) if (region and level) else []
    approved = conn.execute("SELECT SUM(boxes) s FROM position_boxes WHERE TRIM(region)=?"
                            " AND TRIM(COALESCE(department,''))=? AND level=?",
                            (region, department, level)).fetchone()["s"] if level else None
    conn.close()
    return render_template("positions_details.html", region=region, department=department,
                           level=level, box_name=_box_name(level), people=people,
                           approved=approved)


@bp.route("/positions/details.<fmt>")
def details_export(fmt):
    conn = _connect()
    region = (request.args.get("region") or "").strip()
    department = (request.args.get("department") or "").strip()
    level = (request.args.get("level") or "").strip()
    people = slot_employees(conn, region, department, level) if (region and level) else []
    conn.close()
    headers = ["رقم الأداء", "الاسم", "الوظيفة", "المنطقة", "التبعية الفنية"]
    data = [[item["employee_code"], item["employee_name"], item["job_title"],
             item["region"], item["technical_dep"]] for item in people]
    title = "الصناديق — %s" % _box_name(level)
    subtitle = "المنطقة: %s%s · العدد: %d" % (
        region, (" · الإدارة: " + department) if department else "", len(people))
    from reports import pdf_bytes, xlsx_bytes
    if fmt == "pdf":
        return send_file(pdf_bytes(title, headers, data, subtitle=subtitle, arabic_digits=True),
                         mimetype="application/pdf", as_attachment=True,
                         download_name="positions-%s.pdf" % (level or "box"))
    return send_file(xlsx_bytes(title, headers, data, sheet_name="أسماء الصندوق",
                                subtitle=subtitle),
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     as_attachment=True, download_name="positions-%s.xlsx" % (level or "box"))
