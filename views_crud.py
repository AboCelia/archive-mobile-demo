"""شاشات عامة لكل الجداول: عرض، بحث، إضافة، تعديل، حذف، تصدير Excel.

كل شاشة تُعرَّف بوصف بيانات (Entity) حتى لا يتكرر الكود.
"""
import re
import sqlite3

from flask import (Blueprint, flash, redirect, render_template, request,
                   send_file, session, url_for)

import db
from reports import xlsx_bytes

bp = Blueprint("crud", __name__)


def _emp_options(conn):
    rows = conn.execute("SELECT code, name FROM employees WHERE active=1 ORDER BY name").fetchall()
    return [{"value": r["code"], "label": "%s - %s" % (r["code"], r["name"])} for r in rows]


def _region_options(conn):
    return [{"value": r["name"], "label": r["name"]} for r in conn.execute("SELECT name FROM regions ORDER BY name")]


def _dept_options(conn):
    return [{"value": r["name"], "label": r["name"]} for r in conn.execute("SELECT name FROM departments ORDER BY name")]


ENTITIES = {
    "departments": {
        "table": "departments", "title": "الأقسام", "singular": "قسم",
        "fields": [("direction", "الاتجاه", "text"), ("name", "اسم القسم", "text"),
                   ("deduction", "خصم", "text")],
        "list": [("direction", "الاتجاه"), ("name", "اسم القسم"), ("deduction", "خصم")],
        "search": ["name", "direction"],
    },
    "authorities": {
        "table": "authorities", "title": "جهات الإرسال", "singular": "جهة إرسال",
        "fields": [("name", "اسم الجهة", "text")],
        "list": [("name", "اسم الجهة")], "search": ["name"],
    },
    "regions": {
        "table": "regions", "title": "المناطق", "singular": "منطقة",
        "fields": [("name", "اسم المنطقة", "text")],
        "list": [("name", "اسم المنطقة")], "search": ["name"],
    },
    "job_codes": {
        "table": "job_codes", "title": "كود الوظائف وسنين الترقية", "singular": "وظيفة",
        "fields": [("title", "الوظائف (المسمى)", "text"), ("code", "كود الوظيفة", "text"),
                   ("years_required", "عدد سنين الترقية", "number"),
                   ("next_title", "الوظيفة المرشح عليها", "text")],
        "list": [("code", "الكود"), ("title", "الوظائف"), ("years_required", "سنين الترقية"),
                 ("next_title", "المرشح عليها")],
        "search": ["title", "next_title", "code"],
    },
    "note_types": {
        "table": "note_types", "title": "أنواع الملاحظات", "singular": "ملاحظة",
        "fields": [("title", "العنوان", "text"), ("body", "النص", "textarea"),
                   ("instructions", "التعليمات", "textarea"), ("d", "التاريخ", "date")],
        "list": [("title", "العنوان"), ("instructions", "التعليمات"), ("body", "النص"),
                 ("origin", "المصدر"), ("d", "التاريخ")],
        "search": ["title", "body", "instructions"],
    },
    "sarky_types": {
        "table": "sarky_types", "title": "أنواع السركي", "singular": "نوع سركي",
        "fields": [("name", "الاسم", "text")],
        "list": [("name", "الاسم")], "search": ["name"],
    },
    "decisions": {
        "table": "decisions", "title": "القرارات", "singular": "قرار",
        "fields": [("employee_code", "رقم الأداء", "employee"),
                   ("employee_name", "اسم الموظف", "text"),
                   ("decision_type", "نوع القرار", "dtype"),
                   ("decision_no", "رقم القرار", "text"),
                   ("from_date", "من تاريخ", "date"),
                   ("duration_years", "المدة — سنين", "number"),
                   ("duration_months", "المدة — شهور", "number"),
                   ("duration_days", "المدة — أيام", "number"),
                   ("to_date", "إلى تاريخ (يتحسب من المدة)", "date"),
                   ("next_action", "الإجراء المتوقع", "text"),
                   ("region", "المنطقة", "region"), ("notes", "ملاحظات", "textarea"),
                   ("hours", "عدد الساعات (لقرار ساعات خاصة)", "text")],
        "list": [("employee_code", "رقم الأداء"), ("employee_name", "الاسم"),
                 ("decision_type", "نوع القرار"), ("decision_no", "رقم القرار"),
                 ("from_date", "من تاريخ"), ("to_date", "إلى تاريخ"),
                 ("next_action", "الإجراء المتوقع"),
                 ("answer", "الرد"), ("date_answer", "تاريخ الرد")],
        "answers": True,
        "search": ["employee_name", "employee_code", "decision_type", "decision_no", "notes"],
        "search_fields": [("employee_code", "رقم الأداء"), ("employee_name", "الاسم"),
                          ("decision_no", "رقم القرار")],
        "order": "from_date DESC",
        # مفيش عمود قسم في القرارات: الفلتر على نوع القرار + المنطقة + فترة من التاريخ
        "filters": [("decision_type", "نوع القرار"), ("region", "المنطقة")],
        "date_field": "from_date",
        "due_field": "to_date", "answer_field": "answer",
    },
    "store_moves": {
        "table": "store_moves", "title": "الحافز", "singular": "حركة حافز",
        "fields": [("employee_code", "رقم الأداء", "employee"),
                   ("employee_name", "اسم الموظف", "text"),
                   ("admin", "الإدارة", "text"), ("region", "المنطقة", "region"),
                   ("amount", "قيمة الحافز", "number"), ("month", "الشهر", "text"),
                   ("note", "ملاحظات", "textarea")],
        "list": [("employee_code", "رقم الأداء"), ("employee_name", "الاسم"),
                 ("region", "المنطقة"), ("amount", "القيمة"), ("month", "الشهر")],
        "search": ["employee_name", "employee_code", "month", "region"],
        "search_fields": [("employee_code", "رقم الأداء"), ("employee_name", "الاسم")],
    },
    "transactions": {
        "table": "transactions", "title": "المعاملات", "singular": "معاملة",
        "fields": [("direction", "وارد/صادر", "text"), ("code", "رقم الأداء", "employee"),
                   ("name", "اسم الموظف", "text"), ("region", "المنطقة", "region"),
                   ("authority", "جهة الإرسال", "text"), ("department", "القسم", "dept"),
                   ("from_date", "من تاريخ", "date"), ("duration", "المدة", "duration"),
                   ("interval", "الوحدة", "hidden"), ("end_date", "تاريخ الانتهاء", "date"),
                   ("subject", "الموضوع", "text"), ("note", "ملاحظات", "textarea"),
                   ("answer", "الرد", "text"), ("next_action", "الإجراء المتوقع", "next_action"),
                   ("decision_no", "رقم القرار", "text"),
                   ("date_answer", "تاريخ الرد", "date")],
        "list": [("direction", "النوع"), ("code", "رقم الأداء"), ("name", "الاسم"),
                 ("department", "القسم"), ("subject", "الموضوع"),
                 ("from_date", "من تاريخ"), ("end_date", "إلى تاريخ"),
                 ("next_action", "الإجراء المتوقع"), ("answer", "الرد"),
                 ("date_answer", "تاريخ الرد")],
        "answers": True,
        "search": ["name", "code", "subject", "note", "department", "decision_no"],
        "search_fields": [("code", "رقم الأداء"), ("name", "الاسم"),
                          ("subject", "الموضوع"), ("decision_no", "رقم القرار")],
        "order": "from_date DESC",
        "filters": [("department", "القسم")],
        "date_field": "from_date",
        "due_field": "end_date", "answer_field": "answer",
    },
    "attendance": {
        "table": "attendance", "title": "الحضور والانصراف", "singular": "سجل حضور",
        "fields": [("code", "رقم الأداء", "employee"), ("name", "اسم الموظف", "text"),
                   ("gender", "النوع", "text"), ("religion", "الديانة", "text"),
                   ("level", "المستوى", "text"), ("dependency", "التبعية", "text"),
                   ("region", "المنطقة", "region"), ("site", "الموقع", "text"),
                   ("check_in", "الحضور", "text"), ("check_out", "الانصراف", "text"),
                   ("note", "ملاحظات", "textarea"),
                   ("from_date", "من تاريخ", "date"), ("to_date", "إلى تاريخ", "date")],
        "list": [("code", "رقم الأداء"), ("name", "الاسم"), ("job_title", "الوظيفة"),
                 ("department", "القسم"), ("region", "المنطقة"),
                 ("site", "الموقع"), ("check_in", "الحضور"), ("check_out", "الانصراف"),
                 ("from_date", "من تاريخ"), ("to_date", "إلى تاريخ")],
        "search": ["name", "code", "site", "region"],
        "search_fields": [("code", "رقم الأداء"), ("name", "الاسم")],
    },
}

PAGE_SIZE = 50

MASTER_FIELDS = ("job_title", "job_code_title", "department", "region", "site")


def attendance_with_master(conn, rows):
    """أحدث سجل حضور لكل موظف بياخد بياناته الوظيفية من ملف الموظفين.

    القاعدة: السجلات القديمة بتفضل بقيمها زي ما اتسجلت (تاريخ)، وأحدث سجل لكل موظف
    بيظهر بالوظيفة والقسم والمنطقة والموقع الحاليين من ملفه، عشان الترقية أو نقل القسم
    يبان في الحضور. السجل اللي بياخد من الملف بيتعلّم `_master` عشان يظهر على الشاشة.
    """
    items = [dict(row) for row in rows]
    if not items:
        return items
    latest = {}
    for item in items:
        code = str(item.get("code") or "").strip()
        if not code:
            continue
        stamp = (str(item.get("from_date") or ""), item.get("id") or 0)
        if code not in latest or stamp > latest[code][0]:
            latest[code] = (stamp, item.get("id"))
    latest_ids = {value[1] for value in latest.values()}
    masters = {}
    codes = list(latest)
    for start in range(0, len(codes), 400):
        chunk = codes[start:start + 400]
        rows_db = conn.execute(
            "SELECT code, job_title, job_code_title, department, region, site FROM employees"
            " WHERE code IN (%s)" % ", ".join("?" for _ in chunk), chunk).fetchall()
        for row in rows_db:
            masters[str(row["code"] or "").strip()] = dict(row)
    for item in items:
        item.setdefault("job_title", "")
        item.setdefault("department", "")
        item["_master"] = False
        code = str(item.get("code") or "").strip()
        master = masters.get(code)
        if not master or item.get("id") not in latest_ids:
            continue
        item["job_title"] = master.get("job_title") or master.get("job_code_title") or ""
        item["department"] = master.get("department") or ""
        item["region"] = master.get("region") or item.get("region") or ""
        item["site"] = master.get("site") or item.get("site") or ""
        item["_master"] = True
    return items


def _entity(name):
    entity = ENTITIES.get(name)
    if entity is None:
        return None
    return entity


def _record_images(conn, row):
    """صور السجل القديمة من الأكسس (images.id2 = entry_id) — بتظهر في صفحة السجل."""
    try:
        import archive_images
        return archive_images.for_record(conn, row)
    except Exception:                 # noqa: BLE001 — الصور مش أساس لعرض السجل
        return []


def _connect():
    from flask import current_app
    return db.connect(current_app.config["DB_PATH"])


def _filters(conn, entity, args):
    """يبني شرط القايمة من نفس الفلاتر — بيستخدمه العرض والزر الجماعي.

    الزر الجماعي بيبعت نفس الـquery string اللي الشاشة مفتوحة بيه، فاللي بيتختم
    هو النتائج المفلترة اللي قدامه بالظبط، مش الجدول كله.
    """
    q = (args.get("q") or "").strip()
    d_no = (args.get("d_no") or "").strip()
    where, params = [], []
    order_prefix, order_params = "", []
    if q and entity["search"]:
        like = "%" + q + "%"
        where.append("(" + " OR ".join("%s LIKE ?" % col for col in entity["search"]) + ")")
        params += [like] * len(entity["search"])
        # المطابقة بالظبط الأول: اللي كوده/رقمه = نص البحث يطلع قبل اللي فيه النص
        code_field = entity.get("code_field") or (
            "employee_code" if "employee_code" in entity["search"] else
            "code" if "code" in entity["search"] else "")
        if code_field:
            order_prefix += "CASE WHEN %s = ? THEN 0 ELSE 1 END, " % code_field
            order_params.append(q)
    # خانات بحث منفصلة (رقم الأداء / الاسم / الموضوع / رقم القرار) — كلها AND مع بعض
    for column, _label in entity.get("search_fields", []):
        value = (args.get("s_" + column) or "").strip()
        if not value:
            continue
        where.append("%s LIKE ?" % column)
        params.append("%" + value + "%")
        # اللي مطابق بالظبط يطلع الأول
        order_prefix += "CASE WHEN %s = ? THEN 0 ELSE 1 END, " % column
        order_params.append(value)
    # خانة رقم القرار القديمة (d_no) — بتشتغل زي الأول لو مش مستخدمة الخانة المنفصلة
    if d_no and not (args.get("s_decision_no") or "").strip() \
            and entity.get("decision_field", "decision_no") in entity.get("columns", []) + \
            [f[0] for f in entity.get("fields", [])]:
        where.append("(decision_no = ? OR decision_no LIKE ?)")
        params += [d_no, "%" + d_no + "%"]
        order_prefix += "CASE WHEN decision_no = ? THEN 0 ELSE 1 END, "
        order_params.append(d_no)
    active_filters = {}
    filter_values = {}
    for column, label in entity.get("filters", []):
        # الفلتر ممكن ييجي بأكتر من قيمة (نفس العمود متكرر في الرابط) — زي
        # عداد «تكليف» اللي بيجمع «تكليف» و«تجديد تكليف» و«انتهاء تكليف».
        chosen_list = [value.strip() for value in args.getlist("f_" + column)
                       if value and value.strip()]
        chosen = chosen_list[0] if chosen_list else ""
        active_filters[column] = chosen
        filter_values[column] = conn.execute(
            "SELECT %s v, COUNT(*) c FROM %s WHERE %s IS NOT NULL AND TRIM(%s)<>''"
            " GROUP BY %s ORDER BY c DESC LIMIT 300"
            % (column, entity["table"], column, column, column)).fetchall()
        if len(chosen_list) == 1:
            where.append("%s = ?" % column)
            params.append(chosen_list[0])
        elif chosen_list:
            where.append("%s IN (%s)" % (column, ",".join("?" * len(chosen_list))))
            params += chosen_list
    start = (args.get("start") or "").strip()
    end = (args.get("end") or "").strip()
    date_field = entity.get("date_field")
    if date_field and start:
        where.append("%s >= ?" % date_field)
        params.append(start)
    if date_field and end:
        where.append("%s <= ?" % date_field)
        params.append(end)
    due_state = (args.get("due") or "").strip()
    due_label = ""
    if due_state and entity.get("due_field"):
        import datetime
        import due as due_mod
        today = datetime.date.fromisoformat(db.today_cairo())
        try:
            window = int(db.get_setting(conn, "due_window_days", "30") or 30)
        except (TypeError, ValueError):
            window = 30
        try:
            lookback = int(db.get_setting(conn, "due_lookback_days", "90") or 90)
        except (TypeError, ValueError):
            lookback = 90
        extra = due_mod.CONVERTED_CLAUSE if entity["table"] == "transactions" else None
        clause, clause_params = due_mod.condition(due_state, entity["due_field"],
                                                  entity.get("answer_field", "answer"),
                                                  today, window, lookback, extra)
        if clause:
            where.append(clause)
            params += clause_params
            due_label = dict(due_mod.STATES).get(due_state, "")
    search_values = {column: (args.get("s_" + column) or "").strip()
                     for column, _label in entity.get("search_fields", [])}
    return {"q": q, "d_no": d_no, "where": where, "params": params,
            "search_values": search_values,
            "active_filters": active_filters, "filter_values": filter_values,
            "start": start, "end": end, "due_state": due_state, "due_label": due_label,
            "order_prefix": order_prefix, "order_params": order_params}


def _query_from_form():
    """نفس فلاتر الشاشة اللي جاية مع الفورم (qs = query string)."""
    import urllib.parse
    from werkzeug.datastructures import MultiDict
    return MultiDict(urllib.parse.parse_qsl(request.form.get("qs") or ""))


@bp.route("/<entity_name>/")
def list_view(entity_name):
    entity = _entity(entity_name)
    if entity is None:
        return redirect(url_for("dashboard"))
    # شاشة واحدة للكل (قرار المستخدم ٢٠/١٢/٢٠٢٦): زيارة القايمة القديمة من غير فلاتر
    # بتحوّل على «المعاملات والقرارات». لو فيه فلاتر (مواعيد/قسم/بحث) بنعرض القايمة
    # زي ما هي عشان عدّادات الرئيسية وروابط «المواعيد القادمة» تفضل شغالة.
    if entity_name in ("transactions", "decisions") and not request.args:
        # الزيارة العادية (من غير أي فلتر) بتحوّل على الشاشة الموحدة. أي فلتر أو بحث
        # (?q= / ?due= / ?f_... / ?page=) بيعرض القايمة القديمة زي ما هي، لأن
        # عدّادات الرئيسية والبحث والفلترة لسه بيستخدموها.
        return redirect(url_for("records.index", kind="transaction"
                                if entity_name == "transactions" else "decision"))
    conn = _connect()
    page = max(int(request.args.get("page") or 1), 1)
    filters = _filters(conn, entity, request.args)
    q = filters["q"]
    d_no = filters["d_no"]
    where, params = filters["where"], filters["params"]
    active_filters = filters["active_filters"]
    filter_values = filters["filter_values"]
    start, end = filters["start"], filters["end"]
    due_state, due_label = filters["due_state"], filters["due_label"]
    origin = ""
    origin_counts = {}
    if entity_name == "note_types":
        # المصدر: nots = جدول tpl_NOTS في الأكسس / legacy = قايمة قديمة / records / manual
        for row in conn.execute("SELECT COALESCE(origin,'legacy') o, COUNT(*) c FROM note_types"
                                " GROUP BY 1"):
            origin_counts[row["o"]] = row["c"]
        origin = (request.args.get("origin") or "").strip()
        if not origin:
            # الافتراضي: ملاحظات الأكسس بس (قرار المستخدم ٢٠/١٢) — الباقي مخفي مش محذوف
            origin = "nots" if origin_counts.get("nots") else "all"
        if origin != "all":
            where.append("COALESCE(origin,'legacy') = ?")
            params.append(origin)
    sql = "SELECT * FROM %s" % entity["table"]
    if where:
        sql += " WHERE " + " AND ".join(where)
    order = entity.get("order", "id DESC")
    order_sql = filters["order_prefix"] + order
    order_params = filters["order_params"]
    total = conn.execute("SELECT COUNT(*) c FROM (%s)" % sql, params).fetchone()["c"]
    rows = conn.execute(sql + " ORDER BY " + order_sql + " LIMIT ? OFFSET ?",
                        params + order_params + [PAGE_SIZE, (page - 1) * PAGE_SIZE]).fetchall()
    if entity_name == "attendance":
        rows = attendance_with_master(conn, rows)
    files_map = {}
    if entity_name in ("transactions", "decisions") and rows:
        import record_files
        owner = record_files.OWNER_TYPES[entity_name]
        files_map = record_files.counts(conn, owner, [row["id"] for row in rows])
    conn.close()
    answers = []
    if entity.get("answers"):
        from views_entry import answer_choices
        conn = _connect()
        answers = answer_choices(conn)
        conn.close()
    return render_template("list.html", entity=entity, entity_name=entity_name, rows=rows,
                           q=q, d_no=d_no, page=page, pages=max((total + PAGE_SIZE - 1) // PAGE_SIZE, 1),
                           total=total, files_map=files_map, active_filters=active_filters,
                           filter_values=filter_values, start=start, end=end,
                           answers=answers, next_url=request.full_path,
                           due_state=due_state, due_label=due_label,
                           search_values=filters.get("search_values", {}),
                           has_decision=any(field[0] == entity.get("decision_field", "decision_no")
                                            for field in entity.get("fields", [])),
                           has_decision_box=any(column == "decision_no"
                                                for column, _label in entity.get("search_fields", [])),
                           origin=origin, origin_counts=origin_counts)


@bp.route("/<entity_name>/answer-all", methods=["POST"])
def answer_all(entity_name):
    """«تم التنفيذ» جماعي على النتائج المفلترة اللي على الشاشة (مش الجدول كله).

    بيختم الرد «تم الرد» وتاريخ اليوم، وما بيمسحش تاريخ رد مكتوب قبل كده.
    وبيقول قبل/بعد كام صف فاضل ردّه.
    """
    entity = _entity(entity_name)
    if entity is None or not entity.get("answers"):
        return redirect(url_for("dashboard"))
    conn = _connect()
    filters = _filters(conn, entity, _query_from_form())
    where, params = filters["where"], filters["params"]
    table = entity["table"]
    clause = (" WHERE " + " AND ".join(where)) if where else ""
    unanswered = "TRIM(COALESCE(answer,'')) IN ('', 'لم يتم الرد')"
    before = conn.execute("SELECT COUNT(*) c FROM %s%s%s"
                          % (table, clause, (" AND " if where else " WHERE ") + unanswered),
                          params).fetchone()["c"]
    today = db.today_cairo()
    # صفوف «لم يتم الرد» تاريخها بيتفضّى الأول، فما ينفعش يفضل تاريخ قديم معلّق
    import answer_rule
    answer_rule.normalise_table(conn, table)
    cur = conn.execute(
        "UPDATE %s SET answer='تم الرد',"
        " date_answer=CASE WHEN TRIM(COALESCE(date_answer,''))='' THEN ? ELSE date_answer END"
        " WHERE id IN (SELECT id FROM %s%s)" % (table, table, clause),
        [today] + params)
    stamped = cur.rowcount
    after = conn.execute("SELECT COUNT(*) c FROM %s%s%s"
                         % (table, clause, (" AND " if where else " WHERE ") + unanswered),
                         params).fetchone()["c"]
    db.audit(conn, session["user"]["username"], "update", table, "",
             "answer-all %s: %d" % (entity_name, stamped))
    conn.commit()
    conn.close()
    flash("تم التنفيذ على النتائج المفلترة: %d صف اتختم بتاريخ %s — كان فاضل %d، بقى %d"
          % (stamped, today, before, after), "ok")
    back = request.form.get("next") or url_for("crud.list_view", entity_name=entity_name)
    if not back.startswith("/") or back.startswith("//"):
        back = url_for("crud.list_view", entity_name=entity_name)
    return redirect(back)


@bp.route("/<entity_name>/<int:row_id>/answer", methods=["POST"])
def quick_answer(entity_name, row_id):
    """إجراء سريع من القائمة: يسجّل الرد المختار ويختم تاريخ اليوم بتوقيت القاهرة.

    التاريخ المخزَّن ما بيتحسبش تاني: لو الصف عنده تاريخ رد مكتوب، بيتساب زي ما هو.
    """
    from views_entry import answer_choices
    entity = _entity(entity_name)
    if entity is None or not entity.get("answers"):
        return redirect(url_for("dashboard"))
    answer = (request.form.get("answer") or "").strip()
    back = request.form.get("next") or url_for("crud.list_view", entity_name=entity_name)
    if not back.startswith("/") or back.startswith("//"):
        back = url_for("crud.list_view", entity_name=entity_name)
    conn = _connect()
    row = conn.execute("SELECT * FROM %s WHERE id=?" % entity["table"], (row_id,)).fetchone()
    if row is None:
        conn.close()
        flash("السجل غير موجود", "error")
        return redirect(back)
    if not answer:
        conn.close()
        flash("اختر الرد الأول", "error")
        return redirect(back)
    # «لم يتم الرد» = تاريخ الرد فاضي مهما كان المحفوظ (قاعدة المستخدم 19 ديسمبر)
    import answer_rule
    answer, _cleared = answer_rule.apply(answer, "")
    # «تسجيل الرد» إجراء صريح: بيسجّل تاريخ النهارده لو مفيش تاريخ محفوظ.
    # (حفظ/تعديل سجل مش بيسجّل تاريخ لوحده — طلب المستخدم 19 ديسمبر)
    date_answer = (row["date_answer"] or "").strip()
    stamped = False
    if answer_rule.is_pending(answer):
        date_answer = ""
    elif not date_answer:
        date_answer = db.today_cairo()
        stamped = True
    conn.execute("UPDATE %s SET answer=?, date_answer=? WHERE id=?" % entity["table"],
                 (answer, date_answer, row_id))
    db.audit(conn, session["user"]["username"], "update", entity["table"], row_id,
             "answer=%s date=%s%s" % (answer, date_answer,
                                      " (مختوم)" if stamped else " (تاريخ محفوظ)"))
    conn.commit()
    conn.close()
    flash("تم تسجيل «%s» بتاريخ %s%s"
          % (answer, date_answer, "" if stamped else " (التاريخ المكتوب قبل كده ما اتغيرش)"), "ok")
    return redirect(back)


DATE_SHAPE = re.compile(r"^\d{4}-\d{2}-\d{2}$")

DIGITS = {ord("٠") + i: ord("0") + i for i in range(10)}
DIGITS.update({ord("۰") + i: ord("0") + i for i in range(10)})


def _normalise_digits(value):
    """يرجّع الأرقام العربية (٢٣) أرقامًا إنجليزية قبل الحفظ.

    المتصفح بيرفض «٢٣» في خانة type=number من غير ما يقول سبب، فالتحويل بيحصل
    هنا عشان الرقم يتقبل زي ما هو مكتوب.
    """
    if not isinstance(value, str):
        return value
    return value.translate(DIGITS).replace("٫", ".").replace("٬", "").strip()


def _table_rules(conn, table):
    """خصائص الأعمدة من قاعدة البيانات نفسها: إلزامي، نوعه، وفريد."""
    rules = {}
    for row in conn.execute("PRAGMA table_info(%s)" % table):
        rules[row["name"]] = {"notnull": bool(row["notnull"]),
                              "type": (row["type"] or "").upper(), "unique": False}
    for index in conn.execute("PRAGMA index_list(%s)" % table):
        if not index["unique"]:
            continue
        for column in conn.execute("PRAGMA index_info(%s)" % index["name"]):
            if column["name"] in rules:
                rules[column["name"]]["unique"] = True
    return rules


def _check(conn, entity, data, row_id=None):
    """يتحقق من القيم قبل الكتابة ويرجع رسائل بالعربي بدل صفحة خطأ.

    بيتغطى: خانة إلزامية فاضية، قيمة مكررة في عمود فريد، رقم غير رقمي، تاريخ
    مش بالشكل yyyy-mm-dd. الأعمدة النصية في SQLite مش بتفرض طول، فمفيش خطأ طول
    ممكن يحصل من قاعدة البيانات أصلًا.
    """
    rules = _table_rules(conn, entity["table"])
    labels = {field[0]: field[1] for field in entity["fields"]}
    errors = []
    for column, value in list(data.items()):
        rule = rules.get(column, {})
        label = labels.get(column, column)
        kind = rule.get("type", "")
        if rule.get("notnull") and value == "":
            errors.append("%s مطلوب" % label)
            continue
        if value == "":
            if any(token in kind for token in ("INT", "REAL", "NUM", "DEC")):
                data[column] = None        # خانة رقمية فاضية = NULL مش نص فاضي
            continue
        if "INT" in kind:
            try:
                data[column] = int(float(value))
            except (TypeError, ValueError):
                errors.append("%s لازم يكون رقمًا صحيحًا" % label)
                continue
        elif "REAL" in kind or "NUM" in kind or "DEC" in kind:
            try:
                data[column] = float(value)
            except (TypeError, ValueError):
                errors.append("%s لازم يكون رقمًا" % label)
                continue
        if column.endswith("_date") and not DATE_SHAPE.match(value):
            errors.append("%s لازم يكون تاريخًا بالشكل 2026-12-31" % label)
            continue
        if rule.get("unique"):
            sql = "SELECT id FROM %s WHERE %s=?" % (entity["table"], column)
            params = [value]
            if row_id is not None:
                sql += " AND id<>?"
                params.append(row_id)
            if conn.execute(sql, params).fetchone():
                errors.append("%s «%s» موجود بالفعل" % (label, value))
    return data, errors


def _write(conn, entity, data, row_id=None):
    """ينفّذ الإضافة أو التعديل، ويرجع رسالة عربية لو قاعدة البيانات رفضت."""
    try:
        if row_id is None:
            columns = ", ".join(data.keys())
            marks = ", ".join("?" for _ in data)
            conn.execute("INSERT INTO %s (%s) VALUES (%s)"
                         % (entity["table"], columns, marks), list(data.values()))
        else:
            sets = ", ".join("%s=?" % key for key in data)
            conn.execute("UPDATE %s SET %s WHERE id=?" % (entity["table"], sets),
                         list(data.values()) + [row_id])
        return None
    except sqlite3.IntegrityError as exc:
        text = str(exc)
        if "UNIQUE" in text:
            column = text.rsplit(".", 1)[-1].strip()
            label = {field[0]: field[1] for field in entity["fields"]}.get(column, column)
            return "%s «%s» موجود بالفعل" % (label, data.get(column, ""))
        if "NOT NULL" in text:
            column = text.rsplit(".", 1)[-1].strip()
            label = {field[0]: field[1] for field in entity["fields"]}.get(column, column)
            return "%s مطلوب" % label
        return "البيانات مش مقبولة: %s" % text
    except sqlite3.Error as exc:
        return "قاعدة البيانات رفضت الحفظ: %s" % exc


@bp.route("/attendance/lookup")
def attendance_lookup():
    """بحث برقم الأداء لشاشة إضافة سجل حضور: الاسم والقسم والمنطقة + تاريخه المسجّل.

    ما بيعملش أي صف: بيرجّع بيانات الموظف وسجلات الحضور القديمة بس، عشان يشوفها
    قبل ما يضيف سجل جديد بتاريخ جديد.
    """
    from flask import jsonify
    from views_entry import find_employees, normalize_code
    code = request.args.get("code") or ""
    conn = _connect()
    matches = find_employees(conn, code)
    if not matches:
        conn.close()
        return jsonify({"status": "not_found", "code": normalize_code(code)})
    if len(matches) > 1:
        conn.close()
        return jsonify({"status": "ambiguous",
                        "candidates": [{"code": m["code"], "name": m["name"]}
                                       for m in matches[:10]]})
    employee = matches[0]
    history = conn.execute(
        "SELECT from_date, to_date, site, check_in, check_out, note FROM attendance"
        " WHERE TRIM(code)=? ORDER BY from_date DESC, id DESC LIMIT 30",
        ((employee["code"] or "").strip(),)).fetchall()
    conn.close()
    return jsonify({"status": "ok",
                    "employee": {"code": employee["code"], "name": employee["name"],
                                 "department": employee["department"] or "",
                                 "region": employee["region"] or ""},
                    "history": [dict(row) for row in history]})


@bp.route("/<entity_name>/new", methods=["GET", "POST"])
def create_view(entity_name):
    entity = _entity(entity_name)
    if entity is None:
        return redirect(url_for("dashboard"))
    # القرارات والمعاملات لهما شاشة إدخال واحدة (views_entry)
    if request.method == "GET" and entity_name in ("decisions", "transactions"):
        kind = "decision" if entity_name == "decisions" else "transaction"
        return redirect(url_for("entry.entry", kind=kind))
    conn = _connect()
    if request.method == "POST":
        data = {f[0]: _normalise_digits((request.form.get(f[0]) or "").strip())
                for f in entity["fields"]}
        if entity_name == "note_types" and not (data.get("origin") or "").strip():
            data["origin"] = "manual"      # مضافة من الشاشة بإيد المستخدم
        data, errors = _check(conn, entity, data)
        if entity_name == "decisions":
            import durations
            for field in ("duration_years", "duration_months", "duration_days"):
                if request.form.get(field) is not None:
                    data[field] = _normalise_digits((request.form.get(field) or "").strip())
            source = (request.form.get("date_source") or "").strip()
            hand_date = (data.get("to_date") or "").strip()
            if source == "to_date" and hand_date:
                parts = durations.split(data.get("from_date"), hand_date)
                if parts:
                    data["duration_years"], data["duration_months"], data["duration_days"] = parts
            elif not hand_date or source == "duration":
                data["to_date"] = durations.end_date(data.get("from_date"),
                                                     data.get("duration_years"),
                                                     data.get("duration_months"),
                                                     data.get("duration_days"))
        problem = _write(conn, entity, data) if not errors else None
        if problem:
            errors.append(problem)
        if errors:
            options = _options(conn)
            conn.close()
            return render_template("form.html", entity=entity, entity_name=entity_name,
                                   row=data, options=options, errors=errors,
                                   record_images=[]), 200
        if entity["table"] == "decisions":
            import experience
            experience.refresh_stored(conn, [data.get("employee_code")] if data.get("employee_code") else None)
        db.audit(conn, session["user"]["username"], "create", entity["table"], "",
                 data.get("name") or data.get("title") or "")
        conn.commit()
        conn.close()
        flash("تمت الإضافة", "ok")
        return redirect(url_for("crud.list_view", entity_name=entity_name))
    options = _options(conn)
    conn.close()
    return render_template("form.html", entity=entity, entity_name=entity_name, row={},
                           options=options, errors=[])


@bp.route("/<entity_name>/<int:row_id>/edit", methods=["GET", "POST"])
def edit_view(entity_name, row_id):
    entity = _entity(entity_name)
    if entity is None:
        return redirect(url_for("dashboard"))
    conn = _connect()
    row = conn.execute("SELECT * FROM %s WHERE id=?" % entity["table"], (row_id,)).fetchone()
    if row is None:
        conn.close()
        flash("السجل غير موجود", "error")
        return redirect(url_for("crud.list_view", entity_name=entity_name))
    if request.method == "POST":
        data = {f[0]: _normalise_digits((request.form.get(f[0]) or "").strip())
                for f in entity["fields"]}
        # تاريخ الانتهاء في المعاملات محسوب: نعيد حسابه فقط لو تغيّر أحد مدخلاته الثلاثة،
        # وإلا نُبقي القيمة المخزَّنة (بعض صفوفه القديمة كُتب تاريخ انتهائها يدويًا في Access).
        if entity["table"] == "transactions":
            import cases
            def _text(value):
                if value is None:
                    return ""
                if isinstance(value, float) and value.is_integer():
                    value = int(value)
                return str(value).strip()

            inputs_changed = any(
                (request.form.get(key) or "").strip() != _text(row[key])
                for key in ("from_date", "duration", "interval"))
            if inputs_changed:
                duration_text = str(data.get("duration") or "").strip()
                try:
                    duration_value = float(duration_text) if duration_text else None
                except ValueError:
                    duration_value = None
                if duration_value is not None and duration_value <= 0:
                    errors = list(errors) + ["المدة لازم تكون أكبر من صفر — مش %s"
                                             % duration_text]
                else:
                    data["end_date"] = cases._compute_end(data.get("from_date", ""),
                                                          data.get("duration", ""),
                                                          data.get("interval", ""))
            else:
                data["end_date"] = (row["end_date"] or "")
            # تاريخ الرد بإيد المستخدم بس — مفيش ختم بتاريخ النهارده (طلب المستخدم 19 ديسمبر)
        if entity["table"] == "decisions":
            # «إلى تاريخ» يتحسب من المدة لو ما اتكتبش يدويًا (زي شاشة الإدخال)
            import durations
            source = (request.form.get("date_source") or "").strip()
            hand_date = (data.get("to_date") or "").strip()
            if source == "to_date" and hand_date:
                parts = durations.split(data.get("from_date"), hand_date)
                if parts:
                    data["duration_years"], data["duration_months"], data["duration_days"] = parts
            elif not hand_date or source == "duration":
                data["to_date"] = durations.end_date(data.get("from_date"),
                                                     data.get("duration_years"),
                                                     data.get("duration_months"),
                                                     data.get("duration_days"))
        # «لم يتم الرد» = تاريخ الرد فاضي في أي جدول فيه العمودين
        import answer_rule
        answer_rule.clean_data(data)
        data, errors = _check(conn, entity, data, row_id)
        record_images = _record_images(conn, row)
        problem = _write(conn, entity, data, row_id) if not errors else None
        if problem:
            errors.append(problem)
        if errors:
            options = _options(conn)
            conn.close()
            return render_template("form.html", entity=entity, entity_name=entity_name,
                                   row=data, options=options, errors=errors,
                                   next_actions=("تجديد تكليف", "تقييد", "إنهاء خدمة", "بدون"),
                                   record_images=record_images), 200
        details = ""
        if entity["table"] == "transactions":
            # رقم القرار مابقاش يغيّر نوع السجل (قرار المستخدم ٢٠/١٢): النوع هو نوع الجدول،
            # والتحويل لقرار بيحصل بس لما المستخدم يختاره من شاشة السؤال.
            before = (row["decision_no"] or "").strip() if "decision_no" in row.keys() else ""
            after = (data.get("decision_no") or "").strip()
            if before != after:
                details = "رقم القرار: %s → %s (النوع زي ما هو)" % (before or "—", after or "—")
        db.audit(conn, session["user"]["username"], "update", entity["table"], row_id, details)
        conn.commit()
        ask_convert = False
        if entity["table"] == "transactions":
            has_number = bool((data.get("decision_no") or "").strip())
            converted = conn.execute("SELECT converted_to_decision FROM transactions WHERE id=?",
                                     (row_id,)).fetchone()
            ask_convert = has_number and not (converted and converted["converted_to_decision"])
            # رقم القرار اتشال؟ المعاملة ترجع معاملة عادية: العلامة بترجع صفر لوحدها
            # (قرار المستخدم ٢١/١٢) فترجع تظهر في المواعيد والعدّادات.
            if not has_number and converted and converted["converted_to_decision"]:
                conn.execute("UPDATE transactions SET converted_to_decision=0 WHERE id=?",
                             (row_id,))
                # القرار اللي اتولد من المعاملة بيتعلّم «ملغي» (مش بيتمسح): بيختفي من
                # المواعيد والعدّادات، ويفضل ظاهر في سجلات القرارات ومربوط بالمعاملة.
                conn.execute("UPDATE decisions SET canceled=1"
                             " WHERE source_transaction_id=? AND COALESCE(canceled,0)=0",
                             (row_id,))
                conn.commit()
                details = (details + " · " if details else "") + "اتشال رقم القرار: رجعت معاملة"
        conn.close()
        flash("تم الحفظ", "ok")
        if entity["table"] == "transactions":
            import views_entry
            if (str(data.get("duration") or "").strip()
                    and not str(data.get("interval") or "").strip()):
                flash(views_entry.NO_UNIT_WARNING, "error")
            if ask_convert:
                # سؤال واضح، والافتراضي ما بيتغيّرش تلقائي: مفيش تحويل غير بضغطته
                return redirect(url_for("crud.convert_prompt", row_id=row_id))
        return redirect(url_for("crud.list_view", entity_name=entity_name))
    options = _options(conn)
    record_images = _record_images(conn, row)
    attachments = []
    owner = {"transactions": "transaction", "decisions": "decision"}.get(entity["table"])
    if owner:
        import record_files
        attachments = record_files.for_owner(conn, owner, row_id)
    conn.close()
    return render_template("form.html", entity=entity, entity_name=entity_name, row=row,
                           options=options, attachments=attachments,
                           next_actions=("تجديد تكليف", "تقييد", "إنهاء خدمة", "بدون"),
                           record_images=record_images)


# ---------------------------------------------------------------------------
# تحويل معاملة لقرار (قرار المستخدم ٢٠/١٢) — يدوي بس، ومفيش تحويل جماعي
# ---------------------------------------------------------------------------

@bp.route("/transactions/<int:row_id>/convert", methods=["GET", "POST"])
def convert_prompt(row_id):
    """بعد كتابة رقم قرار على معاملة: «تحوّل المعاملة لقرار؟» — تحويل / سيبها معاملة."""
    conn = _connect()
    row = conn.execute("SELECT * FROM transactions WHERE id=?", (row_id,)).fetchone()
    if row is None:
        conn.close()
        flash("المعاملة مش موجودة", "error")
        return redirect(url_for("crud.list_view", entity_name="transactions"))
    if request.method == "GET":
        conn.close()
        return render_template("convert_prompt.html", row=row)
    choice = (request.form.get("choice") or "").strip()
    if choice != "convert":
        conn.close()
        flash("سِبتها معاملة زي ما هي — تقدر تحوّلها في أي وقت من «مراجعة قرارات من غير تحويل»", "ok")
        return redirect(url_for("crud.list_view", entity_name="transactions"))
    decision_id = convert_transaction(conn, row)
    db.audit(conn, session["user"]["username"], "create", "decisions", decision_id,
             "تحويل المعاملة %d لقرار" % row_id)
    conn.commit()
    conn.close()
    flash("اتحوّلت لقرار رقم %s — القرار والمعاملة مربوطين ببعض" % (row["decision_no"] or ""), "ok")
    return redirect(url_for("crud.edit_view", entity_name="decisions", row_id=decision_id))


def convert_transaction(conn, row):
    """ينشئ قرار من معاملة ويربط الاتنين. بيرجّع رقم القرار الجديد."""
    existing = conn.execute("SELECT id FROM decisions WHERE source_transaction_id=?",
                            (row["id"],)).fetchone()
    if existing:
        return existing["id"]
    cur = conn.execute(
        "INSERT INTO decisions(employee_code, employee_name, decision_type, decision_no,"
        " from_date, to_date, region, notes, answer, date_answer, next_action,"
        " source_transaction_id, created_at)"
        " VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)",
        (row["code"], row["name"], row["department"] or "قرار", row["decision_no"],
         row["from_date"], row["end_date"], row["region"], row["subject"],
         row["answer"], row["date_answer"],
         (row["next_action"] if "next_action" in row.keys() else ""), row["id"], db.now()))
    conn.execute("UPDATE transactions SET converted_to_decision=1 WHERE id=?", (row["id"],))
    return cur.lastrowid


@bp.route("/records/unconverted")
def unconverted():
    """مراجعة: معاملات عندها رقم قرار ولسه ما اتحوّلتش — التحويل يدوي لكل سجل."""
    conn = _connect()
    rows = conn.execute(
        "SELECT * FROM transactions WHERE TRIM(COALESCE(decision_no,''))<>''"
        " AND COALESCE(converted_to_decision,0)=0 ORDER BY COALESCE(from_date,'') DESC"
    ).fetchall()
    total = len(rows)
    converted = conn.execute("SELECT COUNT(*) c FROM transactions"
                             " WHERE COALESCE(converted_to_decision,0)=1").fetchone()["c"]
    conn.close()
    return render_template("unconverted.html", rows=rows, total=total, converted=converted)


@bp.route("/records/unconverted/<int:row_id>/convert", methods=["POST"])
def unconverted_convert(row_id):
    conn = _connect()
    row = conn.execute("SELECT * FROM transactions WHERE id=?", (row_id,)).fetchone()
    if row is None:
        conn.close()
        flash("المعاملة مش موجودة", "error")
        return redirect(url_for("crud.unconverted"))
    decision_id = convert_transaction(conn, row)
    db.audit(conn, session["user"]["username"], "create", "decisions", decision_id,
             "تحويل المعاملة %d لقرار (من شاشة المراجعة)" % row_id)
    conn.commit()
    conn.close()
    flash("اتحوّلت لقرار — باقي %s" % "", "ok")
    return redirect(url_for("crud.unconverted"))


@bp.route("/<entity_name>/<int:row_id>/files", methods=["GET", "POST"])
def record_files_view(entity_name, row_id):
    """مرفقات سجل واحد: عرض وفتح وإضافة أكتر من ملف، وحذف ربط ملف واحد."""
    entity = _entity(entity_name)
    import record_files
    owner = record_files.OWNER_TYPES.get(entity_name)
    if entity is None or owner is None:
        return redirect(url_for("dashboard"))
    conn = _connect()
    row = conn.execute("SELECT * FROM %s WHERE id=?" % entity["table"], (row_id,)).fetchone()
    if row is None:
        conn.close()
        flash("السجل غير موجود", "error")
        return redirect(url_for("crud.list_view", entity_name=entity_name))
    if request.method == "POST":
        if entity_name == "transactions":
            record_code, record_department = row["code"], row["department"]
            record_when = row["created_at"]
        else:
            record_code, record_department = row["employee_code"], row["decision_type"]
            record_when = row["from_date"] or row["created_at"]
        saved, rejected = record_files.save_uploads(
            request.files.getlist("files"),
            record_files.folder_parts(record_code, record_department,
                                      record_files.display_date(record_when)),
            record_department or "", root=db.attachments_root(conn))
        if saved:
            record_files.attach(conn, owner, row_id, saved, "مرفق إضافي")
            db.audit(conn, session["user"]["username"], "upload", entity["table"], row_id,
                     "files=%d rejected=%d" % (len(saved), len(rejected)))
            conn.commit()
        if rejected:
            flash("اترفض: " + "، ".join("%s (%s)" % (item["name"], item["reason"])
                                        for item in rejected), "error")
        elif not saved:
            flash("اختر ملف واحد على الأقل", "error")
        else:
            flash("تم إضافة %d مرفق." % len(saved), "ok")
        conn.close()
        return redirect(url_for("crud.record_files_view", entity_name=entity_name,
                                row_id=row_id))
    files = record_files.for_owner(conn, owner, row_id)
    images = [item for item in files if item.get("kind") == "image" and item.get("exists")]
    import archive_images
    legacy_images = archive_images.for_record(conn, row)
    conn.close()
    title = row["code"] if entity_name == "transactions" else row["employee_code"]
    name = row["name"] if entity_name == "transactions" else row["employee_name"]
    return render_template("record_files.html", entity=entity, entity_name=entity_name,
                           row_id=row_id, files=files, images=images,
                           legacy_images=legacy_images,
                           record_code=title, record_name=name,
                           limits=record_files.limits_text())


@bp.route("/<entity_name>/<int:row_id>/files/open-folder")
def open_files_folder(entity_name, row_id):
    """يفتح فولدر مرفقات السجل على جهاز المستخدم (أو يعرض المسار لو مش ويندوز)."""
    import openfolder
    import record_files
    entity = _entity(entity_name)
    if entity is None:
        return redirect(url_for("dashboard"))
    conn = _connect()
    row = conn.execute("SELECT * FROM %s WHERE id=?" % entity["table"], (row_id,)).fetchone()
    if row is None:
        conn.close()
        flash("السجل غير موجود", "error")
        return redirect(url_for("crud.list_view", entity_name=entity_name))
    rows = conn.execute("SELECT * FROM files WHERE owner_type=? AND owner_id=? ORDER BY id",
                        (record_files.OWNER_TYPES.get(entity_name, "transaction"), row_id)
                        ).fetchall()
    root = db.attachments_root(conn)
    back = url_for("crud.record_files_view", entity_name=entity_name, row_id=row_id)
    if not rows:
        conn.close()
        flash("مفيش مرفقات على السجل ده — ارفع ملف الأول.", "error")
        return redirect(back)
    folders = openfolder.folders_for_files(rows, root)
    opened, paths, messages = 0, [], []
    for folder in folders:
        ok, message, shown = openfolder.open_path(folder)
        paths.append(shown or folder)
        messages.append(message)
        if ok:
            opened += 1
    db.audit(conn, session["user"]["username"], "open_folder", entity["table"], row_id,
             "folders=%d" % len(folders))
    conn.commit()
    conn.close()
    if opened:
        flash("اتفتح %d فولدر للمرفقات." % opened, "ok")
    else:
        flash(" · ".join(messages) or "تعذّر فتح الفولدر", "error")
    flash("مكان المرفقات: " + " · ".join(paths), "ok")
    return redirect(back)


@bp.route("/<entity_name>/<int:row_id>/files/<int:file_id>/delete", methods=["POST"])
def record_file_delete(entity_name, row_id, file_id):
    """يشيل ربط الملف بالسجل. ملف بيستخدمه سجل تاني ما بيتحذفش من القرص."""
    import record_files
    owner = record_files.OWNER_TYPES.get(entity_name)
    if owner is None:
        return redirect(url_for("dashboard"))
    conn = _connect()
    linked = conn.execute("SELECT * FROM files WHERE id=? AND owner_type=? AND owner_id=?",
                          (file_id, owner, row_id)).fetchone()
    if linked is None:
        conn.close()
        flash("المرفق غير موجود على السجل ده", "error")
        return redirect(url_for("crud.record_files_view", entity_name=entity_name,
                                row_id=row_id))
    shared = conn.execute("SELECT COUNT(*) c FROM files WHERE stored_name=?",
                          (linked["stored_name"],)).fetchone()["c"]
    import trash
    trash.soft_delete(conn, "files", file_id, session["user"]["username"])
    db.audit(conn, session["user"]["username"], "delete", "files", file_id,
             linked["original_name"] or "")
    conn.commit()
    conn.close()
    if shared > 1:
        flash("اتشال من السجل ده، والملف باقي لسجل تاني بيستخدمه", "ok")
    else:
        flash("تم حذف المرفق", "ok")
    return redirect(url_for("crud.record_files_view", entity_name=entity_name, row_id=row_id))


@bp.route("/<entity_name>/<int:row_id>/delete", methods=["POST"])
def delete_view(entity_name, row_id):
    entity = _entity(entity_name)
    if entity is None:
        return redirect(url_for("dashboard"))
    conn = _connect()
    import trash
    trash_id = trash.soft_delete(conn, entity["table"], row_id, session["user"]["username"])
    if entity["table"] == "decisions":
        import experience
        experience.refresh_stored(conn, None)
    db.audit(conn, session["user"]["username"], "delete", entity["table"], row_id,
             "trash=%s" % trash_id)
    conn.commit()
    conn.close()
    flash("تم الحذف — بيرجع من شاشة المحذوفات" if trash_id else "السجل غير موجود", "ok")
    return redirect(url_for("crud.list_view", entity_name=entity_name))


@bp.route("/<entity_name>/bulk-delete", methods=["POST"])
def bulk_delete(entity_name):
    """حذف أكتر من سجل مع بعض: حذف ناعم لسلة المحذوفات + سطر في سجل النشاط."""
    entity = _entity(entity_name)
    if entity is None:
        return redirect(url_for("dashboard"))
    ids = [int(value) for value in request.form.getlist("ids") if str(value).strip().isdigit()]
    if not ids:
        flash("ما اخترتش أي سجل", "error")
        return redirect(request.referrer or url_for("crud.list_view", entity_name=entity_name))
    conn = _connect()
    import trash
    deleted = 0
    for row_id in ids:
        trash_id = trash.soft_delete(conn, entity["table"], row_id, session["user"]["username"])
        if trash_id:
            deleted += 1
            db.audit(conn, session["user"]["username"], "delete", entity["table"], row_id,
                     "bulk trash=%s" % trash_id)
    if entity["table"] == "decisions" and deleted:
        import experience
        experience.refresh_stored(conn, None)
    conn.commit()
    conn.close()
    flash("اتحذف %d سجل — بيرجعوا من شاشة المحذوفات" % deleted if deleted
          else "مفيش سجلات اتحذفت", "ok" if deleted else "error")
    return redirect(request.referrer or url_for("crud.list_view", entity_name=entity_name))


@bp.route("/<entity_name>/export.xlsx")
def export_view(entity_name):
    entity = _entity(entity_name)
    if entity is None:
        return redirect(url_for("dashboard"))
    conn = _connect()
    rows = conn.execute("SELECT * FROM %s ORDER BY id" % entity["table"]).fetchall()
    conn.close()
    headers = [label for _col, label in entity["list"]]
    data = [[row[col] for col, _label in entity["list"]] for row in rows]
    buf = xlsx_bytes(entity["title"], headers, data, sheet_name=entity["title"])
    return send_file(buf, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     as_attachment=True, download_name="%s.xlsx" % entity_name)


def _dtype_options(conn):
    return [{"value": r["name"], "label": r["name"]}
            for r in conn.execute("SELECT name FROM decision_types"
                                  " ORDER BY source_count DESC, name")]


def _options(conn):
    return {"employees": _emp_options(conn), "regions": _region_options(conn),
            "departments": _dept_options(conn), "decision_types": _dtype_options(conn)}
