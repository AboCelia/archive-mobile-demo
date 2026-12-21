"""أكواد مواقف التفريغي اليومية: قراءة الكشف وتخزين كود كل موظف في كل يوم.

الكشف («كشف تفريغى» في ملفه): صف عنوان فيه أرقام الأيام، وصف لكل موظف فيه رقم الأداء
والاسم وأكواد الأيام، وتحته صفوف بنود (المأموريات/التصاريح/الإضافي/الدقائق) بدون رقم أداء.

القواعد المتفق عليها مع المستخدم:
- أي كود فيه «؟» أو «?» = **غير معروف**.
- «#N/A» وأي خلية فاضية = **مش كود**، ومش «غير معروف».
- المنطقة من ملف الموظفين بالرقم، ولو الموظف مش موجود نستخدم عمود المنطقة في الكشف
  (region_source = "الكشف")، وبنعرض إن الموظف مش في ملف الموظفين بدل ما نشيل الصف.
"""
import re

STATUS_LABELS = ("الماموريات", "المأموريات", "التصاريح", "الاضافي", "الإضافي", "الدقائق")
NOT_A_CODE = ("#N/A", "#REF!", "#VALUE!", "#DIV/0!", "#NAME?", "#NULL!", "#NUM!")


def norm(text):
    if text is None:
        return ""
    value = str(text).replace("\u0640", "").replace("\u00a0", " ")
    return re.sub(r"\s+", " ", value).strip()


def is_code(text):
    """هل الخلية كود أصلًا؟ (#N/A والفاضي مش أكواد)."""
    value = norm(text)
    if not value or value in NOT_A_CODE or value.startswith("#"):
        return False
    return True


def is_unrecognised(text):
    """غير معروف = كود فيه علامة استفهام. الفاضي و#N/A مش غير معروفين."""
    if not is_code(text):
        return False
    value = norm(text)
    return "?" in value or "؟" in value


def _days_from_header(header):
    """أرقام الأيام وأعمدةها من صف العنوان (مش من موضع ثابت).

    صف العنوان في ملفه تواريخ حقيقية (AM2 = 'كشف يوم'!D1 وكل عمود +1)، فبناخد
    رقم اليوم من التاريخ نفسه. ولو الخلية رقم يوم عادي بناخده زي ما هو.
    """
    days = {}
    for index, cell in enumerate(header):
        if hasattr(cell, "day") and hasattr(cell, "month"):
            days[int(cell.day)] = index
            continue
        value = norm(cell)
        if value.isdigit() and 1 <= int(value) <= 31:
            days[int(value)] = index
    return days


def month_from_header(header):
    """الشهر من تواريخ صف العنوان (YYYY-MM) — أو فاضي لو العنوان أرقام أيام بس."""
    months = {}
    for cell in header:
        if hasattr(cell, "year") and hasattr(cell, "month") and hasattr(cell, "day"):
            key = "%04d-%02d" % (int(cell.year), int(cell.month))
            months[key] = months.get(key, 0) + 1
    if not months:
        return ""
    return max(months.items(), key=lambda item: item[1])[0]


def parse_sheet(rows, month, employees, cutoff=None):
    """يقرأ صفوف الكشف ويرجّع (أكواد، إحصائيات).

    employees: {كود: {"name", "region"}} من ملف الموظفين.
    cutoff: آخر يوم يُحسب (YYYY-MM-DD أو رقم يوم). الأيام بعده بتتساب فاضية —
    زي معادلة الشيت IF(TODAY()>=day_header, ...)، فما بتتعدّش غير معروفة.
    """
    import tafreegh
    rows = list(rows)
    # نفس كاشف البنية اللي بيستخدمه استيراد التفريغي: صف العناوين وأعمدة الأيام
    # ورقم الأداء والاسم — من الملف نفسه، مش من مواضع ثابتة.
    layout = tafreegh.detect_layout(rows, limit=10)
    if layout is None:
        return [], {"error": "مفيش صف عنوان فيه «رقم الأداء» وأرقام الأيام"}
    header_index = layout["header_row"]
    days = layout["days"]
    header_month = month_from_header(rows[header_index])
    if header_month:
        month = header_month
    code_col = layout["code_col"]
    name_col = layout["name_col"]
    region_col = layout["region_col"]
    cutoff_day = _cutoff_day(cutoff)
    entries = []
    employees_seen = 0
    missing_employees = 0
    for row in rows[header_index + 1:]:
        code = norm(row[code_col]) if code_col < len(row) else ""
        if not code.isdigit():
            continue                       # صفوف البنود أو صفوف مش مفهومة
        name = norm(row[name_col]) if name_col is not None and name_col < len(row) else ""
        if tafreegh.label_kind(name) is not None:
            continue                      # صف بند فرعي (مأموريات/تصاريح/…) مش موظف
        employees_seen += 1
        employee = employees.get(code)
        if employee is None:
            missing_employees += 1
            region = norm(row[region_col]) if region_col is not None and region_col < len(row) else ""
            source = "الكشف" if region else ""
        else:
            name = name or employee.get("name") or ""
            region = (employee.get("region") or "").strip()
            source = "ملف الموظفين" if region else ""
        for day, column in sorted(days.items()):
            if cutoff_day and day > cutoff_day:
                continue                      # يوم لسه ما جاش: فاضي وما بيتحسبش
            cell = row[column] if column < len(row) else None
            if not is_code(cell):
                continue
            entries.append({"day": day, "code": norm(cell), "employee_code": code,
                            "employee_name": name, "region": region,
                            "region_source": source,
                            "work_date": "%s-%02d" % (month, day)})
    stats = {"employees": employees_seen, "missing_employees": missing_employees,
             "days": len(days), "codes": len(entries)}
    return entries, stats


def parse_sheet_full(rows, month, employees, cutoff=None):
    """زي parse_sheet، وكمان بيقرا صفوف البنود الفرعية (مأموريات/تصاريح/إضافي/دقائق).

    الكشف فيه صف لكل موظف (الأكواد)، وتحته صفوف بنود بأسماء مش أرقام أداء —
    البند بيعود للموظف اللي فوقه. المقارنة كانت بتقرا الأكواد بس، فأي فرق في
    التصاريح أو المأموريات كان بيضيع (طلب المستخدم ٢١/١٢).

    يرجّع (أكواد، بنود، إحصائيات).
    """
    import tafreegh
    rows = list(rows)
    codes, stats = parse_sheet(rows, month, employees, cutoff)
    layout = tafreegh.detect_layout(rows, limit=10)
    if layout is None:
        return codes, [], stats
    header_index = layout["header_row"]
    days = layout["days"]
    name_col = layout["name_col"]
    region_col = layout["region_col"]
    cutoff_day = _cutoff_day(cutoff)
    items = []
    current = None
    for row in rows[header_index + 1:]:
        name = norm(row[name_col]) if name_col is not None and name_col < len(row) else ""
        code_cell = ""
        code_col = layout["code_col"]
        if code_col < len(row):
            code_cell = norm(row[code_col])
        if code_cell.isdigit():
            current = {"code": code_cell, "name": name}
            continue
        kind = tafreegh.label_kind(name)
        if not kind or current is None:
            continue
        employee = employees.get(current["code"]) or {}
        region = (employee.get("region") or "").strip()
        if not region and region_col is not None and region_col < len(row):
            region = norm(row[region_col])
        for day, column in sorted(days.items()):
            if cutoff_day and day > cutoff_day:
                continue
            value = tafreegh._number(row[column] if column < len(row) else None)
            if value is None or abs(value) < 0.0001:
                continue
            items.append({"day": day, "kind": kind, "value": value,
                          "employee_code": current["code"],
                          "employee_name": current["name"] or employee.get("name") or "",
                          "region": region})
    stats = dict(stats)
    stats["items"] = len(items)
    return codes, items, stats


def _cutoff_day(cutoff):
    """آخر يوم مسموح: من تاريخ كامل (YYYY-MM-DD) أو من رقم يوم."""
    if cutoff in (None, ""):
        return None
    if isinstance(cutoff, int):
        return cutoff
    text = str(cutoff).strip()
    if text.isdigit():
        return int(text)
    try:
        return int(text[8:10])
    except (ValueError, IndexError):
        return None


def store(conn, month, entries, import_id=None, created_at=None):
    """تخزين الأكواد: (استيراد + موظف + يوم) مفتاح فريد، فالاستيراد التاني للشهر
    نفسه بيحدّث الكود بدل ما يكرره."""
    import db
    saved = 0
    for item in entries:
        conn.execute(
            "INSERT INTO tafreegh_codes(import_id, work_month, work_date, day, employee_code,"
            " employee_name, region, region_source, code, corrected, created_at)"
            " VALUES(?,?,?,?,?,?,?,?,?,0,?)"
            " ON CONFLICT(import_id, employee_code, day) DO UPDATE SET"
            " code=excluded.code, employee_name=excluded.employee_name,"
            " region=excluded.region, region_source=excluded.region_source",
            (import_id, month, item["work_date"], item["day"], item["employee_code"],
             item["employee_name"], item["region"], item["region_source"], item["code"],
             created_at or db.now()))
        saved += 1
    return saved


def review_rows(conn, month, date_from="", date_to=""):
    """الموظفين اللي عندهم يوم واحد على الأقل بكود غير معروف في المدى المحدد."""
    sql = ("SELECT * FROM tafreegh_codes WHERE work_month=? AND code LIKE ?")
    params = [month, "%?%"]
    if date_from:
        sql += " AND work_date >= ?"
        params.append(date_from)
    if date_to:
        sql += " AND work_date <= ?"
        params.append(date_to)
    rows = conn.execute(sql + " ORDER BY employee_code, day", params).fetchall()
    grouped = {}
    for row in rows:
        item = grouped.setdefault(row["employee_code"], {
            "employee_code": row["employee_code"], "employee_name": row["employee_name"],
            "region": row["region"], "region_source": row["region_source"],
            "days": [], "codes": []})
        item["days"].append({"day": row["day"], "work_date": row["work_date"],
                             "code": row["code"], "id": row["id"],
                             "corrected": row["corrected"]})
        if row["code"] not in item["codes"]:
            item["codes"].append(row["code"])
    return sorted(grouped.values(), key=lambda item: item["employee_code"])


def code_counts(conn, month, until=""):
    """كل كود ظهر في الشهر بعدده — لوحة المراجعة (لحد تاريخ القطع لو محدد)."""
    sql = "SELECT code, COUNT(*) c FROM tafreegh_codes WHERE work_month=?"
    params = [month]
    if until:
        sql += " AND work_date <= ?"
        params.append(until)
    return [{"code": row["code"], "count": row["c"]}
            for row in conn.execute(sql + " GROUP BY code ORDER BY c DESC, code", params)]


def fix_code(conn, row_id, new_code):
    """تصحيح كود يوم واحد لموظف واحد — على سجل اليوم نفسه، مش على قاموس عام."""
    value = norm(new_code)
    if not value:
        return False, "اكتب الكود الصحيح"
    row = conn.execute("SELECT * FROM tafreegh_codes WHERE id=?", (row_id,)).fetchone()
    if row is None:
        return False, "السجل غير موجود"
    conn.execute("UPDATE tafreegh_codes SET code=?, corrected=1 WHERE id=?", (value, row_id))
    return True, "تم تصحيح يوم %s للموظف %s إلى «%s»" % (row["day"], row["employee_code"], value)


ITEM_LABELS = {"missions": "المأموريات", "permits": "التصاريح",
               "overtime": "الإضافي", "minutes": "الدقائق"}


def _fmt_item(value):
    if value is None:
        return ""
    number = float(value)
    if abs(number - round(number)) < 0.0005:
        return "%d" % round(number)
    return ("%.3f" % number).rstrip("0").rstrip(".")


def _compare_items(old_items, new_items, names):
    """فروق البنود لكل موظف: المأموريات/التصاريح/الإضافي/الدقائق يوم بيوم."""
    def index(items):
        out = {}
        for item in items or []:
            key = (item["employee_code"], item["kind"])
            out.setdefault(key, {})[item["day"]] = float(item["value"])
        return out

    old, new = index(old_items), index(new_items)
    out = {}
    for key in sorted(set(old) | set(new)):
        code, kind = key
        days = []
        for day in sorted(set(old.get(key, {})) | set(new.get(key, {}))):
            before = old.get(key, {}).get(day, 0.0)
            after = new.get(key, {}).get(day, 0.0)
            if abs(after - before) < 0.0005:
                continue
            days.append({"day": day, "old": _fmt_item(before), "new": _fmt_item(after),
                         "kind": "اتغيّر" if before and after else
                                 ("اتضاف" if after else "اتشال"),
                         "item": ITEM_LABELS.get(kind, kind), "item_key": kind})
        if days:
            out.setdefault(code, []).extend(days)
    return out


def compare_entries(old_entries, new_entries, old_items=None, new_items=None):
    """فرق التفريغي بين كشفين — من غير أي استيراد ولا تخزين.

    يرجع (صفوف، إجماليات). كل صف لموظف فيه الأيام اللي اتغيرت:
    اتضاف (كود في الجديد مش في القديم)، اتشال، أو اختلف الكود.
    """
    def index(entries):
        out = {}
        for item in entries:
            out.setdefault(item["employee_code"], {})[item["day"]] = item["code"]
        return out

    old, new = index(old_entries), index(new_entries)
    names = {}
    for item in list(old_entries) + list(new_entries):
        names.setdefault(item["employee_code"], {})["name"] = item.get("employee_name") or ""
        names[item["employee_code"]].setdefault("region", item.get("region") or "")
    item_diffs = _compare_items(old_items, new_items, names)
    rows = []
    totals = {"employees": 0, "added": 0, "removed": 0, "changed": 0, "days": 0, "items": 0}
    for code in sorted(set(old) | set(new) | set(item_diffs)):
        days = []
        for day in sorted(set(old.get(code, {})) | set(new.get(code, {}))):
            before = old.get(code, {}).get(day, "")
            after = new.get(code, {}).get(day, "")
            if before == after:
                continue
            if not before:
                kind = "اتضاف"
                totals["added"] += 1
            elif not after:
                kind = "اتشال"
                totals["removed"] += 1
            else:
                kind = "اتغيّر"
                totals["changed"] += 1
            days.append({"day": day, "old": before, "new": after, "kind": kind,
                         "item": "كود اليوم", "item_key": "code"})
        item_days = item_diffs.get(code, [])
        days.extend(item_days)
        totals["items"] = totals.get("items", 0) + len(item_days)
        if not days:
            continue
        rows.append({"employee_code": code,
                     "name": names.get(code, {}).get("name", ""),
                     "region": names.get(code, {}).get("region", ""),
                     "days": days,
                     "in_old": code in old or code in item_diffs,
                     "in_new": code in new or code in item_diffs})
        totals["days"] += len(days)
    totals["employees"] = len(rows)
    return rows, totals
