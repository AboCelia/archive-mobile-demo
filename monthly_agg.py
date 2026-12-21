"""الكشف التجميعي الشهري (مجمع كل منطقة): قراءة وحفظ ومقارنة.

بنية الملف: شيت لكل منطقة، أول ٣ صفوف عناوين الشركة، والعناوين الحقيقية بعدهم
(مسلسل، رقم اداء، الاسم، منطقة، وبعدهم أعمدة القيم). مفيش افتراض لشكل الأعمدة:
بنتعرف عليها من نص العنوان، وأي عمود مش معروف بيتحفظ زي ما هو.
"""
import json

# نص العنوان ← المفتاح اللي بنخزنه
COLUMNS = {
    "مسلسل": "serial", "رقم اداء": "code", "رقم الأداء": "code", "الاسم": "name",
    "منطقة": "region", "الادارة": "admin",
    "اعتيادي": "normal", "عارضة": "casual", "مرضي": "sick",
    "بدل راحة": "rest_allowance", "بدل عطلة": "holiday_allowance",
    "اصابة عمل": "injury", "الاجر الاضافي": "overtime_pay",
    "ساعات بعد 45 ساعة مرجحة": "hours_after_45", "بدل الوجبات": "meals",
    "الاستدعاء للقوات المسلحة": "army_call",
    "مأمورية فئة 1": "mission_1", "مأمورية فئة 2": "mission_2", "مأمورية فئة 3": "mission_3",
    "خصم بدل الانتقال": "transport_deduction", "بدل المشروبات": "drinks",
    "تصاريح": "permits", "ساعات الرضاعه": "nursing_hours",
    "انصراف مبكرا لظروف خاصة": "early_leave_special", "غياب بدون اذن": "absence_no_permit",
    "ساعات انصراف بدون اذن": "leave_hours_no_permit",
    "عدد مرات انصراف بدون اذن": "leave_times_no_permit",
    "ساعات تأخير بدون اذن": "delay_hours_no_permit",
    "عدد مرات تأخير بدون اذن": "delay_times_no_permit",
    "جزاءات غياب بدون اذن": "penalty_absence",
    "جزاءات انصراف بدون اذن": "penalty_leave",
    "جزاءات تأخير بدون اذن": "penalty_delay",
    "الاجمالي": "total", "مرضي غير معتمد": "sick_unapproved",
}

MONEY_KEYS = ("normal", "casual", "sick", "rest_allowance", "holiday_allowance", "injury",
              "overtime_pay", "meals", "army_call", "mission_1", "mission_2", "mission_3",
              "transport_deduction", "drinks")


def _text(value):
    if value is None:
        return ""
    return " ".join(str(value).split())


def _key(text):
    flat = _text(text).replace("أ", "ا").replace("إ", "ا").replace("ى", "ي")
    flat = flat.replace("ـ", "")          # «الاســــــــــم» فيها تطويل
    return COLUMNS.get(flat) or COLUMNS.get(_text(text)) or ""


def _number(value):
    if value is None or value == "":
        return 0.0
    if isinstance(value, (int, float)):
        return float(value)
    text = _text(value).replace(",", "")
    try:
        return float(text)
    except ValueError:
        return 0.0


def find_header(rows, limit=12):
    """صف العنوان: فيه «مسلسل» و«رقم اداء»."""
    for index, row in enumerate(rows[:limit]):
        keys = {_key(cell) for cell in row}
        if "serial" in keys and "code" in keys:
            return index
    return 0


def parse_rows(rows, sheet=""):
    """يرجّع (صفوف، أعمدة غير معروفة). كل صف: {code, name, region, values{...}}."""
    rows = list(rows)
    if not rows:
        return [], []
    start = find_header(rows)
    header = rows[start]
    mapping = [(index, _key(cell)) for index, cell in enumerate(header)]
    unknown = [_text(cell) for cell in header if _text(cell) and not _key(cell)]
    out = []
    for offset, row in enumerate(rows[start + 1:], start=start + 2):
        values = {}
        for index, key in mapping:
            if not key or index >= len(row):
                continue
            cell = row[index]
            if key in ("serial", "code", "name", "region", "admin"):
                values[key] = _text(cell)
            else:
                values[key] = _number(cell)
        if not values.get("code") and not values.get("name"):
            continue
        out.append({"row": offset, "sheet": sheet, "values": values,
                    "code": values.get("code", ""), "name": values.get("name", ""),
                    "region": values.get("region", "")})
    return out, unknown


def parse_workbook(path):
    from openpyxl import load_workbook
    workbook = load_workbook(path, read_only=True, data_only=True)
    out, unknown = [], set()
    for sheet_name in workbook.sheetnames:
        rows = workbook[sheet_name].iter_rows(values_only=True)
        parsed, extra = parse_rows(rows, sheet_name)
        out.extend(parsed)
        unknown.update(extra)
    workbook.close()
    return out, sorted(unknown)


def store(conn, work_month, rows, now, meta=None):
    """يحفظ الكشف كنسخة مستقلة (import_id) — ما بيمسحش أي استيراد قديم."""
    meta = meta or {}
    cur = conn.execute(
        "INSERT INTO monthly_imports(work_month, file_name, sheets, rows, imported_at,"
        " imported_by) VALUES(?,?,?,?,?,?)",
        (work_month, meta.get("file_name") or "",
         len({row["sheet"] for row in rows}), len(rows), now, meta.get("imported_by") or ""))
    import_id = cur.lastrowid
    stored = 0
    for row in rows:
        values = row["values"]
        conn.execute(
            "INSERT INTO monthly_agg(import_id, work_month, sheet, region, code, name, serial,"
            " permits, total, data, created_at) VALUES(?,?,?,?,?,?,?,?,?,?,?)",
            (import_id, work_month, row["sheet"], values.get("region", ""), row["code"],
             row["name"], values.get("serial", ""), values.get("permits", 0.0),
             values.get("total", 0.0), json.dumps(values, ensure_ascii=False), now))
        stored += 1
    return {"import_id": import_id, "rows": stored,
            "sheets": len({row["sheet"] for row in rows})}


def compare_with_statement(conn, import_id, batch_id, permit_minutes=120):
    """يقارن التجميعي بالبيان اليومي لنفس الشهر: تصاريح + إجمالي لكل موظف."""
    agg = {}
    for row in conn.execute(
            "SELECT code, name, region, permits, total, data FROM monthly_agg"
            " WHERE import_id=?", (import_id,)).fetchall():
        code = (row["code"] or "").strip()
        if not code:
            continue
        values = json.loads(row["data"] or "{}")
        agg[code] = {"code": code, "name": row["name"], "region": row["region"],
                     "agg_permits": row["permits"] or 0.0, "agg_total": row["total"] or 0.0,
                     "data": values}
    daily = {}
    for row in conn.execute(
            "SELECT employee_code, SUM(permit_minutes) permits, SUM(total_minutes) total"
            " FROM daily_results WHERE batch_id=? GROUP BY employee_code", (batch_id,)).fetchall():
        code = (row["employee_code"] or "").strip()
        if code:
            daily[code] = {"permits": row["permits"] or 0.0, "total": row["total"] or 0.0}
    rows = []
    for code in sorted(set(agg) | set(daily)):
        a = agg.get(code)
        d = daily.get(code)
        # عمود «تصاريح» في الكشف التجميعي = إجمالي دقائق الشهر (دقائق + تصاريح×120)،
        # وده اللي اتأكد على ملفه: ١١٨٧ موظف كلهم مطابقين للبيان اليومي.
        agg_value = a.get("agg_permits", 0.0) if a else None
        app_value = d.get("total", 0.0) if d else None
        if a and d:
            state = "مطابق" if abs((agg_value or 0) - (app_value or 0)) < 0.5 else "فرق"
        else:
            state = "في التجميعي بس" if a else "في البيان بس"
        rows.append({
            "code": code,
            "name": (a or {}).get("name") or "",
            "region": (a or {}).get("region") or "",
            "agg_total": agg_value,
            "app_total": app_value,
            "difference": None if (agg_value is None or app_value is None)
            else round((app_value or 0) - (agg_value or 0), 1),
            "state": state,
        })
    return rows


# أعمدة تقرير الفروق زي ملف المستخدم المرجعي (differences_report) بنفس الترتيب
DIFF_COLUMNS = [
    ("code", "رقم اداء"), ("name", "الاســــــــــم"), ("region", "منطقة"),
    ("normal", "اعتيادي"), ("casual", "عارضة"), ("sick", "مرضي"),
    ("rest_allowance", "بدل_راحه"), ("holiday_allowance", "بدل_عطلة"),
    ("injury", "اصابه_عمل"), ("overtime_pay", "الاضافي"),
    ("hours_after_45", "ساعات_بعد_45"), ("meals", "بدل_الوجبات"),
    ("classes", "الفئات"), ("transport_deduction", "بدل_الانتقال"),
    ("drinks", "المشروبات"), ("permits", "تصاريح"),
    ("minutes_diff", "فرق_الدقائق"), ("hours", "الساعات"),
    ("absence_no_permit", "غياب_بدون_اذن"), ("leave_hours_no_permit", "ساعات_انصراف"),
    ("leave_times_no_permit", "عدد_ساعات_انصراف"),
    ("delay_hours_no_permit", "ساعات_تأخير"),
    ("delay_times_no_permit", "عدد_تأخير"),
    ("penalty_absence", "جزاء_غياب"), ("penalty_leave", "جزاء_انصراف"),
    ("penalty_delay", "جزاء_تأخير"), ("penalty_total", "اجمالى_الجزاء"),
    ("sick_unapproved", "مرضي_غير_معتمد"),
]

# الأعمدة اللي بيتقال عليها «فيها خطأ» لو قيمتها مش صفر
# اللي اتأكد من ملفه المرجعي: الجزاءات + فرق الدقائق. «المشروبات» و«بدل_الوجبات»
# عندنا في الكشف قيمتهم مش صفر لكل الموظفين (١٥–٢١)، وفي ملفه المرجعي بيطلعوا
# بقيم تانية (٢ و١) — يعني محتاجين قاعدة حساب من عنده مش القيمة الخام.
WATCHED = ("penalty_absence", "penalty_leave", "penalty_delay", "penalty_total",
           "minutes_diff")


def differences_rows(conn, import_id, batch_id, permit_minutes=120):
    """تقرير الفروق بين التجميعي والبيان اليومي بأعمدة ملف المستخدم المرجعي."""
    app_totals = {}
    for row in conn.execute(
            "SELECT employee_code, SUM(total_minutes) total FROM daily_results"
            " WHERE batch_id=? GROUP BY employee_code", (batch_id,)).fetchall():
        app_totals[(row["employee_code"] or "").strip()] = row["total"] or 0.0
    out = []
    for row in conn.execute("SELECT * FROM monthly_agg WHERE import_id=? ORDER BY code",
                            (import_id,)).fetchall():
        values = json.loads(row["data"] or "{}")
        code = (row["code"] or "").strip()
        item = {"code": code, "name": row["name"], "region": row["region"]}
        for key in ("normal", "casual", "sick", "rest_allowance", "holiday_allowance",
                    "injury", "overtime_pay", "hours_after_45", "meals",
                    "transport_deduction", "drinks", "permits", "absence_no_permit",
                    "leave_hours_no_permit", "leave_times_no_permit",
                    "delay_hours_no_permit", "delay_times_no_permit",
                    "penalty_absence", "penalty_leave", "penalty_delay", "sick_unapproved"):
            item[key] = values.get(key, 0.0)
        # «الفئات» = مجموع فئات المأموريات (١+٢+٣)
        item["classes"] = sum(values.get(key, 0.0) or 0.0
                              for key in ("mission_1", "mission_2", "mission_3"))
        item["penalty_total"] = sum(item[key] or 0.0 for key in
                                    ("penalty_absence", "penalty_leave", "penalty_delay"))
        # فرق الدقائق = إجمالي البيان اليومي − عمود «تصاريح» التجميعي
        # (اتأكد على ملفه: العمود ده = إجمالي دقائق الشهر)
        if code in app_totals:
            item["minutes_diff"] = round((app_totals[code] or 0.0) - (item["permits"] or 0.0), 1)
        else:
            item["minutes_diff"] = None
        item["hours"] = None if item["minutes_diff"] is None else round(item["minutes_diff"] / 60.0, 2)
        flags = []
        for key in WATCHED:
            value = item.get(key)
            if value not in (None, 0, 0.0):
                flags.append(dict(DIFF_COLUMNS).get(key, key))
        item["الحقول_فيها_اخطاء"] = ", ".join(flags)
        out.append(item)
    return out
