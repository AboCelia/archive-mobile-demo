"""استيراد ملف التفريغي: كل موظف صف فيه رقم الأداء والاسم وأكواد أيامه، وتحته صفوف
بنود (المأموريات، التصاريح، الإضافي، الدقائق) بلا رقم أداء، وكل بند فيه رقم لكل يوم.

البنية بتتعرّف من الملف نفسه، مش من إعداد يدوي ومش من مواضع ثابتة:

- صف العناوين: أول صف فيه عمود «رقم الأداء» وأرقام أيام (١..٣١ أو تواريخ حقيقية).
  صفوف العنوان اللي فوقه (اسم الشركة، بتروتريد، اسم الكشف) بتتخطى لوحدها.
- أعمدة الأيام: من صف العناوين نفسه، فلو الملف بدأ يوم ٢٥ أو ناقص أيام مفيش إزاحة.
- صفوف البنود: بتتطابق بالاسم في أي عمود قبل أعمدة الأيام، فمفيش افتراض إنهم أربعة
  ولا إنهم بالترتيب ده. اسم بند مش معروف بيتعرض في تقرير الاستيراد بقيمه، وما
  بيتخمّنش معناه.

وأي موظف ناقصه بند من بنود المقارنة (الدقائق أو التصاريح) أو عنده بند مكرر يُوقف
للمراجعة ولا يُدخل في المقارنة.
"""
import calendar
import datetime
import re

# أسماء البنود الفرعية زي ما بتظهر في الملف. المطابقة بعد توحيد النص (تطويل،
# همزات، ى/ي، ة/ه، مسافات، و«ال» التعريف)، فـ«الاضافى» و«الإضافي» بند واحد.
LABEL_ALIASES = {
    "ماموريات": "missions",
    "ماموريه": "missions",
    "تصاريح": "permits",
    "تصريح": "permits",
    "تصريحات": "permits",
    "اضافي": "overtime",
    "اضافيه": "overtime",
    "اضافيات": "overtime",
    "دقائق": "minutes",
    "دقايق": "minutes",
    "دقيقه": "minutes",
}

LABEL_TEXT = {"missions": "المأموريات", "permits": "التصاريح",
              "overtime": "الإضافي", "minutes": "الدقائق", "code": "الكود"}

# بنود المقارنة: الدقائق + التصاريح × 120. الباقي معلوماتي فقط.
COMPARE_KINDS = ("minutes", "permits")
INFO_KINDS = ("missions", "overtime")
KINDS = ("missions", "permits", "overtime", "minutes")

MAX_DAY = 31

# أقل عدد أعمدة أيام يخلّي الصف يتحسب «صف عناوين». كشف الشهر ٣٠/٣١ عمود؛
# الرقم ده بس عشان ما نغلطش في صف بيانات فيه أرقام.
MIN_DAY_COLUMNS = 10


def _norm(text):
    """يوحّد النص: يشيل التطويل، ويضغط المسافات."""
    if text is None:
        return ""
    if not isinstance(text, str):
        text = str(text)
    text = text.replace("\u0640", "")
    text = text.replace("\u00a0", " ")
    text = re.sub(r"\s+", " ", text).strip()
    return text


def _label_norm(text):
    """شكل الاسم اللي بيتقارن بيه: من غير همزات ولا «ال» ولا مسافات ولا شرطات."""
    text = _norm(text)
    text = (text.replace("أ", "ا").replace("إ", "ا").replace("آ", "ا")
            .replace("ى", "ي").replace("ة", "ه"))
    text = re.sub(r"[\s\-_/.:،]+", "", text)
    if text.startswith("ال"):
        text = text[2:]
    return text


def _label_key(text):
    key = _label_norm(text)
    return LABEL_ALIASES.get(key) if key else None


def label_kind(text):
    """نوع البند الفرعي من اسمه، أو None لو الاسم مش معروف."""
    return _label_key(text)


def _number(cell):
    """يحوّل خلية إلى رقم، ويرجع None لو الخلية فاضية أو مش رقم."""
    if cell is None:
        return None
    if isinstance(cell, bool):
        return None
    if isinstance(cell, (int, float)):
        return float(cell)
    text = _norm(str(cell)).replace(",", "")
    text = text.replace("−", "-").replace("+", "").strip()
    if not text:
        return None
    try:
        return float(text)
    except ValueError:
        return None


def _as_day(cell):
    """رقم اليوم من خلية العنوان (1..31) أو None."""
    if cell is None or isinstance(cell, bool):
        return None
    if isinstance(cell, (int, float)):
        value = int(cell)
        return value if value == cell and 1 <= value <= MAX_DAY else None
    text = _norm(cell)
    if not re.fullmatch(r"\d{1,2}", text):
        return None
    day = int(text)
    return day if 1 <= day <= MAX_DAY else None


def _day_of(cell):
    """رقم اليوم: من تاريخ حقيقي في خلية العنوان، أو من رقم يوم عادي."""
    if cell is None:
        return None
    if hasattr(cell, "year") and hasattr(cell, "month") and hasattr(cell, "day"):
        try:
            return int(cell.day)
        except (TypeError, ValueError):
            return None
    return _as_day(cell)


def day_columns(row):
    """أعمدة الأيام في صف العناوين: {رقم اليوم: رقم العمود}."""
    days = {}
    for position, cell in enumerate(row):
        day = _day_of(cell)
        if day is not None and day not in days:
            days[day] = position
    return days


def detect_layout(rows, limit=15):
    """بنية الكشف من الملف نفسه — ولا إعداد من المستخدم.

    بيرجع {"header_row", "days": {يوم: عمود}, "code_col", "name_col", "serial_col",
    "region_col", "header_labels", "score"}، أو None لو مفيش صف عناوين مفهوم.
    صف العناوين لازم يكون فيه عمود رقم الأداء + أرقام أيام؛ والصف اللي فيه أكتر
    علامات (مسلسل، اسم، أيام) هو اللي بيتاخد.
    """
    best = None
    for index, row in enumerate(list(rows)[:limit]):
        days = day_columns(row)
        if len(days) < MIN_DAY_COLUMNS:
            continue
        texts = [_norm(cell) for cell in row]
        flat = [text.replace("أ", "ا").replace("إ", "ا").replace("آ", "ا") for text in texts]
        serial_col = code_col = name_col = region_col = None
        for position, text in enumerate(flat):
            if not text:
                continue
            if code_col is None and ("اداء" in text or text in ("كود الموظف", "كود", "الكود")):
                code_col = position
            if serial_col is None and text in ("مسلسل", "م", "م."):
                serial_col = position
            if name_col is None and ("اسم" in text or text.startswith("الاس")):
                name_col = position
            if region_col is None and text in ("المنطقة", "المنطقه"):
                region_col = position
        if code_col is None:
            continue
        score = len(days) + (2 if serial_col is not None else 0) \
            + (2 if name_col is not None else 0)
        if best is not None and score <= best["score"]:
            continue
        best = {"header_row": index, "days": days, "code_col": code_col,
                "name_col": name_col, "serial_col": serial_col,
                "region_col": region_col, "score": score,
                "has_serial": serial_col is not None, "has_name": name_col is not None,
                "first_day_col": min(days.values()),
                "header_labels": {
                    "serial": texts[serial_col] if serial_col is not None else "",
                    "code": texts[code_col],
                    "name": texts[name_col] if name_col is not None else "",
                    "region": texts[region_col] if region_col is not None else ""}}
    return best


def find_header_row(rows, limit=15):
    """رقم صف العناوين الحقيقي، أو -1 لو الملف مش مفهوم."""
    layout = detect_layout(rows, limit)
    return layout["header_row"] if layout else -1


def _clean_code(cell):
    if cell is None:
        return ""
    if isinstance(cell, (int, float)) and not isinstance(cell, bool):
        return str(int(cell))
    text = _norm(str(cell))
    if text.endswith(".0") and text[:-2].isdigit():
        text = text[:-2]
    return text


def month_days(work_month):
    """عدد أيام الشهر لصيغة YYYY-MM، أو None لو الصيغة غلط."""
    try:
        year, month = [int(part) for part in str(work_month).split("-")[:2]]
        return calendar.monthrange(year, month)[1]
    except (ValueError, IndexError):
        return None


def month_date(work_month, day):
    """تاريخ اليوم داخل الشهر، أو None لو اليوم مش موجود في الشهر."""
    days = month_days(work_month)
    if not days or day < 1 or day > days:
        return None
    year, month = [int(part) for part in str(work_month).split("-")[:2]]
    return datetime.date(year, month, day).isoformat()


def read_rows(path):
    """صفوف الملف كقراءة واحدة مجمّعة (read_only) بدل تحميل كل خلية لوحدها."""
    from openpyxl import load_workbook
    workbook = load_workbook(path, data_only=True, read_only=True)
    try:
        sheet = workbook.active
        return list(sheet.iter_rows(values_only=True))
    finally:
        workbook.close()


def parse_workbook(path):
    """يقرأ الملف ويرجع (blocks, problems)."""
    blocks, problems, _layout = parse_workbook_full(path)
    return blocks, problems


def parse_workbook_full(path):
    """زي parse_workbook ومعاه البنية اللي اتعرّفت عليها — لتقرير الاستيراد."""
    rows = read_rows(path)
    layout = detect_layout(rows)
    blocks, problems = parse_rows(rows, layout)
    return blocks, problems, layout


def _row_label(cells, first_day, code_col=None):
    """اسم البند الفرعي في الصف: أول خلية قبل أعمدة الأيام اسمها بند معروف."""
    limit = min(first_day, len(cells))
    for position in range(limit):
        if position == code_col:
            continue
        kind = _label_key(cells[position])
        if kind:
            return kind, _norm(cells[position])
    return None, ""


def _row_text(cells, first_day):
    """أطول نص في الصف قبل أعمدة الأيام — لعرض الصف المش مفهوم زي ما هو في الملف."""
    texts = [_norm(cell) for cell in cells[:min(first_day, len(cells))]]
    texts = [text for text in texts if text and _as_day(text) is None]
    return max(texts, key=len) if texts else ""


def parse_rows(rows, layout=None):
    """نفس تحليل الصفوف لكن من قائمة صفوف جاهزة (اختبارات وإعادة استخدام).

    كل block: {"row", "serial", "code", "name", "status": {يوم: كود}, "items": [
        {"row", "kind", "label", "values": {يوم: رقم}}]}.
    problems: صفوف مش مفهومة أو بنود غير معروفة، بالنص اللي في الملف وعدد قيم الصف.
    """
    rows = list(rows)
    if not rows:
        return [], [{"row": 0, "fatal": True, "reason": "الملف فاضي"}]
    layout = layout or detect_layout(rows)
    if layout is None:
        return [], [{"row": 0, "fatal": True,
                     "reason": "مش لاقي صف عناوين فيه «رقم الأداء» وأرقام الأيام — "
                               "الاستيراد ما بيخمّنش الأعمدة، اتأكد إن الملف كشف تفريغي."}]

    header_index = layout["header_row"]
    day_columns = layout["days"]
    code_col, name_col = layout["code_col"], layout["name_col"]
    first_day = layout["first_day_col"]

    blocks, problems = [], []
    current = None
    for index, row in enumerate(rows[header_index + 1:], start=header_index + 2):
        cells = list(row)

        def cell_at(position):
            return cells[position] if position is not None and position < len(cells) else None

        if not any(_norm(value) for value in cells):
            continue

        code = _clean_code(cell_at(code_col))
        if code and not re.search(r"\d", code):
            code = ""                    # مش رقم أداء (نص في عمود الكود)
        kind, label_text = _row_label(cells, first_day, code_col)

        if code:
            name_text = _norm(cell_at(name_col))
            current = {"row": index, "serial": _norm(cell_at(layout["serial_col"])),
                       "code": code,
                       "name": "" if _label_key(name_text) else name_text,
                       "status": {}, "items": []}
            for day, position in day_columns.items():
                status = _norm(cell_at(position))
                if status:
                    current["status"][day] = status
            blocks.append(current)
            continue

        if kind is not None:
            if current is None:
                problems.append({"row": index, "label": label_text, "values": 0,
                                 "reason": "صف «%s» قبل أول رقم أداء، فمش معروف يتبع مين"
                                           % (label_text or "بدون نص")})
                continue
            values = {}
            for day, position in day_columns.items():
                value = _number(cell_at(position))
                if value is not None:
                    values[day] = value
            current["items"].append({"row": index, "kind": kind,
                                     "label": LABEL_TEXT[kind], "values": values,
                                     "file_label": label_text})
            continue

        filled = sum(1 for day, position in day_columns.items()
                     if _norm(cell_at(position)))
        problems.append({"row": index, "label": _row_text(cells, first_day), "values": filled,
                         "reason": "بند مش معروف — الصف مش متسجل، وفيه %d قيمة مش مستخدمة"
                                   % filled})
    return blocks, problems


def analyse(blocks, problems=None):
    """يحوّل الصفوف لموظفين، ويحدد مين يتوقف للمراجعة ومين يدخل المقارنة."""
    employees, holds = [], []
    for block in blocks:
        by_kind = {}
        for item in block["items"]:
            by_kind.setdefault(item["kind"], []).append(item)
        duplicates = {kind: items for kind, items in by_kind.items() if len(items) > 1}
        # صف فيه أكواد أيام بس (زي جدول التفريغي في Access: رقم الأداء، الاسم، الأيام)
        # مش ناقصه بنود — البنود ما بتيجيش في الملف ده أصلًا.
        codes_only = not block["items"]
        missing = [] if codes_only else [kind for kind in COMPARE_KINDS if kind not in by_kind]
        reasons = []
        for kind, items in duplicates.items():
            reasons.append("بند «%s» مكرر %d مرات (صفوف %s) ومش متحدد أي نسخة الصحيحة"
                           % (LABEL_TEXT[kind], len(items),
                              "، ".join(str(i["row"]) for i in items)))
        for kind in missing:
            reasons.append("بند «%s» مش موجود للموظف في الملف" % LABEL_TEXT[kind])
        unknown_codes = sum(1 for value in block["status"].values()
                            if "?" in value or "؟" in value)
        entry = {"row": block["row"], "serial": block["serial"], "code": block["code"],
                 "name": block["name"], "status": block["status"], "codes_only": codes_only,
                 "status_days": len(block["status"]), "unknown_codes": unknown_codes,
                 "items": block["items"],
                 "labels": [item["label"] for item in block["items"]],
                 "kinds": {k: v[0]["values"] for k, v in by_kind.items()},
                 "duplicates": duplicates, "missing": missing,
                 "hold_reason": "؛ ".join(reasons) if reasons else None,
                 "totals": {kind: round(sum(items[0]["values"].values()), 2)
                            for kind, items in by_kind.items()},
                 "days": sorted({day for item in block["items"]
                                 for day in item["values"]})}
        employees.append(entry)
        if entry["hold_reason"]:
            holds.append(entry)

    duplicates = [employee for employee in employees if employee["duplicates"]]
    incomplete = [employee for employee in employees
                  if employee["missing"] and not employee.get("codes_only")]
    labels = sorted({item["label"] for employee in employees for item in employee["items"]})
    summary = {
        "blocks": len(blocks),
        "employees": len(employees),
        "codes": len({employee["code"] for employee in employees}),
        "held": len(holds),
        "duplicated": len(duplicates),
        "incomplete": len(incomplete),
        "problems": len(problems or []),
        "item_rows": sum(len(employee["items"]) for employee in employees),
        "day_codes": sum(employee["status_days"] for employee in employees),
        "unknown_codes": sum(employee["unknown_codes"] for employee in employees),
        "codes_only": len([employee for employee in employees if employee["codes_only"]]),
        "labels": labels,
    }
    return {"employees": employees, "holds": holds, "duplicates": duplicates,
            "incomplete": incomplete, "summary": summary}


def duplicate_differences(employee):
    """أيام البنود المكررة اللي فيها اختلاف بين النسخ، لعرضها للمستخدم."""
    out = []
    for kind, items in employee["duplicates"].items():
        days = set()
        for item in items:
            days |= set(item["values"])
        differing = []
        for day in sorted(days):
            values = [item["values"].get(day) for item in items]
            if len({None if v is None else round(v, 4) for v in values}) > 1:
                differing.append({"day": day, "values": values})
        out.append({"kind": kind, "label": LABEL_TEXT[kind], "differing": differing,
                    "rows": [item["row"] for item in items]})
    return out


COMPARE_LABELS = {"minutes": "الدقائق", "permits": "التصاريح",
                  "overtime": "الإضافي", "missions": "المأموريات"}


def compare_imports(conn, old_id, new_id):
    """يقارن نسختين من التفريغي: صف قديم وصف جديد لكل موظف ولكل بند، والفرق.

    الترتيب: الموظف، ثم البند، والأكبر فرقًا أولًا داخل الموظف.
    """
    def values(import_id):
        out = {}
        for row in conn.execute(
                "SELECT employee_code, employee_name, kind, SUM(value) AS v"
                " FROM tafreegh_rows WHERE import_id=? AND kind<>'code'"
                " GROUP BY employee_code, kind",
                (import_id,)):
            out.setdefault(row["employee_code"], {"name": row["employee_name"], "kinds": {}})
            out[row["employee_code"]]["kinds"][row["kind"]] = float(row["v"] or 0)
        return out

    old, new = values(old_id), values(new_id)
    codes = sorted(set(old) | set(new))
    rows = []
    for code in codes:
        name = (new.get(code, {}).get("name") or old.get(code, {}).get("name") or "")
        kinds = set(old.get(code, {}).get("kinds", {})) | set(new.get(code, {}).get("kinds", {}))
        employee_rows = []
        for kind in sorted(kinds, key=lambda k: (k != "minutes", k)):
            old_value = old.get(code, {}).get("kinds", {}).get(kind)
            new_value = new.get(code, {}).get("kinds", {}).get(kind)
            difference = (new_value or 0) - (old_value or 0)
            employee_rows.append({
                "employee_code": code, "employee_name": name, "kind": kind,
                "label": COMPARE_LABELS.get(kind, kind),
                "old_value": old_value, "new_value": new_value, "difference": difference})
        employee_rows.sort(key=lambda r: -abs(r["difference"]))
        rows.extend(employee_rows)
    # إجماليات كل موظف (الدقائق + التصاريح×120) لسطر الملخص
    permit_minutes = 120
    for row in rows:
        employee_old = old.get(row["employee_code"], {}).get("kinds", {})
        employee_new = new.get(row["employee_code"], {}).get("kinds", {})
        row["old_total"] = (employee_old.get("minutes") or 0) + \
                           (employee_old.get("permits") or 0) * permit_minutes
        row["new_total"] = (employee_new.get("minutes") or 0) + \
                           (employee_new.get("permits") or 0) * permit_minutes
    return rows


def _write(conn, sql, rows, chunk=20000):
    """كتابة مجمّعة بدل أمر SQL لكل قيمة (١٤٣ ألف قيمة = ١٤٣ ألف أمر)."""
    for start in range(0, len(rows), chunk):
        conn.executemany(sql, rows[start:start + chunk])
    return len(rows)


def store(conn, work_month, analysis, problems, now, meta=None):
    """يحفظ استيرادًا كاملًا كنسخة مستقلة — ما بيمسحش أي استيراد قديم.

    كل يوم للموظف بيتخزن مرتين في نفس النسخة: صف بكود اليوم (kind='code')، وصف لكل
    بند من بنود الملف (المأموريات/التصاريح/الإضافي/الدقائق) بقيمته. الكتابة مجمّعة.
    الموظفون الموقوفون للمراجعة يُحفظون كذلك، لكن ما يدخلوش خريطة المتغيرات اللي
    تقرأها المقارنة.
    """
    meta = meta or {}
    cur = conn.execute(
        "INSERT INTO tafreegh_imports(work_month, file_name, rows, employees, held, problems,"
        " imported_at, imported_by, note) VALUES(?,?,?,?,?,?,?,?,?)",
        (work_month, meta.get("file_name") or "", 0, analysis["summary"].get("employees") or 0,
         len(analysis["holds"]), len(problems or []), now,
         meta.get("imported_by") or "", meta.get("note") or ""))
    import_id = cur.lastrowid
    sql = ("INSERT INTO tafreegh_rows(work_month, work_date, day, employee_code, employee_name,"
           " kind, label, value, status_code, row_no, held, hold_reason, created_at, import_id)"
           " VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?)")
    item_rows, code_rows = [], []
    dates = set()
    for employee in analysis["employees"]:
        held = 1 if employee.get("hold_reason") else 0
        for day, code in sorted((employee.get("status") or {}).items()):
            work_date = month_date(work_month, day)
            if work_date is None:
                continue
            code_rows.append((work_month, work_date, day, employee["code"],
                              employee.get("name") or "", "code", LABEL_TEXT["code"], None,
                              code, employee.get("row"), held,
                              employee.get("hold_reason"), now, import_id))
        for item in employee["items"]:
            for day, value in sorted(item["values"].items()):
                work_date = month_date(work_month, day)
                if work_date is None:
                    continue
                item_rows.append((work_month, work_date, day, employee["code"],
                                  employee.get("name") or "", item["kind"], item["label"],
                                  value, None, item["row"], held,
                                  employee.get("hold_reason"), now, import_id))
                dates.add(work_date)
    _write(conn, sql, code_rows)
    _write(conn, sql, item_rows)
    # المقارنة: الدقائق + التصاريح فقط، وللموظفين اللي مش موقوفين
    var_rows = []
    for employee in analysis["employees"]:
        if employee.get("hold_reason"):
            continue
        for kind in COMPARE_KINDS:
            for day, value in sorted((employee.get("kinds") or {}).get(kind, {}).items()):
                work_date = month_date(work_month, day)
                if work_date is None:
                    continue
                var_rows.append((employee["code"], work_date, kind, value, import_id))
    _write(conn, "INSERT INTO variable_map(employee_code, work_date, kind, value, import_id)"
                 " VALUES(?,?,?,?,?)", var_rows)
    conn.execute("UPDATE tafreegh_imports SET rows=? WHERE id=?", (len(item_rows), import_id))
    info = dict(analysis["summary"])
    info.update({"work_month": work_month, "import_id": import_id, "rows": len(item_rows),
                 "codes": len(code_rows), "dates": len(dates),
                 "held": len(analysis["holds"]), "problems": len(problems or [])})
    return info
