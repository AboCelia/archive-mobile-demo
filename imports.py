"""استيراد آمن للموظفين: لا دمج صامت ولا «آخر صف يفوز».

كل صف يُصنَّف قبل الكتابة:
- صف سليم جديد → يُضاف
- صف موجود بنفس رقم الأداء → تحديث (فقط إذا اختار المستخدم وضع التحديث)
- صف مكرر داخل الملف، أو بدون رقم أداء → يُوقف ويُعرض للمراجعة، ولا يُكتب
"""
from datetime import datetime


import db
from fields import IMPORT_MAP  # خريطة عناوين ملف Access العربية


def _cell(value):
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


HEADER_SCAN_ROWS = 15


def find_header_row(ws, mapping):
    """يجد صف العناوين داخل أول صفوف الورقة.

    ملفات البرنامج نفسه (النموذج والتصدير) تضع عنوانًا وتاريخًا فوق صف العناوين،
    فقراءة الصف الأول فقط كانت تجعل النموذج الذي نسلّمه غير قابل للاستيراد.
    نختار الصف الذي يطابق أكبر عدد من العناوين المعروفة (عنوانان على الأقل).
    """
    best_row, best_columns, best_hits = 1, [], 0
    for index, row in enumerate(ws.iter_rows(min_row=1, max_row=HEADER_SCAN_ROWS,
                                             values_only=True), start=1):
        header = [_cell(value) for value in row]
        columns = [mapping.get(text) for text in header]
        hits = len([c for c in columns if c])
        if hits > best_hits:
            best_row, best_columns, best_hits = index, columns, hits
    if best_hits < 2:
        return 1, [_cell(c.value) for c in ws[1]], [mapping.get(_cell(c.value)) for c in ws[1]]
    header = [_cell(c.value) for c in ws[best_row]]
    return best_row, header, best_columns


def _read_sheet(ws, mapping):
    header_row, header, columns = find_header_row(ws, mapping)
    unknown = [h for h, c in zip(header, columns) if h and not c]
    records = []
    for index, row in enumerate(ws.iter_rows(min_row=header_row + 1, values_only=True),
                                start=header_row + 1):
        record = {"_row": index}
        for value, column in zip(row, columns):
            if column:
                record[column] = _cell(value)
        if record.get("code"):
            # نفس تطبيع أكواد الأداء في البرنامج (مسافات + «.0» من إكسل)
            import empnames
            record["code"] = empnames.normalize_code(record["code"])
        if any(v for k, v in record.items() if k != "_row"):
            records.append(record)
    return records, unknown


def parse_workbook(path):
    """يقرأ ملف xlsx ويرجع (records, unknown_headers)."""
    from openpyxl import load_workbook
    wb = load_workbook(path, data_only=True)
    return _read_sheet(wb.active, IMPORT_MAP)


def classify(conn, records):
    """يصنّف الصفوف: ok / update / blocked مع سبب واضح."""
    counts = {}
    for rec in records:
        code = rec.get("code", "").strip()
        if code:
            counts[code] = counts.get(code, 0) + 1
    # المطابقة على الكود المطبَّع (مسافات/أصفار/«.0») مش على النص الخام
    import empnames
    existing = set()
    for row in conn.execute("SELECT code FROM employees"):
        existing.add(empnames.normalize_code(row["code"]))
    ok, update, blocked = [], [], []
    for rec in records:
        code = rec.get("code", "").strip()
        name = rec.get("name", "").strip()
        if not code:
            blocked.append((rec, "بدون رقم أداء"))
        elif counts.get(code, 0) > 1:
            blocked.append((rec, "رقم الأداء %s مكرر داخل الملف (%d صفوف)" % (code, counts[code])))
        elif not name:
            blocked.append((rec, "بدون اسم"))
        elif code in existing:
            update.append(rec)
        else:
            ok.append(rec)
    return ok, update, blocked


def apply(conn, rows, mode="safe"):
    """mode: safe = إضافة الجديد فقط، update = إضافة الجديد وتحديث الموجود.

    التحديث بيمس الحقول اللي في الملف بس (أي عمود مش في الملف ما بيتغيّرش)،
    والخلية الفاضية في الملف ما بتمسحش قيمة موجودة عندنا — بتتخطى وبتتحسب.
    """
    import empnames
    inserted = updated = 0
    blanks_kept = 0
    by_code = {}
    for row in conn.execute("SELECT id, code FROM employees"):
        by_code[empnames.normalize_code(row["code"])] = row["id"]
    for rec in rows:
        data = {k: v for k, v in rec.items() if k != "_row"}
        if mode == "update":
            found_id = by_code.get(empnames.normalize_code(data.get("code")))
            if found_id:
                changed = {k: v for k, v in data.items()
                           if not (isinstance(v, str) and not v.strip())}
                blanks_kept += len(data) - len(changed)
                if changed:
                    sets = ", ".join("%s=?" % k for k in changed)
                    conn.execute("UPDATE employees SET %s, updated_at=? WHERE id=?" % sets,
                                 list(changed.values()) + [db.now(), found_id])
                updated += 1
                continue
        data["created_at"] = db.now()
        data["updated_at"] = db.now()
        cols = ", ".join(data.keys())
        marks = ", ".join("?" for _ in data)
        conn.execute("INSERT INTO employees (%s) VALUES (%s)" % (cols, marks), list(data.values()))
        inserted += 1
    return {"inserted": inserted, "updated": updated, "blanks_kept": blanks_kept}


# ---------------------------------------------------------------------------
# استيراد جداول أخرى (الحضور والحافز): إضافة فقط، بدون تحديث صامت
# ---------------------------------------------------------------------------

ATTENDANCE_MAP = {
    "رقم_الأداء": "code", "رقم الاداء": "code", "رقم الأداء": "code",
    "الاســــــــــم": "name", "الاسم": "name", "الجنس": "gender", "الديانه": "religion",
    "الديانة": "religion", "المستوى": "level", "التبعية": "dependency", "المنطقة": "region",
    "الموقع": "site", "حضور": "check_in", "انصراف": "check_out",
    "ملاحظات_حضور": "note", "من_تاريخ": "from_date", "الى_تاريخ": "to_date",
}

STORE_MAP = {
    "idd_hafiz": "employee_code", "name_hafiz": "employee_name", "edara": "admin",
    "elmanteka": "region", "elhafiz": "amount", "hafiz_month": "month",
}

# تصدير tpl_entry من الأكسس (المعاملات): المفتاح id_fred، وبنحفظ كمان id
# لأن صور السجل في جدول Images بتشاور عليه في id2.
TRANSACTION_IMPORT_MAP = {
    "id_fred": "source_id", "id": "entry_id", "alersaal": "direction", "IDD": "code",
    "nam_employ": "name", "manteka": "region", "geha_alersaal": "authority",
    "elqessm": "department", "from_date": "from_date", "almoda": "duration",
    "interval": "interval", "end_date": "end_date", "Subject": "subject",
    "note": "note", "answer": "answer", "rqm_krara": "decision_no",
    "date_answer": "date_answer", "sarky": "sarky",
}


# تصدير جدول kararat / kararat_add من الأكسس (القرارات)
DECISION_IMPORT_MAP = {
    "رقم الاداء": "employee_code", "رقم الأداء": "employee_code", "الاسم": "employee_name",
    "نوع القرار": "decision_type", "من تاريخ": "from_date", "الى تاريخ": "to_date",
    "إلى تاريخ": "to_date", "ملاحظات": "notes", "رقم القرار": "decision_no",
    "المنطقة": "region",
    "source_id": "source_id",          # رقم الصف في الأكسس — المفتاح اللي بيمنع التكرار الحقيقي
}

# تصدير جدول Images من الأكسس: id2 = رقم السجل في tpl_entry، و IDD = رقم الأداء
IMAGES_IMPORT_MAP = {
    "id": "source_id", "IDD": "employee_code", "id2": "record_source_id",
    "path": "path_original", "alqesm": "department",
}


def _fill_image_paths(conn, rec, row_id):
    """يحسب المسار النسبي واسم الملف للصورة بعد الحفظ."""
    import migrate_access
    path = rec.get("path_original") or ""
    rel = migrate_access.relative_to_root(path)
    name = path.replace(chr(92), "/").rsplit("/", 1)[-1] if path else ""
    conn.execute("UPDATE archive_files SET rel_path=?, file_name=?, source_table='Images'"
                 " WHERE id=?", (rel or "", name, row_id))


DATE_KEYS = {"from_date", "to_date", "end_date", "date_answer", "work_date",
             "as_of_date", "due_date", "answer_date", "doc_date", "file_date",
             "birth_date", "hire_date", "last_job_date", "last_promotion_date",
             "promotion_year_date", "id_issue_date", "id_expiry_date", "form_date"}

TABLE_SPECS = {
    "transactions": {"table": "transactions", "mapping": TRANSACTION_IMPORT_MAP,
                     "numeric": (), "key": ("source_id",)},
    # القرارات في الأكسس ملهاش مفتاح: بنستخدم رقم الصف (source_id) كمفتاح،
    # وإلا الصفوف المتشابهة في النوع والتاريخ بتتلخبط وتتشال.
    "decisions": {"table": "decisions", "mapping": DECISION_IMPORT_MAP, "numeric": (),
                  "key": ("source_id",),
                  "int_text": ("employee_code", "decision_no")},
    "archive_images": {"table": "archive_files", "mapping": IMAGES_IMPORT_MAP,
                       "numeric": (), "key": ("source_id",), "post": _fill_image_paths,
                       "fixed": {"source_table": "Images"}},
    # «nullable»: أعمدة نصية اختيارية — الخلية الفاضية تتخزن NULL مش نص فاضي.
    # مهم لقواعد الأكسس اللي بتستخدم IsNull (زي اداري_B): النص الفاضي مش NULL.
    "attendance": {"table": "attendance", "mapping": ATTENDANCE_MAP, "numeric": (),
                   "nullable": ("note", "check_in", "check_out"),
                   "key": ("code", "from_date")},
    "store_moves": {"table": "store_moves", "mapping": STORE_MAP, "numeric": ("amount",),
                    "key": ("employee_code", "month")},
}


def parse_table_workbook(path, spec):
    from openpyxl import load_workbook
    wb = load_workbook(path, data_only=True)
    ws = wb.active
    header_row, header, columns = find_header_row(ws, spec["mapping"])
    unknown = [h for h, c in zip(header, columns) if h and not c]
    records = []
    for index, row in enumerate(ws.iter_rows(min_row=header_row + 1, values_only=True),
                                start=header_row + 1):
        record = {"_row": index}
        for value, column in zip(row, columns):
            if not column:
                continue
            text = _cell(value)
            if column in spec.get("int_text", ()) and text.endswith(".0"):
                text = text[:-2]          # 801269.0 ← 801269
            if column in spec["numeric"]:
                try:
                    record[column] = float(text or 0)
                except ValueError:
                    record[column] = 0.0
            elif column in spec.get("nullable", ()) and text == "":
                record[column] = None      # فاضي = NULL (مش '')
            else:
                record[column] = text
        if any(v for k, v in record.items() if k != "_row"):
            records.append(record)
    return records, unknown


def classify_table(conn, records, spec):
    """يوقف: الصفوف بلا مفتاح، والمكرر داخل الملف، والموجود بالفعل (لا تحديث صامت)."""
    key = spec["key"]
    counts = {}
    for rec in records:
        k = tuple(str(rec.get(f, "")).strip() for f in key)
        if all(k):
            counts[k] = counts.get(k, 0) + 1
    existing = set()
    for rec in records:
        k = tuple(str(rec.get(f, "")).strip() for f in key)
        if not all(k) or counts.get(k, 0) > 1:
            continue
        where = " AND ".join("%s=?" % f for f in key)
        if conn.execute("SELECT 1 FROM %s WHERE %s LIMIT 1" % (spec["table"], where), k).fetchone():
            existing.add(k)
    ok, duplicates = [], []
    for rec in records:
        k = tuple(str(rec.get(f, "")).strip() for f in key)
        if not all(k):
            duplicates.append((rec, "مفتاح ناقص (%s)" % "، ".join(key)))
        elif counts.get(k, 0) > 1:
            duplicates.append((rec, "مكرر داخل الملف (%d صفوف)" % counts[k]))
        elif k in existing:
            duplicates.append((rec, "موجود بالفعل في البرنامج — لن يُضاف مرة أخرى"))
        else:
            ok.append(rec)
    return ok, duplicates


def insert_rows(conn, spec, rows):
    inserted = 0
    columns = _table_columns(conn, spec["table"])
    for rec in rows:
        data = {k: v for k, v in rec.items() if k != "_row" and k in columns}
        data.update({k: v for k, v in (spec.get("fixed") or {}).items() if k in columns})
        # أي تاريخ جاي من Excel بيتحول ليوم واحد YYYY-MM-DD قبل الحفظ
        import datefix
        for key in list(data):
            if key in DATE_KEYS and str(data[key] or "").strip():
                fixed = datefix.to_day(data[key])
                if fixed:
                    data[key] = fixed
        # «لم يتم الرد» = تاريخ الرد فاضي، حتى في الصفوف الجاية من الاستيراد
        import answer_rule
        answer_rule.clean_data(data)
        if "created_at" in columns:
            data.setdefault("created_at", db.now())
        cols = ", ".join(data.keys())
        marks = ", ".join("?" for _ in data)
        cur = conn.execute("INSERT INTO %s (%s) VALUES (%s)" % (spec["table"], cols, marks),
                           list(data.values()))
        hook = spec.get("post")
        if hook:
            hook(conn, rec, cur.lastrowid)
        inserted += 1
    return inserted


def _table_columns(conn, table):
    return [row["name"] for row in conn.execute("PRAGMA table_info(%s)" % table)]
