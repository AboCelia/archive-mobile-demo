"""نقل بيانات ملف Access القديم إلى البرنامج — على جهازك فقط.

الطريقة:
  1) من Access: كليك يمين على الجدول ← Export ← Text File، بترميز UTF-8، وسمّه:
     ed_emp.csv ، kararat.csv ، hafiz_store.csv ، tpl_entry.csv
  2) معاينة (لا تكتب شيئًا):
     python migrate_access.py --folder "C:\\path\\to\\csv"
  3) الكتابة بعد المراجعة:
     python migrate_access.py --folder "..." --write --mode safe

لا يقرأ السكربت ملف Access الأصلي ولا يعدّله، ولا يرفع أي شيء إلى الإنترنت.

الصفوف التي بها رقم أداء مكرر داخل الملف، أو بدون رقم أداء، أو بدون اسم، تُعرض في
تقرير المعاينة ولا تُكتب إطلاقًا (حتى مع --write) حتى تصحّحها.
"""
import argparse
import csv
import os
import time

import db

EMP_MAP = {
    "idddd": "code", "رقم الاداء": "code", "رقم الأداء": "code",
    "الاســــــــــم": "name", "الاسم": "name",
    "تاريخ الميلاد": "birth_date", "الجنس": "gender", "الديانه": "religion", "الديانة": "religion",
    "الجنسية": "nationality", "الحالة الاجتماعية": "marital_status", "محل الميلاد": "birth_place",
    "المحافظة": "governorate", "االمدينة/الحي/القرية": "city", "العنوان": "address",
    "الرقم القومي": "national_id", "اتاريخ الاصدار": "id_issue_date",
    "اتاريخ نهاية الرقم القومي": "id_expiry_date", "نوع المؤهل": "qual_type", "المؤهل": "qual",
    "التخصص": "specialization", "سنة التخرج": "grad_year", "الجامعه": "university",
    "تاريخ العمل بالشركة": "company_start", "تاريخ التعيين": "hire_date",
    "تاريخ بداية الخبرة": "experience_start", "تاريخ العمل بالقطاع": "sector_start",
    "المستوى الوظيفي": "level", "الدرجة الوظيفية": "grade", "الوظيفة": "job_title", "الوظيفية": "job_title",
    "إدارة المتغيرات": "variable_admin", "التبعية الفنية": "technical_dep",
    "الادارة الاصلية": "original_admin", "المنطقة": "region",
    "منطقة التسكين": "housing_region", "تليفون المنزل": "home_phone", "الموبايل": "mobile",
    "تاريخ الحصول على اخر وظيفة": "last_job_date", "القسم": "department", "الموقع": "site",
    "الندب": "secondment", "الوظائف": "job_code_title",
    "تاريخ اخر ترقية": "last_promotion_date", "تاريخ سنة الترقية": "promotion_year_date",
    "تحديد تاريخ الترقية": "promotion_date_override",
}

DECISION_MAP = {
    "رقم الاداء": "employee_code", "رقم الأداء": "employee_code", "الاسم": "employee_name",
    "نوع القرار": "decision_type", "من تاريخ": "from_date", "الى تاريخ": "to_date",
    "إلى تاريخ": "to_date", "ملاحظات": "notes", "رقم القرار": "decision_no",
    "المنطقة": "region",
}

STORE_MAP = {
    "idd_hafiz": "employee_code", "name_hafiz": "employee_name", "edara": "admin",
    "elmanteka": "region", "elhafiz": "amount", "hafiz_month": "month",
}

TRANSACTION_MAP = {
    "id_fred": "source_id",          # المفتاح الحقيقي للمعاملات في Access
    "id": "entry_id",                # tpl_entry.id — الصور في جدول Images بتشاور عليه في id2
    "alersaal": "direction", "IDD": "code", "nam_employ": "name", "manteka": "region",
    "geha_alersaal": "authority", "elqessm": "department", "from_date": "from_date",
    "almoda": "duration", "interval": "interval", "end_date": "end_date",
    "Subject": "subject", "note": "note", "answer": "answer", "rqm_krara": "decision_no",
    "date_answer": "date_answer", "sarky": "sarky",
}

IMAGE_MAP = {"id": "source_id", "IDD": "employee_code", "path": "path_original",
             "alqesm": "department", "id2": "record_source_id"}
FILE_TABLE_MAP = {"id": "source_id", "txtdate": "file_date", "Department": "department",
                  "Notes": "note", "FilePath": "path_original"}

JOB_CODE_MAP = {"كود الوظيفة": "code", "عدد سنين الترقية": "years_required",
                "الوظائف": "title", "الوظيفة المرشح عليها": "next_title"}

SARKY_ADDRESS_MAP = {"adres_sarky": "name"}
SARKY_DOC_MAP = {"id_sarky": "source_id", "date_sarky": "doc_date", "address": "address"}
SARKY_ENTRY_MAP = {"id": "source_id", "id_sarky": "doc_source", "id_adaa": "employee_code",
                   "name_emp": "employee_name", "nots": "note", "answr": "answer",
                   "dateanswer": "answer_date", "nom": "nom"}

# ed_emp وkararat وhafiz_store في ملفه ملهاش مفتاح أساسي (اتأكدت من الجداول نفسها)،
# فالمفتاح بيتكوّن من أعمدة معناها ثابت: رقم الأداء للموظف، و(الموظف + نوع القرار +
# التواريخ + رقم القرار) للقرار، و(الموظف + الشهر) للحافز. المعاملات ليها id_fred.
PLANS = [
    {"file": "ed_emp.csv", "mapping": EMP_MAP, "table": "employees", "title": "الموظفون",
     "key": ["code"], "employee": None, "require": ["code"]},
    {"file": "kararat.csv", "mapping": DECISION_MAP, "table": "decisions", "title": "القرارات",
     "key": ["employee_code", "decision_type", "from_date", "to_date", "decision_no"],
     "employee": "employee_code", "require": ["employee_code"]},
    {"file": "hafiz_store.csv", "mapping": STORE_MAP, "table": "store_moves", "title": "الحافز",
     "key": ["employee_code", "month"], "employee": "employee_code",
     "require": ["employee_code", "month"]},
    {"file": "tpl_entry.csv", "mapping": TRANSACTION_MAP, "table": "transactions",
     "title": "المعاملات", "key": ["source_id"], "employee": "code",
     "require": ["source_id"], "match_by_name": True},
    # مسارات المرفقات القديمة: بتتخزن نسبةً لجذر المرفقات، والمسار الأصلي بيفضل محفوظ
    {"file": "images.csv", "mapping": IMAGE_MAP, "table": "archive_files",
     "title": "مرفقات الصور", "key": ["source_id"], "employee": "employee_code",
     "require": ["source_id", "path_original"], "source_table": "Images"},
    {"file": "files_table.csv", "mapping": FILE_TABLE_MAP, "table": "archive_files",
     "title": "ملفات النماذج", "key": ["source_id"], "employee": None,
     "require": ["source_id", "path_original"], "source_table": "FilesTable"},
    # كود الوظائف: بدونه شاشة الترقيات ما بتطلعش أي نتيجة (كل الموظفين بيتستبعدوا)
    {"file": "job_codes.csv", "mapping": JOB_CODE_MAP, "table": "job_codes",
     "title": "كود الوظائف", "key": ["title"], "employee": None, "require": ["title"]},
    # السركي: tpl_sarky = أماكن السركي (27 صفًا)، tpl_sarky_new = مستندات السركي،
    # tpl_inter_sarky = تكليف الموظفين بالمستندات. المستندات ملهاش مفتاح في Access،
    # فالمفتاح هو id_sarky نفسه؛ والتكليف بيتحوّل من id_sarky لإصدار المستند المحلي.
    {"file": "tpl_sarky.csv", "mapping": SARKY_ADDRESS_MAP, "table": "sarky_addresses",
     "title": "أماكن السركي", "key": ["name"], "employee": None, "require": ["name"]},
    {"file": "tpl_sarky_new.csv", "mapping": SARKY_DOC_MAP, "table": "sarky_docs",
     "title": "مستندات السركي", "key": ["source_id"], "employee": None,
     "require": ["source_id", "doc_date", "address"]},
    {"file": "tpl_inter_sarky.csv", "mapping": SARKY_ENTRY_MAP, "table": "sarky_entries",
     "title": "تكليف السركي", "key": ["source_id"], "employee": "employee_code",
     "require": ["source_id"], "resolve": "sarky_docs"},
]


ROOT_NAMES = ("tanfizya", "files", "data")


def relative_to_root(path, root_names=ROOT_NAMES):
    """يحوّل مسار Access المطلق إلى مسار نسبي لجذر المرفقات.

    مثال: d:/tanfizya/801269/مرضى/09-09-2024/x.jpg  ->  801269/مرضى/09-09-2024/x.jpg
    ويرجع None لو المسار مش جوه الجذر المعروف (بيتحسب «برّه الجذر» وما بيتقريش).
    """
    text = str(path or "").strip().replace(chr(92), "/")
    if not text:
        return None
    parts = [part for part in text.split("/") if part]
    if not parts:
        return None
    if parts[0].endswith(":"):
        parts = parts[1:]
    if not parts:
        return None
    if parts[0].strip().lower() in [name.lower() for name in root_names]:
        parts = parts[1:]
    else:
        return None
    return "/".join(parts) if parts else None


def _prepare_archive_paths(conn, rows, blocked, source_table):
    """يضيف المسار النسبي واسم الملف لكل صف، ويسيب المسار الأصلي زي ما هو."""
    root = db.attachments_root(conn)
    ok = []
    for rec in rows:
        original = rec.get("path_original") or ""
        rel = relative_to_root(original)
        rec["source_table"] = source_table
        rec["path_original"] = original
        rec["file_name"] = original.replace("\\", "/").split("/")[-1] if original else ""
        if rel is None:
            blocked.append((rec, "المسار برّه جذر المرفقات — مش هيتقري"))
            continue
        rec["rel_path"] = rel
        ok.append(rec)
    return ok, blocked


def resolve_sarky_docs(conn, rows, blocked):
    """يحوّل id_sarky (رقم المستند في Access) لإصدار المستند المحلي.

    التكليف اللي بيشاور على مستند مش موجود في الملف بيتوقف بسبب واضح، ما بيتخمّنش.
    """
    mapping = {row["source_id"]: row["id"] for row in conn.execute(
        "SELECT id, source_id FROM sarky_docs WHERE source_id IS NOT NULL AND TRIM(source_id)<>''")}
    ok = []
    for rec in rows:
        doc_source = (rec.get("doc_source") or "").strip()
        if not doc_source:
            blocked.append((rec, "بدون رقم مستند سركي"))
            continue
        doc_id = mapping.get(doc_source)
        if doc_id is None:
            blocked.append((rec, "المستند رقم %s مش موجود في ملف مستندات السركي" % doc_source))
            continue
        rec["doc_id"] = doc_id
        ok.append(rec)
    return ok, blocked


def clean(value):
    if value is None:
        return ""
    value = str(value).strip()
    if value.endswith(".0") and value[:-2].isdigit():
        value = value[:-2]
    if len(value) >= 11 and value[4:5] == "-" and value[10:11] in ("T", " "):
        value = value[:10]
    return value


def read_csv(path):
    with open(path, encoding="utf-8-sig", newline="") as fh:
        sample = fh.read(4096)
        fh.seek(0)
        try:
            dialect = csv.Sniffer().sniff(sample, delimiters=",;\t")
        except csv.Error:
            dialect = csv.excel
        return list(csv.DictReader(fh, dialect=dialect))


def key_of(record, columns):
    return "|".join((record.get(column) or "") for column in columns)


def _match_by_name(conn, ok, blocked, employee_column="code"):
    """الصفوف الموقوفة بسبب «بدون رقم أداء»: بنحاول نطابق الاسم مع ملف الموظفين.

    المطابقة لازم تكون واحدة بس: الاسم اللي بيطابق أكتر من موظف بيفضل موقوف،
    والاسم اللي مش موجود بيفضل موقوف. مفيش دمج ولا تخمين.
    """
    import textnorm
    index = {}
    for row in conn.execute("SELECT code, name FROM employees"):
        index.setdefault(textnorm.normalize(row["name"]), []).append(row["code"])
    still_blocked = []
    recovered = 0
    for rec, reason in blocked:
        name = (rec.get("employee_name") or rec.get("name")
                or rec.get(employee_column.replace("code", "name")) or "").strip()
        codes = index.get(textnorm.normalize(name), []) if name else []
        if reason.startswith("بدون رقم أداء") and len(codes) == 1:
            rec[employee_column] = codes[0]
            ok.append(rec)
            recovered += 1
        elif reason.startswith("بدون رقم أداء") and len(codes) > 1:
            still_blocked.append((rec, "الاسم بيطابق %d موظفين — محتاج رقم أداء" % len(codes)))
        else:
            still_blocked.append((rec, reason))
    if recovered:
        print("   اترجع بالاسم: %d صف (اسم مطابق لموظف واحد في ملف الموظفين)" % recovered)
    return ok, still_blocked


def prepare(path, mapping, key_columns, employee_column=None, require=(), stats=None):
    """يقرأ الملف ويصنّف الصفوف بدون أي كتابة.

    - الصف الفاضي تمامًا بيتجاهل (مش خطأ).
    - الصف الناقص عمود أساسي بيتوقف بسبب واضح.
    - الصفوف اللي ليها نفس المفتاح بيتوقفوا كلهم: مفيش اختيار واحد منهم ولا دمج.
    """
    if isinstance(key_columns, str):
        key_columns = [key_columns]
    rows = []
    raw_rows = read_csv(path)
    for index, raw in enumerate(raw_rows, start=2):
        record = {"_row": index}
        for key, value in raw.items():
            column = mapping.get((key or "").strip())
            if column:
                record[column] = clean(value)
        if any(v for k, v in record.items() if k != "_row"):
            rows.append(record)
    if stats is not None:
        stats["read"] = len(raw_rows)
        stats["empty"] = len(raw_rows) - len(rows)
    counts = {}
    for rec in rows:
        counts[key_of(rec, key_columns)] = counts.get(key_of(rec, key_columns), 0) + 1
    ok, blocked = [], []
    for rec in rows:
        employee = rec.get(employee_column, "") if employee_column else ""
        missing = [column for column in require if not (rec.get(column) or "").strip()]
        key = key_of(rec, key_columns)
        if employee_column and not employee:
            blocked.append((rec, "بدون رقم أداء للموظف"))
        elif not key.strip("|").strip():
            blocked.append((rec, "بدون %s" % "، ".join(key_columns)))
        elif missing:
            blocked.append((rec, "بدون %s" % "، ".join(missing)))
        elif counts.get(key, 0) > 1:
            blocked.append((rec, "نفس المفتاح مكرر داخل الملف (%d صفوف)" % counts[key]))
        else:
            ok.append(rec)
    return ok, blocked


def write_rows(conn, table, key_columns, rows, mode="safe"):
    """يكتب الصفوف: الموجود بنفس المفتاح بيتخطى (safe) أو يتحدث (update)."""
    if isinstance(key_columns, str):
        key_columns = [key_columns]
    inserted = updated = skipped = 0
    columns = [row["name"] for row in conn.execute("PRAGMA table_info(%s)" % table)]
    for rec in rows:
        data = {k: v for k, v in rec.items() if k != "_row"}
        where = " AND ".join("%s=?" % column for column in key_columns)
        params = [data.get(column) for column in key_columns]
        found = conn.execute("SELECT id FROM %s WHERE %s" % (table, where), params).fetchone()
        if found:
            if mode != "update":
                skipped += 1
                continue
            sets = ", ".join("%s=?" % key for key in data)
            conn.execute("UPDATE %s SET %s WHERE id=?" % (table, sets),
                         list(data.values()) + [found["id"]])
            updated += 1
        else:
            if "created_at" in columns:
                data.setdefault("created_at", db.now())
            names = ", ".join(data.keys())
            marks = ", ".join("?" for _ in data)
            conn.execute("INSERT INTO %s (%s) VALUES (%s)" % (table, names, marks),
                         list(data.values()))
            inserted += 1
    return inserted, updated, skipped


def _print_archive_summary(conn):
    """ملخص مرفقات الأرشيف: كام صف بيشاور على ملف موجود، وكام ناقص، وكام برّه الجذر."""
    try:
        total = conn.execute("SELECT COUNT(*) c FROM archive_files").fetchone()["c"]
    except Exception:
        return
    if not total:
        return
    root = db.attachments_root(conn)
    inside = conn.execute("SELECT COUNT(*) c FROM archive_files"
                          " WHERE TRIM(COALESCE(rel_path,''))<>''").fetchone()["c"]
    present = missing = 0
    for row in conn.execute("SELECT rel_path FROM archive_files"
                            " WHERE TRIM(COALESCE(rel_path,''))<>''"):
        if os.path.isfile(os.path.join(root, *row["rel_path"].split("/"))):
            present += 1
        else:
            missing += 1
    outside = total - inside
    print("\n== مرفقات الأرشيف في البرنامج")
    print("   صفوف: %d — مسارها جوه الجذر: %d — برّه الجذر (مش هتتقرا): %d"
          % (total, inside, outside))
    print("   ملف موجود على القرص الآن: %d — مش موجود (هيوصل لما تنقل المجلد): %d"
          % (present, missing))
    print("   جذر المرفقات الحالي: %s" % root)


def _print_sarky_summary(conn):
    """ملخص السركي: المستندات والتكليفات، وهل بتوصل للأماكن الـ27 وأنواع السركي."""
    try:
        docs = conn.execute("SELECT COUNT(*) c FROM sarky_docs").fetchone()["c"]
    except Exception:
        return
    entries = conn.execute("SELECT COUNT(*) c FROM sarky_entries").fetchone()["c"]
    addresses = conn.execute("SELECT COUNT(*) c FROM sarky_addresses").fetchone()["c"]
    matched = conn.execute(
        "SELECT COUNT(*) c FROM sarky_docs d WHERE TRIM(COALESCE(d.address,'')) IN"
        " (SELECT name FROM sarky_addresses)").fetchone()["c"]
    orphan = conn.execute(
        "SELECT COUNT(*) c FROM sarky_docs d WHERE TRIM(COALESCE(d.address,''))<>'' AND"
        " TRIM(d.address) NOT IN (SELECT name FROM sarky_addresses)").fetchone()["c"]
    no_employee = conn.execute(
        "SELECT COUNT(*) c FROM sarky_entries e WHERE TRIM(COALESCE(e.employee_code,''))<>'' AND"
        " e.employee_code NOT IN (SELECT code FROM employees)").fetchone()["c"]
    answers = conn.execute("SELECT answer, COUNT(*) c FROM sarky_entries"
                           " GROUP BY answer ORDER BY c DESC").fetchall()
    print("\n== السركي في البرنامج بعد النقل")
    print("   أماكن السركي: %d · مستندات: %d · تكليفات: %d" % (addresses, docs, entries))
    print("   مستندات مكانها من الأماكن المسجلة: %d — مكانها مش في القائمة: %d"
          % (matched, orphan))
    print("   تكليفات برقم أداء مش في ملف العاملين: %d" % no_employee)
    if answers:
        print("   قيم الرد: " + " · ".join("%s=%d" % (row["answer"] or "(فاضي)", row["c"])
                                          for row in answers))


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--folder", required=True, help="مجلد ملفات CSV المصدّرة من Access")
    parser.add_argument("--write", action="store_true", help="كتابة فعلية (بدونها معاينة فقط)")
    parser.add_argument("--mode", choices=["safe", "update"], default="safe",
                        help="safe = إضافة الجديد فقط، update = تحديث الموجود أيضًا")
    args = parser.parse_args()

    started = time.time()
    db.init_db()
    conn = db.connect()
    total_blocked = 0
    summary = []
    for plan in PLANS:
        path = os.path.join(args.folder, plan["file"])
        if not os.path.exists(path):
            print("تخطي (غير موجود):", plan["file"])
            continue
        stats = {}
        ok, blocked = prepare(path, plan["mapping"], plan["key"], plan["employee"],
                              plan["require"], stats)
        if plan.get("source_table"):
            ok, blocked = _prepare_archive_paths(conn, ok, blocked, plan["source_table"])
        if plan.get("match_by_name"):
            # صف بدون رقم أداء بس عنده اسم موظف: لو الاسم مطابق لموظف واحد بس في
            # ملف الموظفين بناخده، ولو مش موجود أو مكرر بيفضل موقوف (مفيش تخمين).
            ok, blocked = _match_by_name(conn, ok, blocked, plan["employee"])
        if plan.get("resolve") == "sarky_docs":
            # المستندات لازم تكون مكتوبة قبل التكليف عشان التحويل يلاقيها
            ok, blocked = resolve_sarky_docs(conn, ok, blocked)
            for rec in ok:
                rec.pop("doc_source", None)
        total_blocked += len(blocked)
        print("\n== %s → %s" % (plan["file"], plan["table"]))
        print("   صفوف في الملف: %d — فاضية تمامًا (اتجاهلت): %d — سليمة: %d — موقوفة: %d"
              % (stats.get("read", 0), stats.get("empty", 0), len(ok), len(blocked)))
        reasons = {}
        for _rec, reason in blocked:
            label = reason.split(" (")[0]
            reasons[label] = reasons.get(label, 0) + 1
        for reason, count in sorted(reasons.items(), key=lambda item: -item[1])[:8]:
            print("   سبب الوقف: %s — %d صف" % (reason, count))
        for rec, reason in blocked[:10]:
            print("   موقوف: صف %s — %s — %s"
                  % (rec["_row"], key_of(rec, plan["key"]) or "—", reason))
        if len(blocked) > 10:
            print("   ... ويوجد %d صفًا موقوفًا آخر" % (len(blocked) - 10))
        if args.write:
            inserted, updated, skipped = write_rows(conn, plan["table"], plan["key"], ok,
                                                    args.mode)
            print("   تم: جديد %d / محدث %d / موجود لم يُلمس %d" % (inserted, updated, skipped))
            summary.append((plan["title"], len(ok) + len(blocked), inserted, updated, skipped,
                            len(blocked)))
        else:
            print("   معاينة فقط — لم يُكتب شيء (أضف --write للتنفيذ)")
            summary.append((plan["title"], len(ok) + len(blocked), 0, 0, 0, len(blocked)))
    if args.write:
        conn.commit()
        print("\n== الملخص: في الملف / كتب / محدث / موجود لم يُلمس / موقوف")
        for title, read, inserted, updated, skipped, blocked in summary:
            print("   %-12s %6d / %6d / %6d / %6d / %6d"
                  % (title, read, inserted, updated, skipped, blocked))
        print("\nتم النقل في %.1f ثانية. راجع الأرقام ثم خُذ نسخة احتياطية من صفحة الإعدادات."
              % (time.time() - started))
        try:
            missing = conn.execute(
                "SELECT COUNT(*) c FROM (SELECT DISTINCT TRIM(region) r FROM employees"
                " WHERE region IS NOT NULL AND TRIM(region)<>'' AND TRIM(region) NOT IN"
                " (SELECT name FROM regions))").fetchone()["c"]
        except Exception:
            missing = 0
        _print_archive_summary(conn)
        db._upgrade_sarky_numbers(conn)
        conn.commit()
        _print_sarky_summary(conn)
        if missing:
            print("\nالمناطق: %d منطقة موجودة في ملف العاملين ومش في قائمة المناطق."
                  " افتح شاشة /regions/check واضغط «أضف الناقص» — كده القائمة المنسدلة"
                  " بتطابق اللي في ملف العاملين." % missing)
    else:
        conn.rollback()
    if total_blocked:
        print("\nملاحظة: %d صفًا موقوفًا لم يُكتب. صحّح هذه الصفوف في Access ثم أعد التصدير."
              % total_blocked)
    conn.close()


if __name__ == "__main__":
    main()
