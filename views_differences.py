"""تقرير الفروق بين حساب الملف الأصلي وبيانات النظام الآخر (old11 مقابل new11).

المصدر: استعلام الملف الأصلي الذي يبني `differences_report`، وهو يقارن جدولين:
- `old11`: القيم التي يحسبها الملف من البيان اليومي (المحرك في monthly.py).
- `new11`: القيم الواردة من النظام الآخر (الرواتب/الحوافز) — تُستورد هنا من Excel.

قاعدة كل عمود كما في الاستعلام:
- فروق عددية = old − new، وإذا تساوى الطرفان تكون القيمة صفرًا.
- الفئات = old إذا اختلف عن مجموع (مأمورية فئة 1+2+3)، وإلا صفر.
- فرق_الدقائق = تجاوز 240 من old إن وُجد.
- ساعات_بعد_45 والأعمدة التي مصدرها new فقط (الانصراف والتأخير والجزاءات ومرضي غير معتمد):
  تُنقل من new كما هي إن كانت أكبر من صفر.
- «الحقول فيها أخطاء» = أسماء الأعمدة التي ليست صفرًا، مفصولة بفاصلة — كما في الملف.

لا تُحسب أي مبالغ جزاءات من الملف: قيمها تأتي من النظام الآخر كما هي.
"""
import uuid

from flask import (Blueprint, abort, current_app, flash, redirect, render_template,
                   request, send_file, session, url_for)

import db
import imports_guard
from reports import pdf_bytes, xlsx_bytes
from views_monthly import compute_summary

bp = Blueprint("differences", __name__)

# نتائج المقارنة المباشرة: في الذاكرة بس (مفيش ملفات ولا صفوف في القاعدة).
# مفتاحها token عشوائي، وبتتقفل بعد ساعة أو لما البرنامج يقفل.
LIVE_RESULTS = {}
LIVE_TTL_SECONDS = 3600

HEADER_MAP = {
    "رقم اداء": "employee_code", "رقم_اداء": "employee_code", "رقم الأداء": "employee_code",
    "الاســــــــــم": "name", "الاسم": "name", "منطقة": "region", "المنطقة": "region",
    "الادارة": "admin", "الإدارة": "admin",
    "اعتيادي": "regular", "عارضة": "casual", "مرضي": "sick", "بدل راحة": "rest",
    "بدل عطلة": "holiday", "اصابة عمل": "injury", "الاجر الاضافي": "overtime_pay",
    "ساعات بعد 45 ساعة مرجحة": "hours_after_45", "بدل الوجبات": "meals",
    "الاستدعاء للقوات المسلحة": "military_call", "مأمورية فئة 1": "cat1",
    "مأمورية فئة 2": "cat2", "مأمورية فئة 3": "cat3",
    "خصم بدل الانتقال": "transport_deduction", "بدل المشروبات": "drinks", "تصاريح": "permits",
    "ساعات الرضاعه": "nursing", "انصراف مبكرا لظروف خاصة": "early_leave",
    "غياب بدون اذن": "absence", "ساعات انصراف بدون اذن": "checkout_hours",
    "عدد مرات انصراف بدون اذن": "checkout_count", "ساعات تأخير بدون اذن": "late_hours",
    "عدد مرات تأخير بدون اذن": "late_count", "جزاءات غياب بدون اذن": "absence_penalty",
    "جزاءات انصراف بدون اذن": "checkout_penalty", "جزاءات تأخير بدون اذن": "late_penalty",
    "الاجمالي": "total_penalty", "مرضي غير معتمد": "unapproved_sick",
}

NUMERIC_FIELDS = ("regular", "casual", "sick", "rest", "holiday", "injury", "overtime_pay",
                  "hours_after_45", "meals", "military_call", "cat1", "cat2", "cat3",
                  "transport_deduction", "drinks", "permits", "nursing", "early_leave",
                  "absence", "checkout_hours", "checkout_count", "late_hours", "late_count",
                  "absence_penalty", "checkout_penalty", "late_penalty", "total_penalty",
                  "unapproved_sick")

# ترتيب الأعمدة وأسماؤها كما في مخرجات qur4 (مراجعة المتغيرات الشهرية في Access)
COLUMNS = [
    ("employee_code", "رقم اداء"), ("employee_name", "الاسم"), ("region", "منطقة"),
    ("regular", "اعتيادي"), ("casual", "عارضة"), ("sick", "مرضي"),
    ("rest", "بدل_راحه"), ("holiday", "بدل_عطلة"), ("injury", "اصابه_عمل"),
    ("overtime", "الاضافي"), ("hours_after_45", "ساعات_بعد_45"), ("meals", "بدل_الوجبات"),
    ("categories", "الفئات"), ("transport", "بدل_الانتقال"), ("drinks", "المشروبات"),
    ("permits", "تصاريح"), ("minutes_diff", "فرق_الدقائق"), ("hours", "الساعات"),
    ("absence", "غياب_بدون_اذن"), ("checkout_hours", "ساعات_انصراف"),
    ("checkout_count", "عدد_ساعات_انصراف"), ("late_hours", "ساعات_تأخير"),
    ("late_count", "عدد_تأخير"), ("absence_penalty", "جزاء_غياب"),
    ("checkout_penalty", "جزاء_انصراف"), ("late_penalty", "جزاء_تأخير"),
    ("total_penalty", "اجمالى_الجزاء"), ("unapproved_sick", "مرضي_غير_معتمد"),
    ("error_fields", "الحقول_فيها_اخطاء"),
]

# أعمدة تفصيل مخفية افتراضيًا: بتظهر بزرار «اعرض التفصيل» وبتتصدّر دايمًا
DETAIL_COLUMNS = [
    ("permits_ours", "تصاريح (عندنا)"),
    ("late_ours", "تأخير (عندنا)"),
]

# اسم العمود في نص «الحقول فيها أخطاء» كما في الملف الأصلي
ERROR_LABELS = [
    ("regular", "اعتيادي"), ("casual", "عارضة"), ("sick", "مرضي"), ("rest", "بدل_راحة"),
    ("holiday", "بدل_عطلة"), ("injury", "اصابه_عمل"), ("overtime", "الاضافي"),
    ("hours_after_45", "ساعات_بعد_45"), ("meals", "بدل_الوجبات"), ("categories", "الفئات"),
    ("transport", "بدل_الانتقال"), ("drinks", "المشروبات"), ("permits", "تصاريح"),
    ("minutes_diff", "فرق_الدقائق"), ("hours", "الساعات"), ("absence", "غياب_بدون_اذن"),
    ("checkout_hours", "ساعات_انصراف"), ("checkout_count", "عدد_ساعات_انصراف"),
    ("late_hours", "ساعات_تأخير"), ("late_count", "عدد_تأخير"), ("absence_penalty", "جزاء_غياب"),
    ("checkout_penalty", "جزاء_انصراف"), ("late_penalty", "جزاء_تأخير"),
    ("total_penalty", "اجمالى_الجزاء"), ("unapproved_sick", "مرضي_غير_معتمد"),
]


def _connect():
    return db.connect(current_app.config["DB_PATH"])


def _diff(old, new):
    old = float(old or 0)
    new = float(new or 0)
    return 0.0 if abs(old - new) < 1e-9 else round(old - new, 3)


def _positive(value):
    value = float(value or 0)
    return value if value > 0 else 0.0


def compare_row(old_row, new_row):
    """يحسب صف differences_report لموظف واحد بنفس صيغ الاستعلام الأصلي."""
    o = old_row or {}
    n = new_row or {}
    result = {
        "employee_code": n.get("employee_code") or o.get("employee_code") or "",
        "employee_name": n.get("name") or o.get("employee_name") or "",
        "region": n.get("region") or "",
        "regular": _diff(o.get("count_اعتيادي"), n.get("regular")),
        "casual": _diff(o.get("count_عارضة"), n.get("casual")),
        "sick": _diff(o.get("count_مرضي"), n.get("sick")),
        "rest": _diff(o.get("count_بدل راحة"), n.get("rest")),
        "holiday": _diff(o.get("count_بدل عطلة"), n.get("holiday")),
        "injury": _diff(o.get("count_اصابة عمل"), n.get("injury")),
        "overtime": _diff(o.get("overtime_total"), n.get("overtime_pay")),
        # تُنقل من النظام الآخر كما هي إن كانت أكبر من صفر (زي باقي أعمدة new)
        "hours_after_45": _positive(n.get("hours_after_45")),
        "meals": _diff(o.get("meals_allowance"), n.get("meals")),
        "categories": 0.0 if abs(float(o.get("categories") or 0)
                                 - (float(n.get("cat1") or 0) + float(n.get("cat2") or 0)
                                    + float(n.get("cat3") or 0))) < 1e-9
                      else round(float(o.get("categories") or 0), 3),
        "transport": _diff(o.get("transport"), n.get("transport_deduction")),
        "drinks": _diff(o.get("drinks"), n.get("drinks")),
        # قرار المستخدم ٢٠/١٢ (متحقَّق على ملف التجميعي الحقيقي): «تصاريح» عندهم
        # = تصاريحنا + تأخيرنا. الدليل: ١١٩١ من ١١٩٢ مطابقين، و٨٧٧ منهم تأخيرهم صفر
        # فبيبانوا كأنهم «تصاريح بس». التفصيل في أعمدة مخفية للمراجعة.
        "permits": _diff(float(o.get("permit_minutes") or 0) + float(o.get("late_minutes") or 0),
                         n.get("permits")),
        "permits_ours": round(float(o.get("permit_minutes") or 0), 3),
        "late_ours": round(float(o.get("late_minutes") or 0), 3),
        "minutes_diff": float(o.get("over_threshold") or 0) if float(o.get("over_threshold") or 0) > 0 else 0,
        "hours": _diff(o.get("hours_deduction"),
                       float(n.get("nursing") or 0) + float(n.get("early_leave") or 0)),
        "absence": _diff(o.get("count_غياب بدون اذن"), n.get("absence")),
        "checkout_hours": _positive(n.get("checkout_hours")),
        "checkout_count": _positive(n.get("checkout_count")),
        "late_hours": _positive(n.get("late_hours")),
        "late_count": _positive(n.get("late_count")),
        "absence_penalty": _positive(n.get("absence_penalty")),
        "checkout_penalty": _positive(n.get("checkout_penalty")),
        "late_penalty": _positive(n.get("late_penalty")),
        "total_penalty": _positive(n.get("total_penalty")),
        "unapproved_sick": _positive(n.get("unapproved_sick")),
    }
    result["error_fields"] = "".join("%s, " % label for key, label in ERROR_LABELS
                                     if abs(float(result.get(key) or 0)) > 1e-9)
    return result


_CACHE = {}


def _fingerprint(conn, batch_id, new_batch):
    """بصمة البيانات: أي تغيير في الدفعتين بيبطّل الكاش."""
    a = conn.execute("SELECT COUNT(*) c, MAX(id) t FROM daily_rows WHERE batch_id=?",
                     (batch_id,)).fetchone()
    b = conn.execute("SELECT COUNT(*) c, MAX(created_at) t FROM new_system_rows WHERE batch_id=?",
                     (new_batch,)).fetchone()
    return (a["c"], a["t"], b["c"], b["t"])


def _cached_build(conn, batch_id, new_batch):
    """نفس الدفعتين = نفس النتيجة: بنحسب مرة ونحتفظ بيها (بحد أقصى ٨ نتايج)."""
    key = (str(batch_id), str(new_batch), _fingerprint(conn, batch_id, new_batch))
    if key in _CACHE:
        return _CACHE[key]
    rows = build(conn, batch_id, new_batch)
    _CACHE[key] = rows
    if len(_CACHE) > 8:
        _CACHE.pop(next(iter(_CACHE)))
    return rows


def build(conn, batch_id, new_batch):
    # نفس مسار شاشة الملخص الشهري: حساب يومي كامل ثم تجميع
    old_summary = {row["employee_code"]: row for row in compute_summary(conn, batch_id)}
    new_rows = {row["employee_code"]: dict(row) for row in conn.execute(
        "SELECT * FROM new_system_rows WHERE batch_id=?", (new_batch,))}
    codes = sorted(set(old_summary) | set(new_rows))
    return [compare_row(old_summary.get(code), new_rows.get(code)) for code in codes]


@bp.route("/differences")
def index():
    conn = _connect()
    batches = conn.execute("SELECT id, title, period FROM daily_batches ORDER BY id DESC").fetchall()
    new_batches = conn.execute(
        "SELECT r.batch_id, COUNT(*) c, MAX(r.created_at) t,"
        " MAX(COALESCE(b.name,'')) name FROM new_system_rows r"
        " LEFT JOIN new_system_batches b ON b.batch_id = r.batch_id"
        " GROUP BY r.batch_id ORDER BY t DESC").fetchall()
    # الشاشة ما بتحسبش حاجة لحد ما المستخدم يختار الدفعتين ويضغط «عرض»
    # (كانت بتاخد آخر بيان وآخر دفعة وتحسب تلقائيًا = ~١٦ ثانية كل فتحة)
    batch_id = (request.args.get("batch") or "").strip()
    new_batch = (request.args.get("new_batch") or "").strip()
    chosen = bool(batch_id and new_batch)
    all_rows = _cached_build(conn, batch_id, new_batch) if chosen else []
    with_errors = [r for r in all_rows if r["error_fields"]]
    # «اللي فيه فروق بس» (طلب المستخدم ٢٠/١٢): مفعّل افتراضيًا، والرجوع للكل بـ?all=1
    errors_only = request.args.get("all") != "1"
    rows = with_errors if errors_only else all_rows
    # ترقيم صفحات: ١٠٠ صف في الصفحة بدل رندر كل الصفوف
    try:
        page = max(int(request.args.get("page") or 1), 1)
    except ValueError:
        page = 1
    per_page = 100
    filtered_total = len(rows)
    pages = max((filtered_total + per_page - 1) // per_page, 1)
    rows = rows[(page - 1) * per_page: page * per_page]
    import monthly_snapshots
    period = ""
    for item in batches:
        if batch_id and str(item["id"]) == str(batch_id):
            period = (item["period"] or "")[:7]
    # تحذير التطابق: لو الدفعتين مش لنفس الموظفين، المقارنة كلها بلا معنى
    overlap = {"batch_codes": 0, "new_codes": 0, "common": 0, "ratio": 1.0, "warn": False}
    if chosen:
        batch_codes = conn.execute(
            "SELECT COUNT(DISTINCT TRIM(employee_code)) c FROM daily_rows WHERE batch_id=?",
            (batch_id,)).fetchone()["c"] or 0
        new_codes = conn.execute(
            "SELECT COUNT(DISTINCT TRIM(employee_code)) c FROM new_system_rows WHERE batch_id=?",
            (new_batch,)).fetchone()["c"] or 0
        common = conn.execute(
            "SELECT COUNT(*) c FROM (SELECT DISTINCT TRIM(employee_code) c FROM daily_rows"
            " WHERE batch_id=?) a JOIN (SELECT DISTINCT TRIM(employee_code) c FROM"
            " new_system_rows WHERE batch_id=?) b ON a.c = b.c",
            (batch_id, new_batch)).fetchone()["c"] or 0
        ratio = float(common) / float(max(batch_codes, new_codes, 1))
        overlap = {"batch_codes": batch_codes, "new_codes": new_codes, "common": common,
                   "ratio": ratio, "warn": ratio < 0.5}
    month = (request.args.get("month") or period or db.today_cairo()[:7])[:7]
    saved = monthly_snapshots.saved_for(conn, month)
    conn.close()
    return render_template("differences_new.html", rows=rows, columns=COLUMNS, batches=batches,
                           new_batches=new_batches, batch_id=batch_id, new_batch=new_batch,
                           total=filtered_total, with_errors=len(with_errors),
                           all_total=len(all_rows), errors_only=errors_only, chosen=chosen,
                           page=page, pages=pages, month=month, saved=saved,
                           overlap=overlap, detail_columns=DETAIL_COLUMNS,
                           show_detail=request.args.get("detail") == "1")


def _read_batch(upload):
    """يقرأ ملف تجميع من غير أي تخزين. يرجّع (records, skipped).

    نفس قراءة `_store_batch` بالظبط — الفرق إن مفيش INSERT خالص، عشان المقارنة
    المباشرة بين ملفين المستخدم بيختارهم من جهازه (طلب المستخدم ٢١/١٢) من غير
    ما الملفين يتحفظوا كنسخ.
    """
    from openpyxl import load_workbook
    wb = load_workbook(upload, data_only=True)
    ws = wb.active
    # صف العناوين مش لازم يكون الأول: ملفات الأكسس فيها عنوان الشركة والمنطقة قبله
    header_row = 1
    header = []
    for index, values in enumerate(ws.iter_rows(min_row=1, max_row=12, values_only=True), 1):
        cells = [str(v).strip() if v is not None else "" for v in values]
        mapped = [HEADER_MAP.get(cell) for cell in cells]
        if "employee_code" in mapped:
            header, header_row = cells, index
            break
    columns = [HEADER_MAP.get(h) for h in header]
    if "employee_code" not in columns:
        raise ValueError("الملف لازم يحتوي عمود رقم اداء")
    records = []
    skipped = 0
    for values in ws.iter_rows(min_row=header_row + 1, values_only=True):
        record = {}
        for value, column in zip(values, columns):
            if not column:
                continue
            if column in NUMERIC_FIELDS:
                try:
                    record[column] = float(str(value).replace(",", "")) if value not in (None, "") else 0.0
                except ValueError:
                    record[column] = 0.0
            else:
                record[column] = "" if value is None else str(value).strip()
        if isinstance(record.get("employee_code"), str):
            record["employee_code"] = record["employee_code"].replace(".0", "").strip()
        if not record.get("employee_code"):
            skipped += 1
            continue
        records.append(record)
    return records, skipped


def _store_batch(conn, upload, name="", period="", user="", file_name=""):
    """يقرأ ملف تجميع (نفس أعمدة new11) ويخزّنه كدفعة. يرجّع (batch_id, added, skipped)."""
    records, skipped = _read_batch(upload)
    batch_id = uuid.uuid4().hex[:12]
    added = 0
    for record in records:
        record["batch_id"] = batch_id
        record["created_at"] = db.now()
        cols = ", ".join(record.keys())
        marks = ", ".join("?" for _ in record)
        conn.execute("INSERT INTO new_system_rows (%s) VALUES (%s)" % (cols, marks),
                     list(record.values()))
        added += 1
    # هوية الدفعة: الاسم + الفترة + الملف + مين استورد (طلب المستخدم ٢٠/١٢)
    conn.execute("INSERT INTO new_system_batches(batch_id, name, rows_count, created_at,"
                 " period, file_name, imported_by) VALUES(?,?,?,?,?,?,?)"
                 " ON CONFLICT(batch_id) DO UPDATE SET name=excluded.name,"
                 " rows_count=excluded.rows_count, period=excluded.period,"
                 " file_name=excluded.file_name, imported_by=excluded.imported_by",
                 (batch_id, (name or "").strip(), added, db.now(), (period or "").strip(),
                  (file_name or getattr(upload, "filename", "") or "").strip(), user or ""))
    return batch_id, added, skipped


@bp.route("/differences/import-center", methods=["POST"])
@imports_guard.import_guard
def import_from_center():
    """استيراد الملف التجميعي من شاشة الاستيراد الموحّدة (نفس مسار الشاشة)."""
    upload = request.files.get("file")
    if not upload or not upload.filename:
        flash("اختر ملف Excel التجميعي", "error")
        return redirect(url_for("import_center.index"))
    conn = _connect()
    db.sync_columns(conn)
    try:
        batch_id, added, skipped = _store_batch(
            conn, upload, request.form.get("title") or "", request.form.get("period") or "",
            session["user"]["username"], upload.filename)
    except ValueError as error:
        conn.close()
        flash(str(error), "error")
        return redirect(url_for("import_center.index"))
    db.audit(conn, session["user"]["username"], "import", "new_system_rows", batch_id,
             "center added=%d skipped=%d" % (added, skipped))
    conn.commit()
    conn.close()
    flash("اتستورد الملف التجميعي: %d صف (متجاهَل %d)" % (added, skipped), "ok")
    return redirect(url_for("import_center.index"))


@bp.route("/differences/batch/<batch_id>/approve", methods=["POST"])
def approve_batch(batch_id):
    conn = _connect()
    conn.execute("UPDATE new_system_batches SET approved=1, approved_by=?, approved_at=?"
                 " WHERE batch_id=?", (session["user"]["username"], db.now(), batch_id))
    db.audit(conn, session["user"]["username"], "approve", "new_system_batches", 0, batch_id)
    conn.commit()
    conn.close()
    flash("اتعتمدت الدفعة", "ok")
    return redirect(url_for("import_center.index"))


@bp.route("/differences/batch/<batch_id>/unapprove", methods=["POST"])
def unapprove_batch(batch_id):
    conn = _connect()
    conn.execute("UPDATE new_system_batches SET approved=0, approved_by=NULL, approved_at=NULL"
                 " WHERE batch_id=?", (batch_id,))
    db.audit(conn, session["user"]["username"], "unapprove", "new_system_batches", 0, batch_id)
    conn.commit()
    conn.close()
    flash("اتلغى الاعتماد — الدفعة بقت قابلة للتعديل", "ok")
    return redirect(url_for("import_center.index"))


@bp.route("/differences/import", methods=["POST"])
@imports_guard.import_guard
def import_new():
    upload = request.files.get("file")
    if not upload or not upload.filename:
        flash("اختر ملف Excel", "error")
        return redirect(url_for("differences.index"))
    conn = _connect()
    db.sync_columns(conn)
    try:
        batch_id, added, skipped = _store_batch(conn, upload,
                                                request.form.get("name") or "")
    except ValueError as error:
        conn.close()
        flash(str(error), "error")
        return redirect(url_for("differences.index"))
    db.audit(conn, session["user"]["username"], "import", "new_system_rows", batch_id,
             "added=%d skipped=%d" % (added, skipped))
    conn.commit()
    conn.close()
    flash("تم استيراد %d صفًا (متجاهَل %d بلا رقم أداء)" % (added, skipped), "ok" if added else "error")
    return redirect(url_for("differences.index", new_batch=batch_id))


@bp.route("/differences/two", methods=["POST"])
@imports_guard.import_guard
def upload_two():
    """ملفا التجميع مرة واحدة: القديم والجديد — ثم نفس شاشة المقارنة القديمة.

    المقارنة والتخطيط هما هما؛ اللي اتغيّر إن الاستيراد بقى خطوة واحدة من الشاشة.
    """
    old_file = request.files.get("old_file")
    new_file = request.files.get("new_file")
    if not (old_file and old_file.filename and new_file and new_file.filename):
        flash("اختار ملفين: التجميع القديم والتجميع الجديد", "error")
        return redirect(url_for("differences.index"))
    # «قارن من غير ما تحفظ» (طلب المستخدم ٢١/١٢): الملفان بيتقروا في الذاكرة،
    # بيتقارنوا، وبيخرجوا من غير أي تخزين ولا سطر في القاعدة.
    if (request.form.get("mode") or "").strip() == "live":
        try:
            old_records, _ = _read_batch(old_file)
            new_records, _ = _read_batch(new_file)
        except ValueError as error:
            flash("الملف: %s" % error, "error")
            return redirect(url_for("differences.index"))
        old_map = {str(r["employee_code"]).strip(): r for r in old_records}
        new_map = {str(r["employee_code"]).strip(): r for r in new_records}
        rows = _compare_maps(old_map, new_map)
        totals = {"employees": len({row["employee_code"] for row in rows}),
                  "changed": len({row["employee_code"] for row in rows
                                  if any(abs(v) > 0.001 for v in row["differences"].values())}),
                  "fields": len(NUMERIC_FIELDS)}
        if request.form.get("all") != "1":
            rows = [row for row in rows
                    if any(abs(v) > 0.001 for v in row["differences"].values())]
        totals["shown"] = len(rows)
        token = _remember_live(rows, totals, old_file.filename, new_file.filename)
        return redirect(url_for("differences.live_view", token=token,
                                all=("1" if request.form.get("all") == "1" else "0")))
    conn = _connect()
    stored = []
    try:
        for label, upload in (("old", old_file), ("new", new_file)):
            batch_id, added, skipped = _store_batch(
                conn, upload, request.form.get("%s_name" % label) or "")
            stored.append((label, batch_id, added, skipped))
    except ValueError as error:
        conn.rollback()
        conn.close()
        flash("ملف %s: %s" % ("القديم" if not stored else "الجديد", error), "error")
        return redirect(url_for("differences.index"))
    for label, batch_id, added, skipped in stored:
        db.audit(conn, session["user"]["username"], "import", "new_system_rows", batch_id,
                 "two-file %s added=%d skipped=%d" % (label, added, skipped))
    conn.commit()
    conn.close()
    old_batch = stored[0][1]
    new_batch = stored[1][1]
    flash("اتقرأ الملفان: القديم %d صفًا، الجديد %d صفًا — والفرق تحت."
          % (stored[0][2], stored[1][2]), "ok")
    return redirect(url_for("differences.compare_aggregates", old=old_batch, new=new_batch))


def _remember_live(rows, totals, old_name, new_name):
    """يحفظ نتيجة المقارنة المباشرة في الذاكرة ويرجّع توكن — مفيش أي تخزين على القرص."""
    import time
    now = time.time()
    for key in [k for k, v in LIVE_RESULTS.items() if now - v["at"] > LIVE_TTL_SECONDS]:
        LIVE_RESULTS.pop(key, None)
    token = uuid.uuid4().hex[:12]
    LIVE_RESULTS[token] = {"rows": rows, "totals": totals, "old_name": old_name,
                           "new_name": new_name, "at": now}
    return token


def _live_diff_rows(saved):
    """صف واحد لكل موظف عنده فرق — ده اللي بيتصدّر وبيتطبع (طلب المستخدم ٢١/١٢).

    الشاشة بتعرض صفّين لكل موظف (قديم/جديد) زي المقارنة المحفوظة، لكن التصدير
    والطباعة بيروحوا للفرق بس: صف واحد للموظف، ولو مفيش فرق ما يظهرش خالص.
    """
    seen = set()
    out = []
    for row in saved["rows"]:
        if not any(abs(v) > 0.001 for v in row["differences"].values()):
            continue
        code = str(row["employee_code"]).strip()
        if code in seen:
            continue
        seen.add(code)
        out.append(row)
    return out


def _live_fields(rows):
    """الأعمدة اللي فيها فرق فعلًا — عشان الطباعة والتصدير مايبقوش ٢٧ عمود فاضي."""
    return [field for field in NUMERIC_FIELDS
            if any(abs(row["differences"][field]) > 0.001 for row in rows)]


def _matrix_export(people):
    """ملف Excel بنفس شكل الطباعة: صفّان لكل موظف، والخانات اللي اتغيرت بس."""
    headers = ["م", "رقم الاداء", "الاسم", "التعديل"] + list(AGG_LABELS)
    rows = []
    for index, person in enumerate(people, 1):
        new_line = [index, person["employee_code"], person["name"], "الجديد"]
        old_line = ["", "", "", "القديم"]
        for field in NUMERIC_FIELDS:
            changed = abs(person["new"][field] - person["old"][field]) > 0.001
            new_line.append(_fmt_num(person["new"][field]) if changed else "")
            old_line.append(_fmt_num(person["old"][field]) if changed else "")
        rows.append(new_line)
        rows.append(old_line)
    return headers, rows


def _live_export_rows(saved):
    """صفوف التصدير — نفس شكل الطباعة (صفّان لكل موظف)."""
    return _matrix_export(_matrix_rows(saved["rows"]))


@bp.route("/differences/live")
def live_view():
    token = (request.args.get("token") or "").strip()
    saved = LIVE_RESULTS.get(token)
    if not saved:
        flash("نتيجة المقارنة خلصت (بيفضل محفوظ ساعة). اعمل المقارنة تاني.", "error")
        return redirect(url_for("differences.compare_aggregates"))
    show_all = request.args.get("all") == "1"
    rows = saved["rows"] if show_all else _live_diff_rows(saved)
    totals = dict(saved["totals"])
    totals["shown"] = len(rows)
    return render_template("differences_compare.html", rows=rows, batches=[],
                           old_batch="", new_batch="", totals=totals,
                           fields=NUMERIC_FIELDS, live=True, live_token=token,
                           show_all=show_all, old_name=saved["old_name"],
                           new_name=saved["new_name"], errors_only=not show_all)


@bp.route("/differences/live/print")
def live_print():
    token = (request.args.get("token") or "").strip()
    saved = LIVE_RESULTS.get(token)
    if not saved:
        flash("نتيجة المقارنة خلصت (بيفضل محفوظ ساعة). اعمل المقارنة تاني.", "error")
        return redirect(url_for("differences.compare_aggregates"))
    people = _matrix_rows(saved["rows"])
    return render_template("aggregate_diff_print.html", people=people,
                           fields=list(zip(NUMERIC_FIELDS, AGG_LABELS)),
                           title="فرق التجميعي",
                           subtitle="%s (قديم) ← %s (جديد) · %d موظف عليهم فرق — الفروق بس"
                                    % (saved["old_name"], saved["new_name"], len(people)),
                           exports=[{"label": "Excel",
                                     "url": url_for("differences.live_export", fmt="xlsx",
                                                    token=token)},
                                    {"label": "PDF",
                                     "url": url_for("differences.live_export", fmt="pdf",
                                                    token=token)}],
                           back_url=url_for("differences.live_view", token=token))
    rows = _live_diff_rows(saved)
    return render_template("differences_live_print.html", rows=rows,
                           fields=_live_fields(rows),
                           old_name=saved["old_name"], new_name=saved["new_name"],
                           totals=saved["totals"])


@bp.route("/differences/live.<fmt>")
def live_export(fmt):
    token = (request.args.get("token") or "").strip()
    saved = LIVE_RESULTS.get(token)
    if not saved:
        flash("نتيجة المقارنة خلصت (بيفضل محفوظ ساعة). اعمل المقارنة تاني.", "error")
        return redirect(url_for("differences.compare_aggregates"))
    headers, rows = _live_export_rows(saved)
    title = "فرق التجميعي — %s مقابل %s" % (saved["old_name"], saved["new_name"])
    subtitle = ("صفّان لكل موظف عليهم فرق (%d موظف) — مقارنة مباشرة، الملفان مش متخزنين."
                % len(_matrix_rows(saved["rows"])))
    if fmt == "xlsx":
        buf = xlsx_bytes(title, headers, rows, sheet_name="فرق التجميعي", subtitle=subtitle)
        return send_file(buf, as_attachment=True, download_name="فرق-التجميعي.xlsx",
                         mimetype="application/vnd.openxmlformats-officedocument"
                                  ".spreadsheetml.sheet")
    if fmt == "pdf":
        buf = pdf_bytes(title, headers, rows, subtitle=subtitle, arabic_digits=True)
        return send_file(buf, as_attachment=True, download_name="فرق-التجميعي.pdf",
                         mimetype="application/pdf")
    abort(404)


@bp.route("/differences/compare")
def compare_aggregates():
    """«طباعه الفرق التجميعي»: دفعتان مستوردتان، صف قديم وصف جديد لكل موظف، والفرق."""
    old_batch = (request.args.get("old") or "").strip()
    new_batch = (request.args.get("new") or "").strip()
    conn = _connect()
    batches = conn.execute(
        "SELECT r.batch_id, COUNT(*) c, MAX(r.created_at) t, MAX(COALESCE(b.name,'')) name"
        " FROM new_system_rows r LEFT JOIN new_system_batches b ON b.batch_id = r.batch_id"
        " GROUP BY r.batch_id ORDER BY t DESC").fetchall()
    rows = []
    totals = {"employees": 0, "changed": 0, "fields": 0, "shown": 0}
    if old_batch and new_batch:
        rows = _compare_batches(conn, old_batch, new_batch)
        totals["employees"] = len({row["employee_code"] for row in rows})
        totals["changed"] = len({row["employee_code"] for row in rows
                                 if any(abs(v) > 0.001 for v in row["differences"].values())})
        totals["fields"] = len(NUMERIC_FIELDS)
        # «اللي عنده مشكلة بس» (طلب المستخدم ٢٠/١٢): الافتراضي المتغيّرين، والكل بـ?all=1
        if request.args.get("all") != "1":
            rows = [row for row in rows
                    if any(abs(v) > 0.001 for v in row["differences"].values())]
        totals["shown"] = len(rows)
    conn.close()
    fmt = (request.args.get("fmt") or "").strip()
    if fmt in ("xlsx", "pdf") and rows:
        # نفس شكل الطباعة (صفّان لكل موظف) — الملف والورقة بيقولوا نفس الحكاية
        export_conn = _connect()
        try:
            people = _matrix_rows(_compare_batches(export_conn, old_batch, new_batch))
        finally:
            export_conn.close()
        headers, data = _matrix_export(people)
        subtitle = ("الفرق بين دفعتين — قديم %s ← جديد %s · %d موظف عليهم فرق"
                    % (old_batch, new_batch, len(people)))
        if fmt == "pdf":
            buf = pdf_bytes("طباعه الفرق التجميعي", headers, data, subtitle=subtitle,
                            arabic_digits=True)
            return send_file(buf, mimetype="application/pdf", as_attachment=True,
                             download_name="aggregate-diff.pdf")
        buf = xlsx_bytes("طباعه الفرق التجميعي", headers, data, sheet_name="فرق التجميعي",
                         subtitle=subtitle)
        return send_file(buf,
                         mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                         as_attachment=True, download_name="aggregate-diff.xlsx")
    return render_template("differences_compare.html", rows=rows, batches=batches,
                           old_batch=old_batch, new_batch=new_batch, totals=totals,
                           fields=NUMERIC_FIELDS,
                           errors_only=request.args.get("all") != "1")


def _compare_batches(conn, old_batch, new_batch):
    """صفّان لكل موظف: قديم ثم جديد، مع فرق كل عمود رقمي."""
    def load(batch):
        out = {}
        for row in conn.execute("SELECT * FROM new_system_rows WHERE batch_id=?",
                                (batch,)):
            out[str(row["employee_code"]).strip()] = dict(row)
        return out

    return _compare_maps(load(old_batch), load(new_batch))


def _compare_maps(old, new):
    """نفس المقارنة بس على قاموسين في الذاكرة (مفيش قاعدة بيانات).

    مفاتيح القاموس = رقم الأداء، والقيمة = صف فيه الأعمدة الرقمية.
    """
    codes = sorted(set(old) | set(new))
    rows = []
    for code in codes:
        old_row = old.get(code, {})
        new_row = new.get(code, {})
        name = new_row.get("name") or old_row.get("name") or ""
        differences = {}
        for field in NUMERIC_FIELDS:
            old_value = float(old_row.get(field) or 0)
            new_value = float(new_row.get(field) or 0)
            differences[field] = new_value - old_value
        base = {"employee_code": code, "name": name, "differences": differences,
                "old_values": {field: float(old_row.get(field) or 0) for field in NUMERIC_FIELDS},
                "new_values": {field: float(new_row.get(field) or 0) for field in NUMERIC_FIELDS}}
        for side, values in (("قديم", base["old_values"]), ("جديد", base["new_values"])):
            item = dict(base)
            item.update({"side": side, "values": values})
            rows.append(item)
    return rows


# عناوين أعمدة تقرير الأكسس «فرق التجميعي» بنفس ترتيب NUMERIC_FIELDS
AGG_LABELS = ("اعتيادي", "عارضة", "مرضي", "بدل راحة", "بدل عطلة", "اصابة عمل",
              "الاجر الاضافي", "ساعات بعد 45 ساعة مرجحة", "بدل الوجبات",
              "الاستدعاء للقوات المسلحة", "مأمورية فئة 1", "مأمورية فئة 2",
              "مأمورية فئة 3", "خصم بدل الانتقال", "بدل المشروبات", "تصاريح",
              "ساعات الرضاعه", "انصراف مبكرا لظروف خاصة", "غياب بدون اذن",
              "ساعات انصراف بدون اذن", "عدد مرات انصراف بدون اذن",
              "ساعات تأخير بدون اذن", "عدد مرات تأخير بدون اذن",
              "جزاءات غياب بدون اذن", "جزاءات انصراف بدون اذن",
              "جزاءات تأخير بدون اذن", "الاجمالي", "مرضي غير معتمد")


AR_DIGITS = "٠١٢٣٤٥٦٧٨٩"


def _ar(text):
    """أرقام عربية-هندية — الطباعة عندنا بتبقى زي تقرير الأكسس (قرار ٢١/١٢)."""
    return "".join(AR_DIGITS[int(ch)] if ch.isdigit() and ch.isascii() else ch
                   for ch in str(text))


def _fmt_num(value):
    """رقم بشكل تقرير الأكسس: من غير أصفار زيادة (١٢ مش ١٢.٠٠)."""
    try:
        number = float(value)
    except (TypeError, ValueError):
        return ""
    if abs(number - round(number)) < 0.0005:
        return "%d" % round(number)
    return ("%.3f" % number).rstrip("0").rstrip(".")


def _matrix_rows(rows):
    """صفّان لكل موظف (جديد وقديم) زي تقرير الأكسس — الموظف اللي مفيش فرق ما بيظهرش."""
    people = {}
    for row in rows:
        code = str(row["employee_code"]).strip()
        item = people.setdefault(code, {"employee_code": code, "name": row["name"],
                                        "old": row["old_values"], "new": row["new_values"]})
        if not item["name"]:
            item["name"] = row["name"]
    out = []
    for code in sorted(people):
        item = people[code]
        if not any(abs(item["new"][f] - item["old"][f]) > 0.001 for f in NUMERIC_FIELDS):
            continue
        item["new_text"] = {field: _ar(_fmt_num(item["new"][field])) for field in NUMERIC_FIELDS}
        item["old_text"] = {field: _ar(_fmt_num(item["old"][field])) for field in NUMERIC_FIELDS}
        out.append(item)
    return out


@bp.route("/differences/compare/print")
def compare_print():
    """نسخة طباعة من مقارنة التجميعي بين نسختين محفوظتين — الفروق بس.

    نفس شكل الطباعة في المقارنات المباشرة: عنوان، ملخص، جدول، والمنيو مخفي في الطباعة.
    """
    old_batch = (request.args.get("old") or "").strip()
    new_batch = (request.args.get("new") or "").strip()
    if not (old_batch and new_batch):
        flash("اختار النسختين الأول", "error")
        return redirect(url_for("differences.compare_aggregates"))
    conn = _connect()
    batches = conn.execute("SELECT r.batch_id, MAX(COALESCE(b.name,'')) name"
                           " FROM new_system_rows r LEFT JOIN new_system_batches b"
                           " ON b.batch_id = r.batch_id GROUP BY r.batch_id").fetchall()
    names = {row["batch_id"]: row["name"] for row in batches}
    rows = _compare_batches(conn, old_batch, new_batch)
    conn.close()
    people = _matrix_rows(rows)
    return render_template("aggregate_diff_print.html", people=people,
                           fields=list(zip(NUMERIC_FIELDS, AGG_LABELS)),
                           title="فرق التجميعي",
                           subtitle="%s ← %s · %d موظف عليهم فرق — الفروق بس"
                                    % (names.get(old_batch, old_batch),
                                       names.get(new_batch, new_batch), len(people)),
                           exports=[{"label": "Excel",
                                     "url": url_for("differences.compare_aggregates",
                                                    old=old_batch, new=new_batch, fmt="xlsx")},
                                    {"label": "PDF",
                                     "url": url_for("differences.compare_aggregates",
                                                    old=old_batch, new=new_batch, fmt="pdf")}],
                           back_url=url_for("differences.compare_aggregates", old=old_batch,
                                            new=new_batch))


@bp.route("/differences.<fmt>")
def export(fmt):
    conn = _connect()
    batch_id = request.args.get("batch")
    new_batch = request.args.get("new_batch")
    rows = build(conn, batch_id, new_batch) if (batch_id and new_batch) else []
    conn.close()
    # نفس فلتر الشاشة: لو «اللي فيه فروق بس» مفعّل، التصدير يطلع المفلتر بس
    if request.args.get("all") != "1":
        rows = [row for row in rows if row["error_fields"]]
    headers = [label for _k, label in COLUMNS] + [label for _k, label in DETAIL_COLUMNS]
    import textnorm
    numeric = {"regular", "casual", "sick", "rest", "holiday", "injury", "overtime",
               "hours_after_45", "meals", "categories", "transport", "drinks", "permits",
               "minutes_diff", "hours", "absence", "checkout_hours", "checkout_count",
               "late_hours", "late_count", "absence_penalty", "checkout_penalty",
               "late_penalty", "total_penalty", "unapproved_sick"}
    data = []
    for row in rows:
        line = []
        for key, _label in list(COLUMNS) + list(DETAIL_COLUMNS):
            value = row.get(key)
            if value is None:
                line.append("")
            elif key in numeric:
                # الصحيح من غير «.0» والكسر بكسره — نفس اللي في الشاشة
                line.append(textnorm.number(value, arabic=False))
            else:
                line.append(value)
        data.append(line)
    title = "تقرير الفروق — البيان اليومي مقابل الملف التجميعي"
    subtitle = "عدد السجلات: %d" % len(rows) + (
        " (اللي فيه فروق بس)" if request.args.get("all") != "1" else "")
    if fmt == "pdf":
        return send_file(pdf_bytes(title, headers, data, subtitle=subtitle),
                         mimetype="application/pdf", as_attachment=True,
                         download_name="differences.pdf")
    return send_file(xlsx_bytes(title, headers, data, sheet_name="الفروق"),
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     as_attachment=True, download_name="differences.xlsx")
