"""شاشات إدخال السركي: مستند سركي (تاريخ + مكان) وقائمة الموظفين المكلفين به.

مبني على بنية الملف الأصلي:
- `tpl_sarky_new`  → مستند السركي (id_sarky, date_sarky, address)  = جدول sarky_docs
- `tpl_inter_sarky` → تكليف موظف بمستند (id_adaa, name_emp, nots, answr, dateanswer, nom)
                      = جدول sarky_entries
- `tpl_sarky`      → قائمة أماكن السركي (adres_sarky)              = جدول sarky_addresses

الأعمدة والفلاتر مأخوذة من الاستعلامات: qur_serch_new_sarky، qur_new_sarky،
qur_tpl_sarky_new_alldate. التخطيط جديد وليس نسخة من تخطيط Access.
"""
from datetime import date

from flask import (Blueprint, current_app, flash, redirect, render_template, request,
                   send_file, session, url_for)

import db
import textnorm
import imports_guard
from views_entry import find_employees, normalize_code
import sarky_print
from reports import pdf_bytes, xlsx_bytes

bp = Blueprint("roster", __name__)

COLUMNS = [
    ("sarky_no", "رقم السركي"), ("employee_code", "رقم الأداء"), ("employee_name", "الاسم"),
    ("region", "المنطقة"), ("job_title", "الوظيفة"), ("note", "ملاحظات"),
    ("answer", "الرد"), ("answer_date", "تاريخ الرد"),
]

# ترتيب الطباعة/التصدير: المنطقة بعد الوظيفية مباشرة، ومن غير الرد وتاريخ الرد
PRINT_ORDER = [("sarky_no", "رقم السركي"), ("employee_code", "رقم الأداء"),
               ("employee_name", "الاسم"), ("job_title", "الوظيفة"),
               ("region", "المنطقة"), ("note", "ملاحظات")]
PRINT_WIDTHS = {"sarky_no": 0.12, "employee_code": 0.14, "employee_name": 0.24,
                "job_title": 0.22, "region": 0.14, "note": 0.28}

# أعمدة الطباعة والتصدير: من غير الرد وتاريخ الرد (طلب المستخدم) — الشاشة بتفضل زي ما هي
PRINT_COLUMNS = PRINT_ORDER

ANSWERS = ["لم يتم الرد", "تم الرد", "تنفيذ", "اعتذار"]


def _answers(conn):
    """نفس قيم الرد الحقيقية المستخدمة في شاشة الإدخال والقوائم."""
    from views_entry import answer_choices
    values = answer_choices(conn)
    return values or ANSWERS


def _connect():
    return db.connect(current_app.config["DB_PATH"])


def _doc_rows(conn, doc_id):
    """صفوف التكليف + المنطقة والوظيفية من ملف الموظفين + رقم السركي من المستند.

    رقم السركي في Access على المستند نفسه (tpl_sarky_new.id_sarky)، وكل تكليف
    بياخده من مستنده — فمش عمود مستقل في صف التكليف.
    """
    return conn.execute(
        "SELECT e.*, emp.region, emp.job_title, d.sarky_no FROM sarky_entries e"
        " JOIN sarky_docs d ON d.id = e.doc_id"
        " LEFT JOIN employees emp ON emp.code = e.employee_code"
        " WHERE e.doc_id=? ORDER BY e.nom, e.id", (doc_id,)).fetchall()


@bp.route("/roster")
def index():
    conn = _connect()
    docs = conn.execute(
        "SELECT d.*,"
        " (SELECT COUNT(*) FROM sarky_entries e WHERE e.doc_id=d.id) AS total,"
        # «تم الرد» = أي رد غير «لم يتم الرد»: قيم الرد الحقيقية في ملفه تنفيذ/تم التنفيذ/اعتذار،
        # فمقارنة النص بـ«تم الرد» حرفيًا كانت بتطلع صفر على بياناته.
        " (SELECT COUNT(*) FROM sarky_entries e WHERE e.doc_id=d.id"
        "  AND TRIM(COALESCE(e.answer,'')) NOT IN ('', 'لم يتم الرد')) AS answered"
        " FROM sarky_docs d ORDER BY d.doc_date DESC, d.id DESC").fetchall()
    addresses = [r["name"] for r in conn.execute("SELECT name FROM sarky_addresses ORDER BY name")]
    dates = sarky_print.dispatch_dates(conn)
    no_date = sarky_print.missing_dates(conn)
    import sarky_numbers
    next_no = sarky_numbers.next_number(conn)
    conn.close()
    return render_template("roster.html", docs=docs, addresses=addresses,
                           dates=dates, no_date=no_date, next_no=next_no)


@bp.route("/roster/new", methods=["POST"])
def new_doc():
    conn = _connect()
    import textnorm
    typed_date = (request.form.get("doc_date") or "").strip()
    # التاريخ بيتخزن يوم واحد بصيغة YYYY-MM-DD، مكتوب بالإيد dd/mm/yyyy أو أي شكل
    doc_date = textnorm.date_only(typed_date) or date.today().isoformat()
    address = (request.form.get("address") or "").strip()
    note = (request.form.get("note") or "").strip()
    sarky_no = _clean_no(request.form.get("sarky_no"))
    if not address:
        flash("مكان السركي مطلوب", "error")
        conn.close()
        return redirect(url_for("roster.index"))
    import sarky_numbers
    try:
        doc_id, sarky_no = sarky_numbers.insert_document(
            conn, doc_date, address, note, wanted=sarky_no, created_at=db.now())
    except ValueError as error:
        conn.close()
        flash(str(error), "error")
        return redirect(url_for("roster.index"))
    db.audit(conn, session["user"]["username"], "create", "sarky_docs", doc_id,
             "%s — رقم %s" % (address, sarky_no))
    conn.commit()
    conn.close()
    return redirect(url_for("roster.detail", doc_id=doc_id))


@bp.route("/roster/<int:doc_id>")
def detail(doc_id):
    conn = _connect()
    doc = conn.execute("SELECT * FROM sarky_docs WHERE id=?", (doc_id,)).fetchone()
    if not doc:
        conn.close()
        flash("مستند السركي غير موجود", "error")
        return redirect(url_for("roster.index"))
    rows = _doc_rows(conn, doc_id)
    employees = conn.execute("SELECT code, name FROM employees ORDER BY code").fetchall()
    answers = _answers(conn)
    conn.close()
    return render_template("roster_detail.html", doc=doc, rows=rows, columns=COLUMNS,
                           employees=employees, answers=answers)


@bp.route("/roster/<int:doc_id>/add", methods=["POST"])
def add_entry(doc_id):
    conn = _connect()
    code = (request.form.get("employee_code") or "").strip()
    name = (request.form.get("employee_name") or "").strip()
    note = (request.form.get("note") or "").strip()
    if not code:
        flash("رقم الأداء مطلوب", "error")
        conn.close()
        return redirect(url_for("roster.detail", doc_id=doc_id))
    emp = conn.execute("SELECT name FROM employees WHERE code=?", (code,)).fetchone()
    name = name or (emp["name"] if emp else "")
    if not name:
        flash("الاسم مطلوب لو الموظف غير مسجل", "error")
        conn.close()
        return redirect(url_for("roster.detail", doc_id=doc_id))
    # الموظف يقدر يتكرر في نفس المستند: كل صف تكليف مستقل بموضوعه وردّه.
    nom = conn.execute("SELECT COALESCE(MAX(nom),0)+1 n FROM sarky_entries WHERE doc_id=?",
                       (doc_id,)).fetchone()["n"]
    conn.execute("INSERT INTO sarky_entries(doc_id, employee_code, employee_name, note, answer,"
                 " nom, created_at) VALUES(?,?,?,?,?,?,?)",
                 (doc_id, code, name, note, "لم يتم الرد", nom, db.now()))
    db.audit(conn, session["user"]["username"], "create", "sarky_entries", doc_id, code)
    conn.commit()
    conn.close()
    return redirect(url_for("roster.detail", doc_id=doc_id))


@bp.route("/roster/<int:doc_id>/answer-all", methods=["POST"])
def answer_all(doc_id):
    """«تم التنفيذ» على كل تكليفات المستند اللي لسه ما اتردّتش."""
    conn = _connect()
    doc = conn.execute("SELECT * FROM sarky_docs WHERE id=?", (doc_id,)).fetchone()
    if not doc:
        conn.close()
        flash("مستند السركي غير موجود", "error")
        return redirect(url_for("roster.index"))
    unanswered = "TRIM(COALESCE(answer,'')) IN ('', 'لم يتم الرد')"
    before = conn.execute("SELECT COUNT(*) c FROM sarky_entries WHERE doc_id=? AND " + unanswered,
                          (doc_id,)).fetchone()["c"]
    today = db.today_cairo()
    cur = conn.execute(
        "UPDATE sarky_entries SET answer='تم الرد',"
        " answer_date=CASE WHEN TRIM(COALESCE(answer_date,''))='' THEN ? ELSE answer_date END"
        " WHERE doc_id=?", (today, doc_id))
    stamped = cur.rowcount
    after = conn.execute("SELECT COUNT(*) c FROM sarky_entries WHERE doc_id=? AND " + unanswered,
                         (doc_id,)).fetchone()["c"]
    db.audit(conn, session["user"]["username"], "update", "sarky_entries", doc_id,
             "answer-all %d" % stamped)
    conn.commit()
    conn.close()
    flash("تم التنفيذ على تكليفات السركي: %d صف اتختم بتاريخ %s — كان فاضل %d، بقى %d"
          % (stamped, today, before, after), "ok")
    return redirect(url_for("roster.detail", doc_id=doc_id))


@bp.route("/roster/<int:doc_id>/answer/<int:entry_id>", methods=["POST"])
def set_answer(doc_id, entry_id):
    conn = _connect()
    answer = (request.form.get("answer") or "").strip()
    import textnorm
    answer_date = textnorm.date_only((request.form.get("answer_date") or "").strip())
    if answer and not answer_date:
        answer_date = db.today_cairo()      # التاريخ المخزَّن ما بيتحسبش تاني
    conn.execute("UPDATE sarky_entries SET answer=?, answer_date=? WHERE id=? AND doc_id=?",
                 (answer, answer_date, entry_id, doc_id))
    db.audit(conn, session["user"]["username"], "update", "sarky_entries", entry_id, answer)
    conn.commit()
    conn.close()
    return redirect(url_for("roster.detail", doc_id=doc_id))


@bp.route("/roster/<int:doc_id>/delete/<int:entry_id>", methods=["POST"])
def delete_entry(doc_id, entry_id):
    conn = _connect()
    import trash
    trash.soft_delete(conn, "sarky_entries", entry_id, session["user"]["username"])
    db.audit(conn, session["user"]["username"], "delete", "sarky_entries", entry_id, "")
    conn.commit()
    conn.close()
    return redirect(url_for("roster.detail", doc_id=doc_id))


@bp.route("/roster/<int:doc_id>/import", methods=["POST"])
@imports_guard.import_guard
def import_entries(doc_id):
    """استيراد تكليفات من Excel: رقم_اداء، ملاحظات (والاسم اختياري)."""
    from openpyxl import load_workbook
    upload = request.files.get("file")
    if not upload or not upload.filename:
        flash("اختر ملف Excel", "error")
        return redirect(url_for("roster.detail", doc_id=doc_id))
    wb = load_workbook(upload, data_only=True)
    ws = wb.active
    header = [str(c.value).strip() if c.value is not None else "" for c in ws[1]]
    aliases = {"رقم_اداء": "code", "رقم الأداء": "code", "رقم اداء": "code", "IDD": "code",
               "الاسم": "name", "الاســــــــــم": "name", "neme_emp": "name",
               "ملاحظات": "note", "nots": "note", "الرد": "answer", "answr": "answer"}
    columns = [aliases.get(h) for h in header]
    if "code" not in columns:
        flash("الملف لازم يحتوي عمود رقم_اداء", "error")
        return redirect(url_for("roster.detail", doc_id=doc_id))
    conn = _connect()
    added = skipped = 0
    unresolved = []
    nom = conn.execute("SELECT COALESCE(MAX(nom),0) n FROM sarky_entries WHERE doc_id=?",
                       (doc_id,)).fetchone()["n"]
    for values in ws.iter_rows(min_row=2, values_only=True):
        record = {}
        for value, column in zip(values, columns):
            if column:
                record[column] = "" if value is None else str(value).strip()
        code = normalize_code(record.get("code"))
        if not code:
            continue
        # نفس الموظف ممكن يتكرر في نفس المستند: كل صف تكليف مستقل، فمفيش منع تكرار هنا.
        # نفس دالة البحث اللي شاشة الإدخال بتستخدمها
        matches = find_employees(conn, code)
        if len(matches) > 1:
            unresolved.append("%s (أكتر من موظف)" % code)
            skipped += 1
            continue
        employee = matches[0] if matches else None
        name = record.get("name") or (employee["name"] if employee else "")
        if not name:
            unresolved.append("%s (مش في ملف الموظفين)" % code)
            skipped += 1
            continue
        code = (employee["code"] if employee else code)
        nom += 1
        conn.execute("INSERT INTO sarky_entries(doc_id, employee_code, employee_name, note,"
                     " answer, nom, created_at) VALUES(?,?,?,?,?,?,?)",
                     (doc_id, code, name, record.get("note", ""),
                      record.get("answer") or "لم يتم الرد", nom, db.now()))
        added += 1
    db.audit(conn, session["user"]["username"], "import", "sarky_entries", doc_id,
             "added=%d skipped=%d" % (added, skipped))
    conn.commit()
    conn.close()
    message = "تم إضافة %d ومُهدَر %d" % (added, skipped)
    if unresolved:
        message += " — أرقام ما اتحلتش: " + "، ".join(unresolved[:15])
        if len(unresolved) > 15:
            message += " و%d غيرهم" % (len(unresolved) - 15)
    flash(message, "ok" if added else "error")
    return redirect(url_for("roster.detail", doc_id=doc_id))


@bp.route("/roster/<int:doc_id>.<fmt>")
def export(doc_id, fmt):
    conn = _connect()
    doc = conn.execute("SELECT * FROM sarky_docs WHERE id=?", (doc_id,)).fetchone()
    if not doc:
        conn.close()
        return redirect(url_for("roster.index"))
    rows = [dict(r) for r in _doc_rows(conn, doc_id)]
    if fmt == "pdf":
        # نفس ورقة السركي اللي بيطبعها من Access (نموذج المستخدم 19 ديسمبر)
        buf = sarky_print.documents_pdf(conn, [doc])
        db.audit(conn, session["user"]["username"], "export", "sarky_docs", doc_id,
                 "print doc=%s" % (doc["sarky_no"] or ""))
        conn.commit()
        conn.close()
        return send_file(buf, mimetype="application/pdf", as_attachment=True,
                         download_name="sarky-%d.pdf" % doc_id)
    conn.close()
    headers = [label for _key, label in PRINT_COLUMNS]
    data = [[row.get(k, "") if row.get(k) is not None else "" for k, _l in PRINT_COLUMNS]
            for row in rows]
    title = "سركي %s%s — %s" % ("رقم %s · " % doc["sarky_no"] if doc["sarky_no"] else "",
                                doc["doc_date"] or "", doc["address"] or "")
    subtitle = "عدد الموظفين: %d — تخطيط جديد وليس نسخة من تخطيط Access" % len(rows)
    shares = [PRINT_WIDTHS.get(key, 1.0 / len(PRINT_COLUMNS)) for key, _l in PRINT_COLUMNS]
    return send_file(xlsx_bytes(title, headers, data, sheet_name="السركي"),
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     as_attachment=True, download_name="sarky-%d.xlsx" % doc_id)


def _clean_no(value):
    """رقم السركي في Access رقم صحيح (id_sarky)؛ بنخزنه نص من غير كسور أو مسافات."""
    text = ("" if value is None else str(value)).strip()
    if not text:
        return ""
    if text.endswith(".0") and text[:-2].isdigit():
        text = text[:-2]
    return text


@bp.route("/roster/<int:doc_id>/edit", methods=["POST"])
def edit_doc(doc_id):
    """تعديل بيانات المستند — ورقم السركي نفسه مفتاح الاستيراد، فما يتكررش."""
    conn = _connect()
    doc = conn.execute("SELECT * FROM sarky_docs WHERE id=?", (doc_id,)).fetchone()
    if not doc:
        conn.close()
        flash("مستند السركي غير موجود", "error")
        return redirect(url_for("roster.index"))
    sarky_no = _clean_no(request.form.get("sarky_no"))
    if sarky_no and conn.execute("SELECT 1 FROM sarky_docs WHERE sarky_no=? AND id<>?",
                                 (sarky_no, doc_id)).fetchone():
        flash("رقم السركي %s مستخدم بالفعل في مستند تاني" % sarky_no, "error")
        conn.close()
        return redirect(url_for("roster.detail", doc_id=doc_id))
    import textnorm
    typed_doc_date = (request.form.get("doc_date") or "").strip()
    conn.execute("UPDATE sarky_docs SET sarky_no=?, doc_date=?, address=?, note=? WHERE id=?",
                 (sarky_no,
                  textnorm.date_only(typed_doc_date) or doc["doc_date"],
                  (request.form.get("address") or "").strip() or doc["address"],
                  (request.form.get("note") or "").strip(), doc_id))
    db.audit(conn, session["user"]["username"], "update", "sarky_docs", doc_id, sarky_no)
    conn.commit()
    conn.close()
    flash("تم حفظ بيانات المستند", "ok")
    return redirect(url_for("roster.detail", doc_id=doc_id))


DOC_ALIASES = {
    "رقم السركي": "no", "رقم_السركي": "no", "id_sarky": "no", "id sarky": "no",
    "السركي": "no", "no": "no",
    "تاريخ السركي": "date", "تاريخ_السركي": "date", "date_sarky": "date", "التاريخ": "date",
    "المكان": "address", "مكان السركي": "address", "address": "address",
    "adres_sarky": "address", "البيان": "address",
    "ملاحظات": "note", "nots": "note", "note": "note",
}
ENTRY_ALIASES = {
    "رقم السركي": "no", "رقم_السركي": "no", "id_sarky": "no", "id sarky": "no",
    "رقم_اداء": "code", "رقم الأداء": "code", "رقم الاداء": "code", "id_adaa": "code",
    "الاسم": "name", "الاســــــــــم": "name", "name_emp": "name",
    "ملاحظات": "note", "nots": "note", "الرد": "answer", "answr": "answer",
    "تاريخ الرد": "answer_date", "dateanswer": "answer_date",
    "العدد": "nom", "nom": "nom",
}


def _read_table(upload):
    """يقرأ ملف Excel أو CSV ويرجّع (صفوف كقواميس، عدد الصفوف)."""
    import csv
    import io as _io
    from openpyxl import load_workbook
    name = (upload.filename or "").lower()
    if name.endswith(".csv"):
        raw = upload.read()
        for encoding in ("utf-8-sig", "cp1256", "latin-1"):
            try:
                text = raw.decode(encoding)
                break
            except UnicodeDecodeError:
                continue
        else:
            return [], 0
        reader = list(csv.reader(_io.StringIO(text)))
        if not reader:
            return [], 0
        header = [cell.strip() for cell in reader[0]]
        rows = [dict(zip(header, values)) for values in reader[1:]]
        return rows, len(rows)
    workbook = load_workbook(upload, data_only=True)
    sheet = workbook.active
    header = [str(cell.value).strip() if cell.value is not None else "" for cell in sheet[1]]
    rows = []
    for values in sheet.iter_rows(min_row=2, values_only=True):
        record = {}
        for name_, value in zip(header, values):
            if name_:
                record[name_] = textnorm.safe_text(value)
        rows.append(record)
    return rows, len(rows)


def _pick(record, aliases):
    out = {}
    for key, value in record.items():
        field = aliases.get(str(key).strip())
        if field and (field not in out or out[field] in ("", None)):
            out[field] = value
    return out


def import_access(conn, docs_rows, entries_rows):
    """استيراد مستندات السركي وتكليفاتها من تصديرات Access، ومفتاحه رقم السركي.

    - المستند: مفتاحه رقم السركي. موجود → يتحدّث (التاريخ/المكان/الملاحظة)،
      مش موجود → يتضاف. وما بيتحذفش أي مستند.
    - التكليف: مفتاحه (رقم السركي + رقم الأداء). موجود → يتحدّث (الرد/تاريخ الرد/
      الملاحظات/العدد)، مش موجود → يتضاف.
    - الصفوف المتخطاة بتترجع بسببها.
    """
    counts = {"docs_added": 0, "docs_existing": 0, "entries_added": 0, "entries_existing": 0}
    skipped = []
    copies = {}      # كام نسخة من نفس التكليف ظهرت في الملف لحد دلوقتي
    seen = {}
    doc_ids = {}
    for index, record in enumerate(docs_rows, start=2):
        try:
            row = _pick(record, DOC_ALIASES)
        except Exception as error:                      # noqa: BLE001
            skipped.append({"row": index, "sarky_no": "—", "what": "مستند",
                            "reason": "صف غير مقروء: %s" % error})
            continue
        number = _clean_no(row.get("no"))
        if not number:
            skipped.append({"row": index, "sarky_no": "—", "what": "مستند",
                            "reason": "رقم السركي فاضي"})
            continue
        date_value = str(row.get("date") or "").strip()
        address = str(row.get("address") or "").strip()
        note = str(row.get("note") or "").strip()
        if number in seen:
            skipped.append({"row": index, "sarky_no": number, "what": "مستند",
                            "reason": "رقم السركي مكرر في الملف (شوف صف %d)" % seen[number]})
            continue
        seen[number] = index
        found = conn.execute("SELECT id FROM sarky_docs WHERE sarky_no=?", (number,)).fetchone()
        if found:
            # موجود بالفعل: ما بنلمسوش. الاستيراد بيضيف الناقص بس.
            doc_ids[number] = found["id"]
            counts["docs_existing"] += 1
        else:
            cur = conn.execute("INSERT INTO sarky_docs(sarky_no, doc_date, address, note,"
                               " created_at) VALUES(?,?,?,?,?)",
                               (number, date_value or None, address or None, note, db.now()))
            doc_ids[number] = cur.lastrowid
            counts["docs_added"] += 1
    for index, record in enumerate(entries_rows, start=2):
        row = _pick(record, ENTRY_ALIASES)
        number = _clean_no(row.get("no"))
        code = normalize_code(row.get("code"))
        if not number:
            skipped.append({"row": index, "sarky_no": "—", "what": "تكليف",
                            "reason": "رقم السركي فاضي"})
            continue
        if not code:
            skipped.append({"row": index, "sarky_no": number, "what": "تكليف",
                            "reason": "رقم الأداء فاضي"})
            continue
        doc_id = doc_ids.get(number)
        if not doc_id:
            found = conn.execute("SELECT id FROM sarky_docs WHERE sarky_no=?",
                                 (number,)).fetchone()
            doc_id = found["id"] if found else None
        if not doc_id:
            skipped.append({"row": index, "sarky_no": number, "what": "تكليف",
                            "reason": "رقم سركي مش موجود في المستندات"})
            continue
        matches = find_employees(conn, code)
        if len(matches) > 1:
            skipped.append({"row": index, "sarky_no": number, "what": "تكليف",
                            "reason": "رقم الأداء %s بيطابق أكتر من موظف" % code})
            continue
        employee = matches[0] if matches else None
        name = str(row.get("name") or "").strip() or (employee["name"] if employee else "")
        if not name:
            skipped.append({"row": index, "sarky_no": number, "what": "تكليف",
                            "reason": "رقم الأداء %s مش في ملف الموظفين والاسم فاضي" % code})
            continue
        code = employee["code"] if employee else code
        answer = str(row.get("answer") or "").strip()
        answer_date = str(row.get("answer_date") or "").strip()
        note = str(row.get("note") or "").strip()
        nom = str(row.get("nom") or "").strip()
        # نفس الموظف ممكن يكون له أكتر من تكليف في نفس المستند، فالمطابقة على المحتوى
        # نفسه (الملاحظة والرد وتاريخ الرد والعدد) مش على رقم الأداء لوحده.
        same_rows = conn.execute(
            "SELECT COUNT(*) c FROM sarky_entries WHERE doc_id=? AND employee_code=?"
            " AND TRIM(COALESCE(note,''))=? AND TRIM(COALESCE(answer,''))=?"
            " AND TRIM(COALESCE(answer_date,''))=? AND COALESCE(nom,-1)=?",
            (doc_id, code, note, answer or "لم يتم الرد", answer_date,
             int(nom) if str(nom).strip().isdigit() else -1)).fetchone()["c"]
        seen_count = copies.get((doc_id, code, note, answer or "لم يتم الرد", answer_date,
                                 int(nom) if str(nom).strip().isdigit() else -1), 0)
        copies[(doc_id, code, note, answer or "لم يتم الرد", answer_date,
                int(nom) if str(nom).strip().isdigit() else -1)] = seen_count + 1
        if same_rows >= seen_count + 1:
            # النسخة دي موجودة فعلًا في القاعدة (إعادة استيراد نفس الملف): ما بنضيفهاش تاني.
            counts["entries_existing"] += 1
        else:
            conn.execute("INSERT INTO sarky_entries(doc_id, employee_code, employee_name, note,"
                         " answer, answer_date, nom, created_at) VALUES(?,?,?,?,?,?,?,?)",
                         (doc_id, code, name, note, answer or "لم يتم الرد", answer_date or None,
                          int(nom) if nom.isdigit() else None, db.now()))
            counts["entries_added"] += 1
    return counts, skipped


@bp.route("/roster/import", methods=["POST"])
@imports_guard.import_guard
def import_access_view():
    """استيراد مستندات السركي + التكليفات (ملفين)، والمفتاح رقم السركي."""
    docs_file = request.files.get("docs")
    entries_file = request.files.get("entries")
    if (not docs_file or not docs_file.filename) and (not entries_file or not entries_file.filename):
        flash("اختر ملف المستندات أو ملف التكليفات", "error")
        return redirect(url_for("roster.index"))
    conn = _connect()
    docs_rows, docs_total = _read_table(docs_file) if docs_file and docs_file.filename else ([], 0)
    entries_rows, entries_total = (_read_table(entries_file)
                                   if entries_file and entries_file.filename else ([], 0))
    counts, skipped = import_access(conn, docs_rows, entries_rows)
    db.audit(conn, session["user"]["username"], "import", "sarky_docs", "",
             "docs +%d (=%d) · entries +%d (=%d) · skipped=%d"
             % (counts["docs_added"], counts["docs_existing"], counts["entries_added"],
                counts["entries_existing"], len(skipped)))
    conn.commit()
    conn.close()
    return render_template("roster_import_result.html", counts=counts, skipped=skipped,
                           docs_total=docs_total, entries_total=entries_total)


@bp.route("/roster/<int:doc_id>/delete", methods=["POST"])
def delete_doc(doc_id):
    """حذف مستند سركي: حذف ناعم للمستند وتكليفاته، ويرجع من «المحذوفات»."""
    if (request.form.get("confirm") or "") != "1":
        flash("حذف المستند محتاج تأكيد", "error")
        return redirect(url_for("roster.detail", doc_id=doc_id))
    conn = _connect()
    doc = conn.execute("SELECT * FROM sarky_docs WHERE id=?", (doc_id,)).fetchone()
    if not doc:
        conn.close()
        flash("مستند السركي غير موجود", "error")
        return redirect(url_for("roster.index"))
    import trash
    count = conn.execute("SELECT COUNT(*) c FROM sarky_entries WHERE doc_id=?",
                         (doc_id,)).fetchone()["c"]
    # حذف واحد للمستند: التكليفات بتتحفظ معاه وتترجع معاه من المحذوفات
    trash_id = trash.soft_delete(conn, "sarky_docs", doc_id, session["user"]["username"],
                                 extra_label=" — رقم %s" % (doc["sarky_no"] or "—"))
    db.audit(conn, session["user"]["username"], "delete", "sarky_docs", doc_id,
             "رقم=%s assignments=%d trash=%s" % (doc["sarky_no"] or "", count, trash_id))
    conn.commit()
    conn.close()
    flash("اتحذف مستند السركي رقم %s ومعاه %d تكليف — بيرجع من «المحذوفات»."
          % (doc["sarky_no"] or "—", count), "ok")
    return redirect(url_for("roster.index"))


@bp.route("/roster/print-by-date.pdf")
def print_by_date():
    """نسخة المستندات بتاريخ إرسال واحد — مستند لكل رقم سركي في صفحته."""
    dispatch = (request.args.get("date") or "").strip()
    import textnorm
    dispatch = textnorm.date_only(dispatch) or dispatch
    conn = _connect()
    if not dispatch:
        conn.close()
        flash("اختر تاريخ الإرسال الأول", "error")
        return redirect(url_for("roster.index"))
    docs = sarky_print.docs_by_date(conn, dispatch)
    if not docs:
        conn.close()
        flash("مفيش سركي بتاريخ إرسال %s" % dispatch, "error")
        return redirect(url_for("roster.index"))
    buf = sarky_print.documents_pdf(conn, docs)
    db.audit(conn, session["user"]["username"], "export", "sarky_docs", "",
             "print-by-date %s docs=%d" % (dispatch, len(docs)))
    conn.commit()
    conn.close()
    return send_file(buf, mimetype="application/pdf", as_attachment=True,
                     download_name="sarky-%s.pdf" % dispatch)


@bp.route("/roster/print-all.pdf")
def print_all():
    """كل تواريخ السركي: كل المستندات في ملف واحد، كل مستند في صفحته."""
    conn = _connect()
    docs = sarky_print.all_docs(conn)
    if not docs:
        conn.close()
        flash("مفيش مستندات سركي", "error")
        return redirect(url_for("roster.index"))
    buf = sarky_print.documents_pdf(conn, docs)
    db.audit(conn, session["user"]["username"], "export", "sarky_docs", "",
             "print-all docs=%d" % len(docs))
    conn.commit()
    conn.close()
    return send_file(buf, mimetype="application/pdf", as_attachment=True,
                     download_name="sarky-all.pdf")


@bp.route("/roster/addresses", methods=["POST"])
def add_address():
    conn = _connect()
    name = (request.form.get("name") or "").strip()
    if name:
        conn.execute("INSERT OR IGNORE INTO sarky_addresses(name) VALUES(?)", (name,))
        conn.commit()
    conn.close()
    return redirect(url_for("roster.index"))
