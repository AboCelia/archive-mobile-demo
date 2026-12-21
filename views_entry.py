"""شاشة إدخال واحدة للقرارات والمعاملات.

طلبه (رسالة 19 ديسمبر): شاشة إدخال واحدة بدل شاشتي القرارات والمعاملات، ورقم الأداء
يجلب الاسم والمنطقة لوحده، والوارد/صادر يبقى قائمة اختيار بدل الكتابة.

ما تستند إليه الشاشة من ملفه نفسه:

- رقم الأداء → الاسم والمنطقة: من جدول الموظفين (`employees.code` → `name`, `region`).
  في ملفه الأصلي 6772 من 6778 معاملة رقمها موجود في جدول الموظفين، و6 أرقام غير موجودة
  (منها رقم «5» المسجّل باسم «تكليفات»)، فالشاشة لا تمنع الحفظ عند عدم وجود الرقم،
  بل تنبّه وتترك الاسم والمنطقة للكتابة اليدوية.
  أرقام الملف مصدَّرة من Access بصيغة `801269.0`، فالمقارنة تُطبَّع (حذف `.0` والمسافات).
- الوارد/صادر: القيم الموجودة فعلًا في `tpl_entry` هي «وارد» (4900 صف) و«صادر» (1762 صف)،
  و116 صفًا قديمًا بلا قيمة. القائمة تُبنى من هذين القيمتين، وتضم أي قيمة أخرى موجودة
  بالفعل في قاعدة بياناته حتى لا يختفي شيء أدخله.
- نوع القرار: 97 نوعًا هي القيم المختلفة الموجودة فعلًا في جدول القرارات بملفه (tpl_decision)،
  محفوظة في جدول `decision_types` بعدد مرات ظهور كل نوع، وتُعرض كما هي بلا ترجمة ولا دمج.
  كل قيمة مخزّنة عنده في جدول القرارات تظهر في القائمة أيضًا حتى لو لم تكن في الملف الأصلي،
  ويمكنه إضافة نوع جديد من الشاشة نفسه فيُضاف للقائمة ويظل ظاهرًا بعدها.
- الحفظ يكتب في نفس الجدولين `transactions` و`decisions` بنفس الأعمدة التي تكتب فيها
  الشاشتان القديمتان، فتبقى القوائم والتصديرات والتقارير كما هي.
"""
from datetime import datetime

import os
import re
import uuid

from flask import (Blueprint, current_app, flash, jsonify, redirect,
                   render_template, request, session, url_for)
from werkzeug.utils import secure_filename

import cases
import db

bp = Blueprint("entry", __name__)

# القيم الموجودة في ملفه الأصلي (tpl_entry.alersaal). تُعرض كما هي بلا ترجمة.
SOURCE_DIRECTIONS = ("وارد", "صادر")

# قيمة اختيار «نوع جديد» في قائمة نوع القرار
NEW_TYPE_VALUE = "__new__"

# الرد: القيم الموجودة في ملفه (tpl_entry.answer)، و«لم يتم الرد» هي حالة الانتظار
# كما هي معرَّفة في عائلات الحالات (cases.py: pending_answer).
ANSWER_PENDING = "لم يتم الرد"
ANSWER_NEW_VALUE = "__other__"

# وحدات المدة كما هي مخزَّنة في ملفه (tpl_entry.interval): d / m / yyyy.
# التسميات عربية للعرض فقط، والمخزَّن يبقى الرمز حتى لا تتغير الحسابات ولا الاستعلامات.
UNIT_CHOICES = (("d", "يوم"), ("m", "شهر"), ("yyyy", "سنة"))

# الحقول التي تُكتب من شاشة الإدخال. «السركي» خارجها بطلب المستخدم (19 ديسمبر):
# العمود يبقى في القاعدة كما هو، والصف الجديد لا يمسّه.
TRANSACTION_FIELDS = ("authority", "department", "from_date", "duration", "interval",
                      "end_date", "subject", "note", "answer", "decision_no",
                      "date_answer")
DECISION_FIELDS = ("decision_type", "decision_no", "from_date", "to_date", "notes", "hours",
                   "duration_years", "duration_months", "duration_days",
                   "experience_counted", "leave_years", "leave_months", "leave_days")


NO_UNIT_WARNING = ("تنبيه: مفيش وحدة مختارة (يوم/شهر/سنة) — تاريخ الانتهاء مش هيتحسب، "
                    "والسجل مش هيظهر في «المواعيد القادمة» ولا في العدّادات. "
                    "السجل اتحفظ، وتقدر تفتحه وتضيف الوحدة في أي وقت.")


def _no_unit_warning():
    return NO_UNIT_WARNING


def normalize_code(value):
    """تطبيع رقم الأداء: مسافات + لاحقة `.0` التي ينتجها تصدير Access.

    تصدير Access بيطلع رقم الأداء رقمًا مش نص، فلازم نتعامل مع الأرقام قبل .strip()
    وإلا الاستيراد كله بيقع بـ AttributeError.
    """
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    text = ("" if value is None else str(value)).strip().replace(" ", "").replace("\u200e", "")
    if text.endswith(".0") and text[:-2].replace(".", "").isdigit():
        text = text[:-2]
    return text


def find_employees(conn, code):
    """يرجع قائمة الموظفين المطابقين لرقم الأداء (عادة صف واحد أو لا شيء)."""
    raw = (code or "").strip()
    norm = normalize_code(raw)
    if not norm:
        return []
    variants = {raw, norm, norm + ".0"}
    rows = conn.execute(
        "SELECT id, code, name, region, job_title, department FROM employees"
        " WHERE code IN (%s) OR REPLACE(REPLACE(code,' ',''),'.0','') = ?"
        % ", ".join("?" for _ in variants),
        list(variants) + [norm]).fetchall()
    seen, out = set(), []
    for row in rows:
        if row["id"] not in seen:
            seen.add(row["id"])
            out.append(dict(row))
    return out


def direction_choices(conn):
    """وارد/صادر من ملفه، مع أي قيمة أخرى مسجّلة بالفعل في قاعدة بياناته."""
    values = list(SOURCE_DIRECTIONS)
    for row in conn.execute("SELECT DISTINCT direction FROM transactions"
                            " WHERE direction IS NOT NULL AND TRIM(direction) <> ''"):
        value = row["direction"].strip()
        if value not in values:
            values.append(value)
    return values


def _suggest(conn, sql):
    return [row[0] for row in conn.execute(sql) if row[0]]


def unit_options(conn):
    """الوحدات الثلاث بتسمياتها، ثم أي رمز آخر مخزَّن عنده حتى لا يختفي من القائمة."""
    options = [{"value": code, "label": "%s (%s)" % (label, code)}
               for code, label in UNIT_CHOICES]
    known = {code for code, _label in UNIT_CHOICES}
    for row in conn.execute("SELECT DISTINCT interval FROM transactions"
                            " WHERE interval IS NOT NULL AND TRIM(interval) <> ''"
                            " ORDER BY interval"):
        code = row["interval"].strip()
        if code not in known:
            known.add(code)
            options.append({"value": code, "label": "رمز آخر (%s)" % code})
    return options


def answer_choices(conn):
    """قيم الرد كما في ملفه، مع أي قيمة أخرى مخزَّنة عنده."""
    values = []
    for row in conn.execute("SELECT answer, COUNT(*) c FROM transactions"
                            " WHERE answer IS NOT NULL AND TRIM(answer) <> ''"
                            " GROUP BY answer ORDER BY c DESC, answer"):
        values.append(row["answer"].strip())
    for fallback in (ANSWER_PENDING, "تم الرد", "تنفيذ"):
        if fallback not in values:
            values.append(fallback)
    return values


def _options(conn):
    return {
        "directions": direction_choices(conn),
        "units": unit_options(conn),
        "answers": answer_choices(conn),
        "authorities": _suggest(conn, "SELECT name FROM authorities ORDER BY name"),
        # المناطق: قائمة المناطق + أي قيمة موجودة فعلاً في بيانات العاملين
        "regions": _suggest(conn, "SELECT name FROM regions"
                                  " UNION SELECT DISTINCT TRIM(region) FROM employees"
                                  " WHERE region IS NOT NULL AND TRIM(region)<>''"
                                  " ORDER BY 1"),
        "departments": _suggest(conn, "SELECT name FROM case_types ORDER BY name")
        or _suggest(conn, "SELECT name FROM departments ORDER BY name"),
        "decision_types": decision_type_options(conn),
    }


def decision_type_options(conn):
    """أنواع القرارات: قائمة ملفه أولًا بترتيب تكرارها، ثم أي نوع مخزَّن عنده وليس فيها."""
    names = []
    for row in conn.execute("SELECT name FROM decision_types"
                            " ORDER BY source_count DESC, name"):
        if row["name"] and row["name"] not in names:
            names.append(row["name"])
    extra = []
    for row in conn.execute("SELECT DISTINCT decision_type FROM decisions"
                            " WHERE decision_type IS NOT NULL AND TRIM(decision_type) <> ''"
                            " ORDER BY decision_type"):
        value = row["decision_type"].strip()
        if value not in names and value not in extra:
            extra.append(value)
    return names + extra


def remember_decision_type(conn, value):
    """يحفظ نوعًا جديدًا كتبه المستخدم حتى يظهر في القائمة بعد ذلك."""
    name = " ".join((value or "").split())
    if not name:
        return ""
    conn.execute("INSERT OR IGNORE INTO decision_types(name, source_count, created_at)"
                 " VALUES(?, 0, ?)", (name, db.now()))
    return name


NUMBER_SPLIT = re.compile(r"[\s,;،]+")


def parse_numbers(text):
    """يفصل أرقام الأداء المكتوبة معًا ويحذف التكرار مع الحفاظ على الترتيب."""
    numbers, seen, duplicates = [], set(), []
    for token in NUMBER_SPLIT.split(text or ""):
        code = normalize_code(token)
        if not code:
            continue
        if code in seen:
            duplicates.append(code)
            continue
        seen.add(code)
        numbers.append(code)
    return numbers, duplicates


def resolve_numbers(conn, numbers):
    """يرجع لكل رقم: موجود باسمه ومنطقته، أو سبب عدم إمكانية تسجيله."""
    resolved, problems = [], []
    for code in numbers:
        matches = find_employees(conn, code)
        if not matches:
            problems.append({"code": code, "reason": "الرقم مش موجود في ملف الموظفين"})
        elif len(matches) > 1:
            problems.append({"code": code,
                             "reason": "أكتر من موظف بنفس الرقم (%d)" % len(matches)})
        else:
            employee = matches[0]
            resolved.append({"code": employee["code"] or code,
                             "name": employee["name"] or "",
                             "region": employee["region"] or ""})
    return resolved, problems


def _save_uploads(request_files, code="", department="", when=None, batch=False, root=None):
    """يحفظ الملفات المرفوعة في مجلد (كود/قسم/تاريخ) وباسم يبدأ بالقسم.

    في الدفعة متعددة الموظفين الملف واحد بيخدم كل السجلات، فبيتخزن في مجلد _دفعة
    بتاريخ واحد، بدل ما يتكرر في مجلد كل موظف.
    """
    import record_files
    if batch:
        parts = ["_دفعة", record_files._clean_part(department, record_files.NO_DEPARTMENT),
                 record_files._clean_part(when, record_files.NO_DATE)]
        prefix = department
    else:
        parts = record_files.folder_parts(code, department, when)
        prefix = department
    return record_files.save_uploads(request_files.getlist("entry_file"), parts, prefix, root=root)


def _rejected_note(rejected):
    """جملة قصيرة عن الملفات اللي اترفضت، عشان ما يعديش صامتًا."""
    if not rejected:
        return ""
    return " واترفض: " + "، ".join("%s (%s)" % (item["name"], item["reason"])
                                    for item in rejected)


def _recent(conn, kind, limit=5):
    if kind == "decision":
        return conn.execute(
            "SELECT id, employee_code AS code, employee_name AS name, region,"
            " decision_type AS kind_label, decision_no, from_date, to_date, notes AS note"
            " FROM decisions ORDER BY id DESC LIMIT ?", (limit,)).fetchall()
    return conn.execute(
        "SELECT id, code, name, region, direction AS kind_label, department,"
        " from_date, end_date AS to_date, subject AS note"
        " FROM transactions ORDER BY id DESC LIMIT ?", (limit,)).fetchall()


def _connect():
    return db.connect(current_app.config["DB_PATH"])


@bp.route("/entry/lookup")
def lookup():
    """يجلب الاسم والمنطقة من ملف الموظفين لرقم الأداء المكتوب."""
    code = request.args.get("code") or ""
    conn = _connect()
    try:
        matches = find_employees(conn, code)
    finally:
        conn.close()
    if not matches:
        return jsonify({"status": "not_found", "code": normalize_code(code)})
    if len(matches) > 1:
        return jsonify({"status": "ambiguous",
                        "candidates": [{"code": m["code"], "name": m["name"],
                                        "region": m["region"] or ""} for m in matches]})
    emp = matches[0]
    return jsonify({"status": "found",
                    "employee": {"code": emp["code"], "name": emp["name"] or "",
                                 "region": emp["region"] or "",
                                 "job_title": emp["job_title"] or "",
                                 "department": emp["department"] or ""}})


@bp.route("/entry/resolve", methods=["POST"])
def resolve():
    """معاينة أرقام الأداء المكتوبة معًا قبل أي حفظ: من وُجد ومن لم يوجد."""
    text = request.form.get("codes") or (request.get_json(silent=True) or {}).get("codes", "")
    numbers, duplicates = parse_numbers(text)
    conn = _connect()
    try:
        resolved, problems = resolve_numbers(conn, numbers)
    finally:
        conn.close()
    return jsonify({"resolved": resolved, "problems": problems, "duplicates": duplicates,
                    "count": len(resolved)})


@bp.route("/entry/", methods=["GET", "POST"])
def entry():
    kind = (request.values.get("kind") or "transaction").strip()
    if kind not in ("transaction", "decision"):
        kind = "transaction"

    conn = _connect()
    if request.method == "POST":
        form = {key: (request.form.get(key) or "").strip() for key in request.form}
        code = form.get("emp_code", "")
        name = form.get("emp_name", "")
        region = form.get("region", "")
        # لا نطمس ما كتبه: نملأ الفراغ فقط من ملف الموظفين
        if code and (not name or not region):
            matches = find_employees(conn, code)
            if len(matches) == 1:
                name = name or (matches[0]["name"] or "")
                region = region or (matches[0]["region"] or "")
        if form.get("emp_mode") == "batch":
            return _create_batch(conn, form, kind)

        if kind == "transaction":
            if not form.get("direction"):
                conn.close()
                return _render(kind=kind, form=form,
                               error="اختر وارد أو صادر قبل الحفظ.")
            data = {"direction": form.get("direction", ""), "code": code, "name": name,
                    "region": region, "created_at": db.now(), "updated_at": db.now()}
            for field in TRANSACTION_FIELDS:
                data[field] = form.get(field, "")
            answer = form.get("answer", "")
            if answer == ANSWER_NEW_VALUE:
                answer = " ".join((form.get("answer_other") or "").split())
            data["answer"] = answer
            # تاريخ الرد بيتكتب بإيد المستخدم بس — البرنامج ما بيختمش تاريخ النهارده لوحده
            # (طلب المستخدم 19 ديسمبر). «لم يتم الرد» = لسه مفيش رد، فمفيش تاريخ رد.
            data["date_answer"] = (data.get("date_answer") or "").strip()
            if not answer or answer == ANSWER_PENDING:
                data["date_answer"] = ""
            # تاريخ الانتهاء محسوب لا مكتوب: نفس دالة شاشة الحالات
            # (تاريخ البداية + المدة في الوحدة المختارة، ثم يوم واحد أقل)
            # بدون وحدة مختارة لا نخمّن: لا تاريخ انتهاء محسوب
            if data.get("interval"):
                duration_text = str(data.get("duration") or "").strip()
                try:
                    duration_value = float(duration_text) if duration_text else None
                except ValueError:
                    duration_value = None
                if duration_value is not None and duration_value <= 0:
                    conn.close()
                    return _render(kind=kind, form=form,
                                   error="المدة لازم تكون أكبر من صفر — مش %s. "
                                         "اكتب مدة صحيحة أو سيبها فاضية." % duration_text)
                data["end_date"] = cases._compute_end(data.get("from_date", ""),
                                                      data.get("duration", ""),
                                                      data.get("interval", ""))
                import durations
                _y, _m, _d, leftover = durations.split_duration(duration_text,
                                                                data.get("interval", ""))
                if leftover:
                    flash("المدة %s فيها كسر أصغر من يوم (%s) — اتحسب %d يوم بس. "
                          "لو محتاج الدقة دي، استخدم وحدة أصغر."
                          % (duration_text, ("%g" % leftover), _d), "error")
            else:
                data["end_date"] = ""
            cols = ", ".join(data)
            cur = conn.execute("INSERT INTO transactions (%s) VALUES (%s)"
                               % (cols, ", ".join("?" for _ in data)), list(data.values()))
            import record_files
            saved, rejected = _save_uploads(
                request.files, data.get("code"), data.get("department"),
                record_files.display_date(data.get("created_at")),
                root=db.attachments_root(conn))
            record_files.attach(conn, "transaction", cur.lastrowid, saved, "مرفق معاملة")
            saved_row = cur.lastrowid
            db.audit(conn, session["user"]["username"], "create", "transactions", "",
                     "files=%d rejected=%d" % (len(saved), len(rejected)))
            conn.commit()
            conn.close()
            flash("تم حفظ المعاملة (%s) لرقم الأداء %s.%s"
                  % (data["direction"], code or "—", _rejected_note(rejected)), "ok")
            if (str(data.get("duration") or "").strip()
                    and not str(data.get("interval") or "").strip()):
                flash(_no_unit_warning(), "error")
        else:
            decision_type = form.get("decision_type", "")
            if decision_type == NEW_TYPE_VALUE:
                decision_type = form.get("decision_type_new", "")
            if not decision_type:
                conn.close()
                return _render(kind=kind, form=form,
                               error="اختر نوع القرار أو أضف نوعًا جديدًا قبل الحفظ.")
            data = {"employee_code": code, "employee_name": name, "region": region,
                    "created_at": db.now(), "updated_at": db.now()}
            for field in DECISION_FIELDS:
                data[field] = form.get(field, "")
            data["decision_type"] = remember_decision_type(conn, decision_type)
            # آخر تعديل هو اللي يحكم (قرار المستخدم ٢١/١٢):
            # - عدّل المدة أو «من تاريخ» → «إلى تاريخ» يتحسب.
            # - كتب «إلى تاريخ» بإيده → المدة تتحسب من التاريخين، وتاريخه ما يتلمسش.
            import durations
            source = (form.get("date_source") or "").strip()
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
            cols = ", ".join(data)
            cur = conn.execute("INSERT INTO decisions (%s) VALUES (%s)"
                               % (cols, ", ".join("?" for _ in data)), list(data.values()))
            import record_files
            saved, rejected = _save_uploads(
                request.files, data.get("employee_code"), data.get("decision_type"),
                record_files.display_date(data.get("created_at") or data.get("from_date")),
                root=db.attachments_root(conn))
            record_files.attach(conn, "decision", cur.lastrowid, saved, "مرفق قرار")
            import experience
            experience.refresh_stored(conn, [code] if code else None)
            saved_row = cur.lastrowid
            db.audit(conn, session["user"]["username"], "create", "decisions", "",
                     "files=%d rejected=%d" % (len(saved), len(rejected)))
            conn.commit()
            conn.close()
            flash("تم حفظ القرار لرقم الأداء %s.%s" % (code or "—", _rejected_note(rejected)),
                  "ok")
        return redirect(url_for("entry.entry", kind=kind, row=saved_row))

    conn.close()
    return _render(kind=kind, form={}, error=None, row_id=request.args.get("row", type=int))


def _batch_shared(conn, form, kind):
    """البيانات المشتركة في الدفعة، وتاريخ الانتهاء المحسوب للمعاملات."""
    if kind == "decision":
        shared = {"decision_type": form.get("decision_type", ""),
                  "decision_no": form.get("decision_no", ""),
                  "from_date": form.get("from_date", ""),
                  "to_date": form.get("to_date", ""),
                  "notes": form.get("notes", ""),
                  "hours": form.get("hours", ""),
                  "experience_counted": form.get("experience_counted", ""),
                  "leave_years": form.get("leave_years", ""),
                  "leave_months": form.get("leave_months", ""),
                  "leave_days": form.get("leave_days", "")}
        if shared["decision_type"] == NEW_TYPE_VALUE:
            shared["decision_type"] = form.get("decision_type_new", "")
        shared["decision_type"] = remember_decision_type(conn, shared["decision_type"])
        return shared, ""

    shared = {"direction": form.get("direction", ""), "authority": form.get("authority", ""),
              "department": form.get("department", ""), "from_date": form.get("from_date", ""),
              "duration": form.get("duration", ""), "interval": form.get("interval", ""),
              "subject": form.get("subject", ""), "note": form.get("note", ""),
              "decision_no": form.get("decision_no", "")}
    answer = form.get("answer", "")
    if answer == ANSWER_NEW_VALUE:
        answer = " ".join((form.get("answer_other") or "").split())
    shared["answer"] = answer
    # تاريخ الرد بإيد المستخدم بس (طلب المستخدم 19 ديسمبر)
    shared["date_answer"] = (form.get("date_answer") or "").strip()
    if not answer or answer == ANSWER_PENDING:
        shared["date_answer"] = ""
    end_date = ""
    if shared["interval"]:
        end_date = cases._compute_end(shared["from_date"], shared["duration"], shared["interval"])
    return shared, end_date


def _create_batch(conn, form, kind):
    """تسجيل نفس المعاملة أو القرار لعدة أرقام أداء: صف لكل موظف، والصورة تُحفظ مرة واحدة.

    لا يُكتب أي صف إلا بعد أن يرى القائمة ويضغط حفظ. الأرقام غير الموجودة أو المكررة
    لا تُسجَّل وتُعرض بأسبابها، ولا يُخترع لها اسم.
    """
    if kind == "transaction" and not form.get("direction"):
        conn.close()
        return _render(kind="transaction", form=form, error="اختر وارد أو صادر قبل الحفظ.")
    if kind == "decision" and not (form.get("decision_type") or form.get("decision_type_new")):
        conn.close()
        return _render(kind="decision", form=form,
                       error="اختر نوع القرار أو أضف نوعًا جديدًا قبل الحفظ.")

    numbers, duplicates = parse_numbers(form.get("batch_codes", ""))
    resolved, problems = resolve_numbers(conn, numbers)
    shared, end_date = _batch_shared(conn, form, kind)
    import record_files
    shared_department = (shared.get("department") or shared.get("decision_type") or "")
    when = record_files.display_date(db.today_cairo())
    # كل موظف في الدفعة ياخد نسخته في مجلده: رقم الأداء + القسم + التاريخ
    targets = [(employee["code"],
                record_files.folder_parts(employee["code"], shared_department, when))
               for employee in resolved]
    per_employee, rejected = record_files.save_batch(
        request.files.getlist("entry_file"), targets, shared_department,
        root=db.attachments_root(conn))
    saved = [item for copies in per_employee.values() for item in copies]

    table = "transactions" if kind == "transaction" else "decisions"
    owner = "transaction" if kind == "transaction" else "decision"
    created = []
    for employee in resolved:
        data = dict(shared)
        if kind == "transaction":
            data.update({"code": employee["code"], "name": employee["name"],
                         "region": employee["region"], "end_date": end_date})
        else:
            data.update({"employee_code": employee["code"], "employee_name": employee["name"],
                         "region": employee["region"]})
        data["created_at"] = db.now()
        data["updated_at"] = db.now()
        cols = ", ".join(data)
        cur = conn.execute("INSERT INTO %s (%s) VALUES (%s)"
                           % (table, cols, ", ".join("?" for _ in data)), list(data.values()))
        record_id = cur.lastrowid
        created.append({"id": record_id, "code": employee["code"], "name": employee["name"],
                        "region": employee["region"]})
        own_copies = per_employee.get(employee["code"]) or []
        if own_copies:
            category = "مرفق معاملة" if kind == "transaction" else "مرفق قرار"
            record_files.attach(conn, owner, record_id, own_copies, category, "دفعة متعددة")

    if created:
        db.audit(conn, session["user"]["username"], "create", table, "",
                 "batch=%d skipped=%d files=%d rejected=%d"
                 % (len(created), len(problems) + len(duplicates), len(saved), len(rejected)))
    conn.commit()
    conn.close()

    skipped = [{"code": item["code"], "reason": item["reason"]} for item in problems]
    skipped += [{"code": code, "reason": "الرقم مكرر في القائمة، اتسجل مرة واحدة"}
                for code in duplicates]
    entity = "transactions" if kind == "transaction" else "decisions"
    return render_template("batch_result.html", created=created, skipped=skipped, shared=shared,
                           end_date=end_date, kind=kind, entity=entity,
                           file_names=[item["original_name"] for item in saved] if created else [],
                           rejected_files=rejected if created else [])


@bp.route("/entry/attachments/<kind>/<int:row_id>", methods=["GET", "POST"])
def attachments(kind, row_id):
    """مرفقات السجل المحفوظ: عرض + رفع فوري، بيرجع JSON للشاشة تحدّث القائمة في مكانها."""
    owner = "decision" if kind == "decision" else "transaction"
    import record_files
    conn = _connect()
    if request.method == "POST":
        row = conn.execute("SELECT * FROM %s WHERE id=?" % ("decisions" if owner == "decision"
                                                           else "transactions"),
                           (row_id,)).fetchone()
        if row is None:
            conn.close()
            return {"ok": False, "error": "السجل غير موجود"}, 404
        code = row["employee_code"] if owner == "decision" else row["code"]
        department = row["decision_type"] if owner == "decision" else row["department"]
        when = row["from_date"] if owner == "decision" else row["created_at"]
        saved, rejected = _save_uploads(request.files, code or "", department or "",
                                        record_files.display_date(when),
                                        root=db.attachments_root(conn))
        if saved:
            record_files.attach(conn, owner, row_id, saved,
                                "مرفق قرار" if owner == "decision" else "مرفق معاملة")
            conn.commit()
    files = record_files.for_owner(conn, owner, row_id)
    conn.close()
    return {"ok": True,
            "files": [{"id": item.get("id"), "name": item.get("original_name"),
                       "url": url_for("employees.download_file", file_id=item.get("id")),
                       "view_url": url_for("employees.view_file", file_id=item.get("id")),
                       "kind": item.get("kind_label"), "size": item.get("size_text")}
                      for item in files]}


def _render(kind, form, error, row_id=None):
    conn = _connect()
    try:
        options = _options(conn)
        recent = _recent(conn, kind)
        attachments = []
        owner = "decision" if kind == "decision" else "transaction"
        if row_id:
            import record_files
            attachments = record_files.for_owner(conn, owner, row_id)
    finally:
        conn.close()
    import record_files
    return render_template("entry.html", kind=kind, form=form, error=error,
                           options=options, recent=recent, new_type_value=NEW_TYPE_VALUE,
                           answer_new_value=ANSWER_NEW_VALUE, answer_pending=ANSWER_PENDING,
                           file_limits=record_files.limits_text(),
                           attachments=attachments, saved_row_id=row_id or "",
                           today=db.today_cairo())
