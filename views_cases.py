"""شاشات الحالات: متابعة/تم الرد/لم يتم الرد/متأخرة لكل عائلة حالة.

كل عائلة حالة هي تصفية على جدول المعاملات بنفس شروط استعلامات Access الأصلية
(انظر cases.py وdocs/cases.md). لا تُنسخ الصفوف إلى جدول آخر ولا تُغيَّر قيمها.
"""
from datetime import date

from flask import (Blueprint, current_app, flash, redirect, render_template, request,
                   send_file, session, url_for)

import cases
import db
from views_entry import unit_options as entry_units
from reports import pdf_bytes, xlsx_bytes

bp = Blueprint("cases", __name__)

VIEWS = [("main", "متابعة خلال مدة التنبيه"), ("pending", "لم يتم الرد"),
         ("done", "تم الرد"), ("late", "متأخرة (لم يتم الرد وتاريخ الانتهاء فات)")]

COLUMNS = [
    ("code", "رقم الأداء"), ("name", "الاسم"), ("direction", "وارد/صادر"),
    ("authority", "جهة الإرسال"), ("department", "نوع الحالة"), ("from_date", "من تاريخ"),
    ("duration", "المدة"), ("interval", "الوحدة"), ("end_date_calc", "تاريخ الانتهاء"),
    ("days_left", "الأيام المتبقية"), ("answer", "الرد"), ("date_answer", "تاريخ الرد"),
    ("region", "المنطقة"), ("subject", "الموضوع"), ("note", "ملاحظات"),
]


def _connect():
    return db.connect(current_app.config["DB_PATH"])


@bp.route("/cases")
def index():
    conn = _connect()
    families = cases.families(conn)
    rows = []
    for fam in families:
        item = dict(fam)
        item["counts"] = cases.counts(conn, fam)
        rows.append(item)
    conn.close()
    return render_template("cases.html", families=rows)


@bp.route("/cases/<key>")
def family_view(key):
    conn = _connect()
    fam = cases.family(conn, key)
    if not fam:
        conn.close()
        flash("عائلة حالة غير معروفة", "error")
        return redirect(url_for("cases.index"))
    view = request.args.get("view") or "main"
    if view not in dict(VIEWS):
        view = "main"
    search = (request.args.get("q") or "").strip()
    rows = cases.rows_for(conn, fam, view, search)
    counts = cases.counts(conn, fam)
    conn.close()
    return render_template("case_list.html", fam=fam, rows=rows, columns=COLUMNS, view=view,
                           views=VIEWS, search=search, counts=counts)


@bp.route("/cases/<key>.<fmt>")
def export(key, fmt):
    conn = _connect()
    fam = cases.family(conn, key)
    if not fam:
        conn.close()
        return redirect(url_for("cases.index"))
    view = request.args.get("view") or "main"
    search = (request.args.get("q") or "").strip()
    rows = cases.rows_for(conn, fam, view, search)
    conn.close()
    headers = [label for _key, label in COLUMNS]
    data = [[row.get(k, "") if row.get(k) is not None else "" for k, _l in COLUMNS] for row in rows]
    title = "حالات %s — %s" % (fam["label"], dict(VIEWS).get(view, view))
    subtitle = "عدد السجلات: %d — تخطيط جديد وليس نسخة من تخطيط Access" % len(rows)
    if fmt == "pdf":
        return send_file(pdf_bytes(title, headers, data, subtitle=subtitle),
                         mimetype="application/pdf", as_attachment=True,
                         download_name="cases-%s.pdf" % key)
    return send_file(xlsx_bytes(title, headers, data, sheet_name="الحالات"),
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     as_attachment=True, download_name="cases-%s.xlsx" % key)


@bp.route("/cases/<key>/new", methods=["GET", "POST"])
def new(key):
    conn = _connect()
    fam = cases.family(conn, key)
    if not fam:
        conn.close()
        flash("عائلة حالة غير معروفة", "error")
        return redirect(url_for("cases.index"))
    employees = conn.execute("SELECT code, name, region FROM employees ORDER BY code").fetchall()
    case_types = [r["name"] for r in conn.execute("SELECT name FROM case_types ORDER BY name")]
    if request.method == "POST":
        form = {k: (request.form.get(k) or "").strip()
                for k in ("code", "name", "direction", "authority", "from_date", "duration",
                          "interval", "subject", "note", "sarky", "answer", "date_answer",
                          "case_type")}
        import textnorm
        for key in ("from_date", "date_answer"):
            if form.get(key):
                form[key] = textnorm.date_only(form[key])   # dd/mm/yyyy → YYYY-MM-DD
        errors = []
        if not form["code"]:
            errors.append("رقم الأداء مطلوب")
        if not form["from_date"]:
            errors.append("تاريخ البداية مطلوب")
        if not form["duration"]:
            errors.append("المدة مطلوبة")
        if errors and not form["name"]:
            errors.append("الاسم مطلوب لو لم يكن الموظف مسجلًا")
        if errors:
            for message in errors:
                flash(message, "error")
            units = entry_units(conn)
            conn.close()
            return render_template("case_form.html", fam=fam, employees=employees,
                                   case_types=case_types, form=form, units=units)
        emp = conn.execute("SELECT name, region FROM employees WHERE code=?", (form["code"],)).fetchone()
        name = form["name"] or (emp["name"] if emp else "")
        region = emp["region"] if emp else ""
        case_type = (form.get("case_type")
                     or (fam["status_pattern"] if fam["status_mode"] == "equals"
                         else fam["main_pattern"]))
        answer = form["answer"] or fam["pending_answer"]
        end = cases._compute_end(form["from_date"], form["duration"], form["interval"],
                                 fam["end_date_rule"])
        conn.execute(
            "INSERT INTO transactions(direction, code, name, region, authority, department,"
            " from_date, duration, interval, end_date, subject, note, answer, sarky, date_answer,"
            " created_at) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
            (form["direction"] or "وارد", form["code"], name, region, form["authority"], case_type,
             form["from_date"], form["duration"], form["interval"] or "m", end, form["subject"],
             form["note"], answer, form["sarky"], form["date_answer"], db.now()))
        db.audit(conn, session["user"]["username"], "create", "cases", form["code"],
                 "family=%s" % key)
        conn.commit()
        conn.close()
        flash("تم تسجيل الحالة", "ok")
        return redirect(url_for("cases.family_view", key=key, view="pending"))
    form = {"direction": "وارد", "interval": "m", "answer": fam["pending_answer"],
            "from_date": date.today().isoformat()}
    conn.close()
    return render_template("case_form.html", fam=fam, employees=employees,
                           case_types=case_types, form=form, units=entry_units(conn))


@bp.route("/cases/<key>/answer-all", methods=["POST"])
def answer_all(key):
    """«تم التنفيذ» على كل صفوف الحالة اللي لسه ما اتردّتش."""
    conn = _connect()
    fam = cases.family(conn, key)
    if not fam:
        conn.close()
        flash("الحالة غير معروفة", "error")
        return redirect(url_for("cases.index"))
    unanswered = "TRIM(COALESCE(answer,'')) IN ('', 'لم يتم الرد')"
    pending = fam["pending_answer"] or "لم يتم الرد"
    done = fam["done_answer"] or "تم الرد"
    before = conn.execute("SELECT COUNT(*) c FROM transactions WHERE sarky=? AND " + unanswered,
                          (fam["match"],)).fetchone()["c"]
    today = db.today_cairo()
    cur = conn.execute(
        "UPDATE transactions SET answer=?,"
        " date_answer=CASE WHEN TRIM(COALESCE(date_answer,''))='' THEN ? ELSE date_answer END"
        " WHERE sarky=?", (done, today, fam["match"]))
    stamped = cur.rowcount
    after = conn.execute("SELECT COUNT(*) c FROM transactions WHERE sarky=? AND " + unanswered,
                         (fam["match"],)).fetchone()["c"]
    db.audit(conn, session["user"]["username"], "update", "transactions", key,
             "answer-all %d" % stamped)
    conn.commit()
    conn.close()
    flash("تم التنفيذ على الحالة: %d صف اتختم بتاريخ %s — كان فاضل %d، بقى %d"
          % (stamped, today, before, after), "ok")
    return redirect(url_for("cases.index", key=key))


@bp.route("/cases/<key>/answer/<int:row_id>", methods=["POST"])
def set_answer(key, row_id):
    conn = _connect()
    fam = cases.family(conn, key)
    if not fam:
        conn.close()
        return redirect(url_for("cases.index"))
    answer = (request.form.get("answer") or "").strip()
    import textnorm
    answer_date = textnorm.date_only((request.form.get("date_answer") or "").strip())
    if not answer:
        flash("اختر الرد", "error")
        conn.close()
        return redirect(url_for("cases.family_view", key=key, view="pending"))
    import answer_rule
    answer, answer_date = answer_rule.apply(answer, answer_date)
    # «تسجيل الرد» إجراء صريح: بيسجّل تاريخ النهارده لو مفيش تاريخ مكتوب
    if not answer_rule.is_pending(answer) and not answer_date:
        answer_date = db.today_cairo()
    conn.execute("UPDATE transactions SET answer=?, date_answer=?, updated_at=? WHERE id=?",
                 (answer, answer_date, db.now(), row_id))
    db.audit(conn, session["user"]["username"], "update", "cases", row_id, "answer=%s" % answer)
    conn.commit()
    conn.close()
    flash("تم تحديث الرد", "ok")
    return redirect(request.form.get("next") or url_for("cases.family_view", key=key, view="pending"))
