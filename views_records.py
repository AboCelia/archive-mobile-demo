"""شاشة واحدة للمعاملات والقرارات — كل صف في الجدول بيظهر، ومفيش صف بيقع.

في ملف الأكسس الأصلي المعاملات والقرارات كانوا في نفس الجدول (`tpl_entry`)، وبعد
التطبيق بقوا في جدولين: `transactions` (المعاملات) و`decisions` (القرارات). الشاشة
دي بتجمع الاتنين في قايمة واحدة، بعمود «النوع» يقول معاملة ولا قرار، وفلتر فوق.

قاعدة التصنيف (من المستخدم، ٢٠/١٢/٢٠٢٦): في tpl_entry، الصف اللي فيه «رقم قرار»
بيبقى «قرار»، واللي رقم القرار فيه فاضي بيبقى «معاملة» — مش نوع الحالة.

القاعدة: أي صف نوعه (القسم في المعاملة / نوع القرار) فاضي أو مش معروف بيظهر
«غير محدد» — ما بيتستبعدش من الشاشة. الأرقام فوق بتقول كام صف في كل جدول وكام
منهم نوعه غير محدد، عشان أي فرق يبان من غير ما ندور عليه.
"""
from flask import Blueprint, flash, redirect, render_template, request, session, url_for

from datetime import date

import db

bp = Blueprint("records", __name__)
PAGE_SIZE = 50

UNKNOWN = "غير محدد"

# العمود اللي بيقول نوع السجل في كل جدول (القسم في المعاملة / نوع القرار)
BASE = """
SELECT 'transaction' AS kind,
       t.id AS row_id, t.code AS code, t.name AS name,
       TRIM(COALESCE(t.department, '')) AS type_label,
       TRIM(COALESCE(t.subject, '')) AS subject,
       t.from_date AS from_date, t.end_date AS to_date,
       TRIM(COALESCE(t.answer, '')) AS answer, t.date_answer AS date_answer,
       TRIM(COALESCE(t.decision_no, '')) AS decision_no,
       TRIM(COALESCE(t.direction, '')) AS direction,
       TRIM(COALESCE(t.note, '')) AS note, t.created_at AS created_at,
       TRIM(COALESCE(t.next_action, '')) AS next_action,
       COALESCE(t.converted_to_decision, 0) AS converted,
       CASE WHEN TRIM(COALESCE(t.end_date,''))='' THEN 1 ELSE 0 END AS no_end_date,
       0 AS canceled,
       0 AS source_transaction_id,
       (SELECT COUNT(*) FROM files f WHERE f.owner_type='transaction'
          AND f.owner_id = t.id) AS files_count
  FROM transactions t
UNION ALL
SELECT 'decision', d.id, d.employee_code, d.employee_name,
       TRIM(COALESCE(d.decision_type, '')),
       TRIM(COALESCE(d.notes, '')),
       d.from_date, d.to_date,
       TRIM(COALESCE(d.answer, '')), d.date_answer,
       TRIM(COALESCE(d.decision_no, '')), '',
       '',                       -- القرار ملهوش عمود ملاحظات منفصل: ملاحظاته هي «الموضوع»
       d.created_at,
       TRIM(COALESCE(d.next_action, '')),
       0,
       CASE WHEN TRIM(COALESCE(d.to_date,''))='' THEN 1 ELSE 0 END,
       COALESCE(d.canceled, 0),
       COALESCE(d.source_transaction_id, 0),
       (SELECT COUNT(*) FROM files f WHERE f.owner_type='decision'
          AND f.owner_id = d.id)
  FROM decisions d
"""


def _connect():
    from flask import current_app
    return db.connect(current_app.config["DB_PATH"])


def _stats(conn):
    """أعداد كل جدول، وكام صف نوعه غير محدد — للعرض فوق الشاشة."""
    row = conn.execute(
        "SELECT COUNT(*) c,"
        " SUM(CASE WHEN TRIM(COALESCE(department,''))='' THEN 1 ELSE 0 END) u,"
        " SUM(CASE WHEN TRIM(COALESCE(decision_no,''))<>''"
        "   AND COALESCE(converted_to_decision,0)=0 THEN 1 ELSE 0 END) pending"
        " FROM transactions").fetchone()
    dec = conn.execute("SELECT COUNT(*) c,"
                       " SUM(CASE WHEN TRIM(COALESCE(decision_type,''))='' THEN 1 ELSE 0 END) u"
                       " FROM decisions").fetchone()
    # النوع بقى نوع الجدول نفسه (قرار المستخدم ٢٠/١٢): رقم القرار لوحده مش بيغيّر النوع،
    # التحويل لقرار بيحصل بس بضغطة المستخدم من شاشة السؤال.
    return {"transactions": row["c"] or 0, "transactions_unknown": row["u"] or 0,
            "decisions": dec["c"] or 0, "decisions_unknown": dec["u"] or 0,
            "pending_convert": row["pending"] or 0}


def _type_values(conn):
    """قيم النوع الموجودة فعلًا في الجدولين مع عدد كل واحدة."""
    values = []
    for kind, column, table in (("transaction", "department", "transactions"),
                                ("decision", "decision_type", "decisions")):
        rows = conn.execute("SELECT TRIM(COALESCE(%s,'')) v, COUNT(*) c FROM %s"
                            " GROUP BY 1 ORDER BY c DESC" % (column, table)).fetchall()
        for item in rows:
            values.append({"kind": kind, "v": item["v"], "c": item["c"]})
    return values


def _where(kind, q, type_label, start, end, fields=None):
    where, params = [], []
    # خانات منفصلة (رقم الأداء / الاسم / الموضوع / رقم القرار) — AND مع بعض
    for column, value in (fields or {}).items():
        value = (value or "").strip()
        if value:
            where.append("%s LIKE ?" % column)
            params.append("%" + value + "%")
    if kind == "unknown":
        where.append("type_label = ''")
    elif kind in ("transaction", "decision"):
        where.append("kind = ?")
        params.append(kind)
    if type_label:
        if type_label == UNKNOWN:
            where.append("type_label = ''")
        else:
            where.append("type_label = ?")
            params.append(type_label)
    if q:
        like = "%" + q.strip() + "%"
        where.append("(name LIKE ? OR code LIKE ? OR subject LIKE ? OR note LIKE ?"
                     " OR type_label LIKE ? OR decision_no LIKE ?)")
        params.extend([like] * 6)
    if start:
        where.append("from_date >= ?")
        params.append(start)
    if end:
        where.append("from_date <= ?")
        params.append(end)
    return (" WHERE " + " AND ".join(where)) if where else "", params


@bp.route("/records/answer-state", methods=["POST"])
def answer_state():
    """تغيير «تسجيل الرد» من الصف مباشرة: تم الرد (بتاريخ) / لم يتم الرد (بدون تاريخ)."""
    from flask import jsonify
    import datefix
    kind = (request.form.get("kind") or "").strip()
    raw_id = (request.form.get("row_id") or "").strip()
    state = (request.form.get("state") or "").strip()
    date_text = (request.form.get("date") or "").strip()
    if kind not in ("transaction", "decision") or not raw_id.isdigit():
        return jsonify({"ok": False, "error": "سجل غير معروف"}), 400
    table = "transactions" if kind == "transaction" else "decisions"
    conn = _connect()
    try:
        row = conn.execute("SELECT id FROM %s WHERE id=?" % table, (int(raw_id),)).fetchone()
        if row is None:
            return jsonify({"ok": False, "error": "السجل غير موجود"}), 404
        if state == "answered":
            iso = datefix.to_day(date_text) if date_text else ""
            # تاريخ النهاردة بتوقيت القاهرة (مش UTC) — نفس قاعدة باقي الشاشات
            iso = iso or db.today_cairo()
            conn.execute("UPDATE %s SET answer=?, date_answer=? WHERE id=?" % table,
                         ("تم الرد", iso, int(raw_id)))
            shown_date = iso
        else:
            conn.execute("UPDATE %s SET answer=?, date_answer=NULL WHERE id=?" % table,
                         ("لم يتم الرد", int(raw_id)))
            shown_date = ""
        conn.commit()
    finally:
        conn.close()
    return jsonify({"ok": True, "state": state, "date": shown_date,
                    "label": "تم الرد" if state == "answered" else "لم يتم الرد"})


@bp.route("/records/answer-all", methods=["POST"])
def answer_all():
    """إجراء جماعي على كل الصفوف المطابقة للفلتر الحالي (مش الصفحة الحالية).

    state=answered: «تم الرد» + تاريخ (المُرسَل أو النهاردة بتوقيت القاهرة).
    state=pending : «لم يتم الرد» وتاريخ الرد يتفضّى في القاعدة.
    """
    import datefix
    state = (request.form.get("state") or "answered").strip()
    date_text = (request.form.get("date") or "").strip()
    kind = (request.form.get("kind") or "").strip()
    q = (request.form.get("q") or "").strip()
    type_label = (request.form.get("type") or "").strip()
    start = (request.form.get("start") or "").strip()
    end = (request.form.get("end") or "").strip()
    fields = {column: (request.form.get("s_" + column) or "").strip()
              for column in ("code", "name", "subject", "decision_no")}
    where, params = _where(kind, q, type_label, start, end, fields)
    conn = _connect()
    try:
        rows = conn.execute("SELECT kind, row_id FROM (%s)%s" % (BASE, where), params).fetchall()
        ids = {"transaction": [], "decision": []}
        for row in rows:
            if row["kind"] in ids:
                ids[row["kind"]].append(row["row_id"])
        if state == "answered":
            iso = (datefix.to_day(date_text) if date_text else "") or db.today_cairo()
            for table, table_ids in (("transactions", ids["transaction"]),
                                     ("decisions", ids["decision"])):
                for i in range(0, len(table_ids), 400):
                    chunk = table_ids[i:i + 400]
                    marks = ",".join("?" for _ in chunk)
                    conn.execute("UPDATE %s SET answer='تم الرد', date_answer=?"
                                 " WHERE id IN (%s)" % (table, marks), [iso] + chunk)
        else:
            for table, table_ids in (("transactions", ids["transaction"]),
                                     ("decisions", ids["decision"])):
                for i in range(0, len(table_ids), 400):
                    chunk = table_ids[i:i + 400]
                    marks = ",".join("?" for _ in chunk)
                    conn.execute("UPDATE %s SET answer='لم يتم الرد', date_answer=NULL"
                                 " WHERE id IN (%s)" % (table, marks), chunk)
        done = len(ids["transaction"]) + len(ids["decision"])
        db.audit(conn, session["user"]["username"], "update", "records", "",
                 "answer-all %s: %d" % (state, done))
        conn.commit()
    finally:
        conn.close()
    if state == "answered":
        flash("اتعلّم «تم الرد» على %d سجل مطابق للفلتر." % done, "ok")
    else:
        flash("اتعلّم «لم يتم الرد» على %d سجل مطابق، وتاريخ الرد اتفضّى." % done, "ok")
    back = request.form.get("next") or url_for("records.index")
    if not back.startswith("/") or back.startswith("//"):
        back = url_for("records.index")
    return redirect(back)


NEXT_ACTIONS = ("تجديد تكليف", "تقييد", "إنهاء خدمة", "بدون")


@bp.route("/records/next-action", methods=["POST"])
def next_action():
    """«الإجراء المتوقع بعد انتهاء القرار» — حفظ فوري من الصف (قيمة حرة مسموحة)."""
    from flask import jsonify
    kind = (request.form.get("kind") or "").strip()
    raw_id = (request.form.get("row_id") or "").strip()
    value = (request.form.get("value") or "").strip()
    if kind not in ("transaction", "decision") or not raw_id.isdigit():
        return jsonify({"ok": False, "error": "سجل غير معروف"}), 400
    table = "transactions" if kind == "transaction" else "decisions"
    conn = _connect()
    try:
        exists = conn.execute("SELECT id FROM %s WHERE id=?" % table, (int(raw_id),)).fetchone()
        if exists is None:
            return jsonify({"ok": False, "error": "السجل غير موجود"}), 404
        conn.execute("UPDATE %s SET next_action=? WHERE id=?" % table, (value, int(raw_id)))
        db.audit(conn, session["user"]["username"], "update", table, int(raw_id),
                 "next_action=%s" % value)
        conn.commit()
    finally:
        conn.close()
    return jsonify({"ok": True, "value": value})


@bp.route("/records/<int:row_id>/edit", methods=["GET", "POST"])
def edit_record(row_id):
    """مسار تعديل واحد للنوعين: بيدوّر في المعاملات والقرارات ويفتح الفورم الصح،
    والحفظ بيرجّع لنفس السجل بنفس النوع (باج المستخدم ٢٠/١٢: «السجل غير موجود»)."""
    import views_crud
    hint = (request.args.get("kind") or request.form.get("kind") or "").strip().lower()
    order = (["decisions", "transactions"] if hint.startswith("decision")
             else ["transactions", "decisions"])
    conn = _connect()
    try:
        found = None
        for entity_name in order:
            table = "decisions" if entity_name == "decisions" else "transactions"
            if conn.execute("SELECT 1 FROM %s WHERE id=?" % table, (row_id,)).fetchone():
                found = entity_name
                break
    finally:
        conn.close()
    if found is None:
        from flask import flash
        flash("السجل غير موجود", "error")
        return redirect(url_for("records.index"))
    return views_crud.edit_view(found, row_id)


@bp.route("/records")
def index():
    kind = (request.args.get("kind") or "").strip()
    q = (request.args.get("q") or "").strip()
    fields = {column: (request.args.get("s_" + column) or "").strip()
              for column in ("code", "name", "subject", "decision_no")}
    type_label = (request.args.get("type") or "").strip()
    start = (request.args.get("start") or "").strip()
    end = (request.args.get("end") or "").strip()
    page = max(int(request.args.get("page") or 1), 1)
    conn = _connect()
    try:
        stats = _stats(conn)
        where, params = _where(kind, q, type_label, start, end, fields)
        sql = "SELECT * FROM (%s)%s" % (BASE, where)
        total = conn.execute("SELECT COUNT(*) c FROM (%s)" % sql, params).fetchone()["c"]
        # الأحدث الأول: التاريخ، وكسر التعادل بوقت التسجيل وبعدين المعرّف (ثابت ومفيش قفز)
        order = (" ORDER BY COALESCE(NULLIF(from_date, ''), created_at) DESC,"
                 " COALESCE(created_at, '') DESC, row_id DESC")
        rows = conn.execute(sql + order + " LIMIT ? OFFSET ?",
                            params + [PAGE_SIZE, (page - 1) * PAGE_SIZE]).fetchall()
        values = _type_values(conn)
        answers = []
        role = (session.get("user") or {}).get("role") or ""
        try:
            import permissions
            can_edit = permissions.can_modify(role)
        except Exception:
            can_edit = role == "admin"
        if can_edit:
            from views_entry import answer_choices
            answers = answer_choices(conn)
    finally:
        conn.close()
    # «أيام متبقية»: نفس حساب الشاشة الرئيسية — (تاريخ الانتهاء - النهاردة) بالأيام.
    # الصف اللي مفيش له تاريخ انتهاء بيظهر «—» مش صفر (قرار المستخدم ٢١/١٢).
    today = date.today()
    days_left = {}
    for row in rows:
        key = row["row_id"] + (0 if row["kind"] == "transaction" else 100000000)
        end = (row["to_date"] or "").strip()
        if not end:
            days_left[key] = None
            continue
        try:
            days_left[key] = (date.fromisoformat(end[:10]) - today).days
        except ValueError:
            days_left[key] = None
    labels = {"transaction": "معاملة", "decision": "قرار"}
    # اقتراح مبدئي (مسودة) من نوع الحالة — بيتعرض في القائمة وبيتحفظ بس لو المستخدم اختاره
    suggestions = {}
    for row in rows:
        if row["next_action"]:
            continue
        label = (row["type_label"] or "").strip()
        if label in ("تكليف", "تجديد تكليف"):
            suggestions[row["row_id"] + (0 if row["kind"] == "transaction" else 100000000)] = "تجديد تكليف"
        elif label in ("انتهاء تكليف", "تقيد بالتكليف"):
            suggestions[row["row_id"] + (0 if row["kind"] == "transaction" else 100000000)] = "تقييد"
        elif label in ("انهاء الخدمة", "انتهاء خدمه للوفاه", "إنهاء الخدمة"):
            suggestions[row["row_id"] + (0 if row["kind"] == "transaction" else 100000000)] = "إنهاء خدمة"
    return render_template("records.html", rows=rows, total=total, stats=stats,
                           labels=labels, unknown=UNKNOWN, type_values=values,
                           kind=kind, q=q, type_label=type_label, start=start, end=end,
                           fields=fields,
                           page=page, pages=max((total + PAGE_SIZE - 1) // PAGE_SIZE, 1),
                           answers=answers, can_edit=can_edit, next_url=request.full_path,
                           next_actions=NEXT_ACTIONS, suggestions=suggestions,
                           days_left=days_left,
                           user=session.get("user") or {})
