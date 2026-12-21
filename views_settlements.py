"""شاشة التسويات والإجازات: بداية الخبرة بعد التعديل.

مفيش نموذج منفصل ومفيش جدول جديد: المصدر هو قرارات شاشة القرارات.
- قرار نوعه فيه «تسوية» → تسوية خبرة بمعادلات ورقة «تسوية» في ملفه.
- قرار نوعه من قائمة الإجازات اللي بتعدّل الخبرة (الافتراضي «اجازة خاصة») →
  بيمدّ بداية الخبرة بمدة الإجازة بمعادلة ورقة «اجازة».
الشاشة بتقرا وتحسب وتصدّر، وما بتكتبش أي قرار من عندها.
"""
from flask import Blueprint, current_app, render_template, request, send_file

import agecalc
import db
import experience
import leave
from reports import xlsx_bytes

bp = Blueprint("settlements", __name__)

HEADERS = ["رقم الأداء", "الاسم", "نوع القرار", "رقم القرار", "النوع", "التاريخ",
           "المدة (سنة/شهر/يوم)", "بداية الخبرة قبل", "بداية الخبرة بعد",
           "فرق الخبرة (يوم)", "التقريب (يوم)", "الحد الأقصى", "الحالة", "السبب"]


def _connect():
    return db.connect(current_app.config["DB_PATH"])


def _filtered(conn):
    q = (request.args.get("q") or "").strip()
    state = (request.args.get("state") or "").strip()
    rows = experience.detail_rows(conn)
    if q:
        rows = [row for row in rows
                if q in row["code"] or q in (row["name"] or "") or q in (row["type"] or "")]
    if state == "held":
        rows = [row for row in rows if row["held"]]
    elif state == "applied":
        rows = [row for row in rows if not row["held"]]
    return rows


def _summary(rows):
    return {
        "total": len(rows),
        "settlements": sum(1 for row in rows if row["kind"] == "settlement"),
        "leaves": sum(1 for row in rows if row["kind"] == "leave"),
        "half": sum(1 for row in rows if row.get("leave_kind") == "half"),
        "applied": sum(1 for row in rows if not row["held"]),
        "held": sum(1 for row in rows if row["held"]),
    }


def _kind_text(row):
    if row["kind"] == "settlement":
        return "تسوية"
    return "إجازة نصف مدة" if row.get("leave_kind") == "half" else "إجازة كاملة المدة"


def _calculator(conn):
    """حساب نسب الإجازة (نفس نموذج frmaCalculate): بيحسب ويعرض، وما بيكتبش أي صف.

    الشاشة المنفصلة اتشالت (قرار المستخدم 19 ديسمبر): الإجازات بتتسجل كقرارات،
    والحساب فضل متاح هنا كأداة قراءة فقط على نفس الصفحة.
    """
    today = agecalc.today()
    code = (request.args.get("code") or "").strip()
    ref_text = (request.args.get("ref") or today.isoformat()).strip()
    start_text = (request.args.get("start") or "").strip()
    end_text = (request.args.get("end") or "").strip()
    action = (request.args.get("action") or "").strip()
    ref_date = agecalc.parse_date(ref_text) or today
    data = {"code": code, "ref": ref_text, "start": start_text, "end": end_text,
            "action": action, "today": today.isoformat(), "employee": None,
            "age": None, "service": None, "retire": None, "result": None, "message": None}
    if code:
        row = conn.execute("SELECT * FROM employees WHERE code=? AND active=1", (code,)).fetchone()
        if row is None:
            data["employee"] = {"missing": True, "code": code}
        else:
            import experience as experience_mod
            adjust = experience_mod.effective(conn, [row["code"]]).get(
                experience_mod.norm_code(row["code"])) or {}
            service_start = adjust.get("adjusted") or row["experience_start"]
            data["employee"] = {"missing": False, "code": row["code"], "name": row["name"],
                                "department": row["department"] or "",
                                "region": row["region"] or "",
                                "birth_date": row["birth_date"] or "",
                                "experience_start": row["experience_start"] or ""}
            data["age"] = agecalc.age_text(row["birth_date"], ref_date)
            data["service"] = agecalc.service_text(service_start, ref_date)
            data["retire"] = leave.retirement(row["birth_date"], ref_date,
                                              db.retire_override(conn))
    if start_text or end_text or action:
        data["result"], data["message"] = leave.compute(
            action, agecalc.parse_date(start_text), agecalc.parse_date(end_text))
    return data


@bp.route("/settlements")
def index():
    conn = _connect()
    rows = _filtered(conn)
    summary = _summary(rows)
    full_types = experience.leave_types(conn)
    half_types = experience.half_leave_types(conn)
    # أنواع إجازات موجودة في قراراته ومش داخلة في القوائم: تظهر للنظر
    other_leaves = []
    for row in conn.execute("SELECT decision_type, COUNT(*) c FROM decisions"
                            " WHERE decision_type IS NOT NULL AND TRIM(decision_type)<>''"
                            " GROUP BY decision_type ORDER BY c DESC"):
        name = (row["decision_type"] or "").strip()
        if experience.leave_kind(name, full_types, half_types):
            continue
        norm = experience._norm(name)
        if any(word in norm for word in ("اجاز", "ايقاف", "نصف")):
            other_leaves.append({"name": name, "count": row["c"]})
    calc = _calculator(conn)
    conn.close()
    return render_template("settlements.html", rows=rows, summary=summary, calc=calc,
                           actions=leave.ACTIONS,
                           q=(request.args.get("q") or "").strip(),
                           state=(request.args.get("state") or "").strip(),
                           full_types=full_types, half_types=half_types,
                           other_leaves=other_leaves)


@bp.route("/settlements/export.xlsx")
def export_xlsx():
    conn = _connect()
    rows = _filtered(conn)
    conn.close()
    data = []
    for row in rows:
        work = row["work"] or {}
        amount = row["amount"]
        data.append([
            row["code"], row["name"], row["type"], row["decision_no"],
            _kind_text(row),
            row["date"],
            ("%d/%d/%d" % (amount["years"], amount["months"], amount["days"])) if amount else "",
            row["start"], row["adjusted"],
            work.get("days") if work.get("days") is not None else "",
            work.get("rounded") if work.get("rounded") is not None else "",
            "نعم" if work.get("capped") else "لا",
            "معلّق" if row["held"] else "محسوب", row["held"] or "",
        ])
    buf = xlsx_bytes("التسويات والإجازات — بداية الخبرة بعد التعديل", HEADERS, data,
                     sheet_name="التسويات")
    return send_file(buf, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     as_attachment=True, download_name="settlements.xlsx")
