"""شاشة الترقيات: حساب الاستحقاق حتى تاريخ، حفظ النتيجة، سجل، تصدير."""
from datetime import date

from flask import (Blueprint, current_app, flash, redirect, render_template,
                   request, send_file, session, url_for)

import db
import experience
from reports import pdf_bytes, xlsx_bytes
from rules import compute_promotions, parse_date

bp = Blueprint("promotions", __name__)

HEADERS = ["رقم الأداء", "الاسم", "الوظيفة", "المنطقة", "الوظائف", "سنين الترقية",
           "سنين الخبرة", "فرق السنتين", "الاستحقاق", "الوظيفة المرشح عليها",
           "ضوابط جديدة", "تاريخ استحقاق الخبرة", "ملاحظات الاستحقاق",
           "بداية الخبرة بعد التعديل", "سبب التعديل", "تحذيرات"]


def _connect():
    return db.connect(current_app.config["DB_PATH"])


def _full_year_mode(conn):
    return db.get_setting(conn, "promo_full_years", "0") == "1"


def _coverage(employees_total, results, excluded):
    """تغطية الحساب: كل موظف إما له نتيجة أو له سبب استبعاد مكتوب.

    الأسباب بتتجمّع بعددها، والملاحظات (زي «تاريخ آخر ترقية غير مسجل») بتتحسب لوحدها
    لأنها ما بتمنعش الحساب لكنها بتخلي شرط السنتين مش متحقق.
    """
    groups = {}
    for item in excluded:
        groups.setdefault(item["reason"], []).append(item)
    warnings = {}
    for row in results:
        for text in (row.get("warnings") or "").split(" · "):
            text = text.strip()
            if text:
                warnings[text] = warnings.get(text, 0) + 1
    return {
        "total": employees_total,
        "with_result": len(results),
        "excluded": len(excluded),
        "due": sum(1 for row in results if row["result"] == 1),
        "reasons": [{"reason": reason, "count": len(rows), "rows": rows}
                    for reason, rows in sorted(groups.items(), key=lambda item: -len(item[1]))],
        "warnings": sorted(warnings.items(), key=lambda item: -item[1]),
    }


def _single(conn, as_of, term):
    """حساب موظف واحد بنفس القواعد ونفس التاريخ، مع تفصيل الخطوات."""
    term = (term or "").strip()
    if not term:
        return None
    employees = conn.execute("SELECT * FROM employees WHERE active=1"
                            " AND COALESCE(is_placeholder,0)=0").fetchall()
    found = [row for row in employees if (row["code"] or "").strip() == term]
    if not found:
        found = [row for row in employees if term in (row["name"] or "")]
    if not found:
        return {"term": term, "found": False}
    if len(found) > 1 and not any((row["code"] or "").strip() == term for row in found):
        return {"term": term, "found": False, "ambiguous": len(found),
                "candidates": found[:10]}
    employee = found[0]
    jobs = {r["title"]: r for r in conn.execute("SELECT * FROM job_codes").fetchall()}
    code = experience.norm_code(employee["code"])
    adjust = experience.effective(conn, [employee["code"]]).get(code) or {}
    results, excluded = compute_promotions([employee], jobs, as_of,
                                           full_year_mode=_full_year_mode(conn),
                                           adjustments={code: adjust} if adjust else None)
    return {"term": term, "found": True, "employee": employee,
            "result": results[0] if results else None,
            "excluded": excluded[0]["reason"] if excluded else "",
            "job_code": jobs.get((employee["job_code_title"] or "").strip()),
            "adjust": adjust,
            "steps": (experience.adjustments(conn, [employee["code"]]).get(code) or {}).get("steps", [])}


def _compute(conn, as_of, region):
    employees = conn.execute("SELECT * FROM employees WHERE active=1"
                            " AND COALESCE(is_placeholder,0)=0").fetchall()
    jobs = {r["title"]: r for r in conn.execute("SELECT * FROM job_codes").fetchall()}
    if region:
        employees = [e for e in employees if (e["region"] or "").strip() == region]
    adjust = experience.effective(conn, [e["code"] for e in employees])
    return compute_promotions(employees, jobs, as_of, full_year_mode=_full_year_mode(conn),
                              adjustments=adjust)


@bp.route("/promotions", methods=["GET", "POST"])
def index():
    conn = _connect()
    as_of_text = request.values.get("as_of") or date.today().isoformat()
    region = (request.values.get("region") or "").strip()
    only_due = request.values.get("only_due") == "1"
    as_of = parse_date(as_of_text) or date.today()
    results, excluded = [], []
    coverage = None
    single = None
    ran = request.method == "POST" or request.args.get("run") == "1"
    if ran:
        results, excluded = _compute(conn, as_of, region)
        coverage = _coverage(len(results) + len(excluded), results, excluded)
        single = _single(conn, as_of, request.values.get("emp") or "")
        if only_due:
            results = [r for r in results if r["result"] == 1]
    regions = [r["name"] for r in conn.execute("SELECT name FROM regions ORDER BY name")]
    saved = conn.execute(
        "SELECT as_of_date, COUNT(*) c, SUM(result) due FROM promotions GROUP BY as_of_date"
        " ORDER BY as_of_date DESC LIMIT 20").fetchall()
    full_year_mode = _full_year_mode(conn)
    conn.close()
    return render_template("promotions.html", as_of=as_of_text, region=region, only_due=only_due,
                           results=results, excluded=excluded, regions=regions, saved=saved,
                           coverage=coverage, single=single, ran=ran,
                           full_year_mode=full_year_mode,
                           due_count=sum(1 for r in results if r["result"] == 1),
                           special_count=sum(1 for r in results if r["special_flag"]))


@bp.route("/promotions/save", methods=["POST"])
def save():
    as_of_text = request.form.get("as_of") or date.today().isoformat()
    region = (request.form.get("region") or "").strip()
    as_of = parse_date(as_of_text) or date.today()
    conn = _connect()
    results, excluded = _compute(conn, as_of, region)
    conn.execute("DELETE FROM promotions WHERE as_of_date=?", (as_of_text,))
    for r in results:
        conn.execute(
            "INSERT INTO promotions(as_of_date, employee_code, employee_name, job_title, region,"
            " technical_dep, grade, experience_start, last_promotion_date, job_code_title,"
            " years_required, years_experience, two_year_diff, r_two_years, r_experience,"
            " r_secondment, r_both, result, eligibility, candidate_job, special_flag, special_rule,"
            " warnings, due_date, created_at, experience_start_adjusted, experience_note, note_text)"
            " VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
            (as_of_text, r["employee_code"], r["employee_name"], r["job_title"], r["region"],
             r["technical_dep"], r["grade"], r["experience_start"], r["last_promotion_date"],
             r["job_code_title"], r["years_required"], r["years_experience"], r["two_year_diff"],
             r["r_two_years"], r["r_experience"], r["r_secondment"], r["r_both"], r["result"],
             r["eligibility"], r["candidate_job"], r["special_flag"], r["special_rule"],
             r["warnings"], r["due_date"], db.now(),
             r["experience_start_adjusted"], r["experience_note"],
             r.get("note_text") or ""))
    db.audit(conn, session["user"]["username"], "save", "promotions", as_of_text,
             "count=%d excluded=%d" % (len(results), len(excluded)))
    conn.commit()
    conn.close()
    flash("تم حفظ نتيجة الترقيات حتى %s (عدد السجلات %d، مستبعدون %d)"
          % (as_of_text, len(results), len(excluded)), "ok")
    return redirect(url_for("promotions.index", as_of=as_of_text, region=region, run="1"))


@bp.route("/promotions/history")
def history():
    conn = _connect()
    saved = conn.execute(
        "SELECT as_of_date, COUNT(*) c, SUM(result) due FROM promotions GROUP BY as_of_date"
        " ORDER BY as_of_date DESC").fetchall()
    conn.close()
    return render_template("promotions_history.html", saved=saved)


@bp.route("/promotions/export.xlsx")
def export_xlsx():
    as_of = request.args.get("as_of") or date.today().isoformat()
    conn = _connect()
    rows = conn.execute("SELECT * FROM promotions WHERE as_of_date=? ORDER BY result DESC, employee_code",
                        (as_of,)).fetchall()
    conn.close()
    data = [[r["employee_code"], r["employee_name"], r["job_title"], r["region"], r["job_code_title"],
             r["years_required"], r["years_experience"], r["two_year_diff"], r["eligibility"],
             r["candidate_job"], r["special_flag"], r["due_date"],
             (r["note_text"] or "") if "note_text" in r.keys() else "",
             r["experience_start_adjusted"] or "—", r["experience_note"] or "",
             r["warnings"]] for r in rows]
    buf = xlsx_bytes("تقرير الترقيات حتى %s" % as_of, HEADERS, data, sheet_name="الترقيات")
    return send_file(buf, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     as_attachment=True, download_name="promotions-%s.xlsx" % as_of)


@bp.route("/promotions/export.pdf")
def export_pdf():
    as_of = request.args.get("as_of") or date.today().isoformat()
    conn = _connect()
    rows = conn.execute("SELECT * FROM promotions WHERE as_of_date=? AND result=1"
                        " ORDER BY employee_code", (as_of,)).fetchall()
    conn.close()
    data = [[r["employee_code"], r["employee_name"], r["job_title"], r["region"],
             r["job_code_title"], r["years_experience"], r["two_year_diff"], r["candidate_job"],
             r["special_flag"], r["due_date"],
             (r["note_text"] or "") if "note_text" in r.keys() else ""] for r in rows]
    headers = ["رقم الأداء", "الاسم", "الوظيفة", "المنطقة", "الوظائف", "سنين الخبرة",
               "فرق السنتين", "المرشح عليها", "ضوابط جديدة", "تاريخ استحقاق الخبرة",
               "ملاحظات"]
    buf = pdf_bytes("المستحقون للترقية حتى %s" % as_of, headers, data,
                    subtitle="عدد المستحقين: %d" % len(rows))
    return send_file(buf, mimetype="application/pdf", as_attachment=True,
                     download_name="promotions-%s.pdf" % as_of)
