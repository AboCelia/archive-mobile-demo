"""المناطق: مقارنة قائمة المناطق بالقيم اللي فعلاً في بيانات العاملين.

الشاشة بتضيف اللي الموظفون بيستخدموه والقائمة ناقصاه، وبتعرض اللي في القائمة ومحدش
بيستخدمه، وبتنبّه على اللي مجرد اختلاف رسم (مسافات/همزة/تاء مربوطة/شرطة) — بدون دمج
وبدون حذف. مفيش أي حذف للمناطق من هنا.
"""
from flask import (Blueprint, current_app, flash, redirect, render_template, request,
                   session, url_for)

import db
from textnorm import normalize

bp = Blueprint("regions_check", __name__)


def _connect():
    return db.connect(current_app.config["DB_PATH"])


def _employee_counts(conn):
    return conn.execute(
        "SELECT TRIM(region) name, COUNT(*) c FROM employees"
        " WHERE region IS NOT NULL AND TRIM(region)<>''"
        " GROUP BY TRIM(region) ORDER BY c DESC, name").fetchall()


def _list_names(conn):
    return [row["name"] for row in conn.execute("SELECT name FROM regions ORDER BY name")]


def _reference_count(conn, name):
    """كم سجل بيستخدم اسم المنطقة (موظفين + أي جدول فيه عمود منطقة)."""
    total = 0
    for table, column in (("employees", "region"), ("transactions", "region"),
                          ("decisions", "region"), ("attendance", "region"),
                          ("store_moves", "region"), ("promotions", "region")):
        try:
            total += conn.execute("SELECT COUNT(*) c FROM %s WHERE TRIM(%s)=?" % (table, column),
                                  (name.strip(),)).fetchone()["c"]
        except Exception:
            continue
    return total


def compare(conn):
    employees = [dict(row) for row in _employee_counts(conn)]
    listed = _list_names(conn)
    listed_norm = {normalize(name) for name in listed}
    used_norm = {normalize(row["name"]) for row in employees}
    for row in employees:
        row["in_list"] = row["name"] in listed
        row["variant_of_list"] = (not row["in_list"]) and normalize(row["name"]) in listed_norm
    # «محدش بيستخدمه» = مفيش موظف بنفس الرسم بالحرف (التشابه بيتعرض لوحده في قسم التباين)
    used_exact = {row["name"] for row in employees}
    unused = [name for name in listed if name not in used_exact]
    unused_rows = [{"name": name, "references": _reference_count(conn, name),
                    "variant_of": next((row["name"] for row in employees
                                        if normalize(row["name"]) == normalize(name)), None)}
                   for name in unused]
    missing = [row for row in employees if not row["in_list"]]
    # مجموعات الأسماء المتشابهة عبر المصدرين
    buckets = {}
    for name in listed:
        buckets.setdefault(normalize(name), []).append({"name": name, "source": "القائمة"})
    for row in employees:
        buckets.setdefault(normalize(row["name"]), []).append(
            {"name": row["name"], "source": "بيانات العاملين", "count": row["c"]})
    variants = [{"key": key, "items": items} for key, items in buckets.items()
                if len({item["name"] for item in items}) > 1]
    return {"employees": employees, "listed": listed, "unused": unused_rows,
            "missing": missing, "variants": variants,
            "summary": {"employee_regions": len(employees), "listed": len(listed),
                        "missing": len(missing), "unused": len(unused_rows),
                        "variants": len(variants)}}


@bp.route("/regions/check")
def check():
    conn = _connect()
    data = compare(conn)
    conn.close()
    return render_template("regions_check.html", data=data)


@bp.route("/regions/add-missing", methods=["POST"])
def add_missing():
    conn = _connect()
    data = compare(conn)
    added = []
    for row in data["missing"]:
        conn.execute("INSERT INTO regions(name) VALUES(?)", (row["name"],))
        added.append(row["name"])
    if added:
        db.audit(conn, session["user"]["username"], "create", "regions", "",
                 "added=%d: %s" % (len(added), "، ".join(added[:10])))
        conn.commit()
    conn.close()
    if added:
        flash("تمت إضافة %d منطقة من بيانات العاملين: %s" % (len(added), "، ".join(added)), "ok")
    else:
        flash("مفيش مناطق ناقصة: كل مناطق العاملين موجودة في القائمة", "ok")
    return redirect(url_for("regions_check.check"))
