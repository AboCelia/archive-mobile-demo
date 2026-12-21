"""أنواع السركي: فحص الأسماء المكررة وإصلاحها بيد المستخدم.

الشاشة بتعرض المجموعات المتشابهة بعد توحيد الشكل (التطويل، والهمزات، والتاء المربوطة،
والياء، والمسافات) — يعني «سركي استكمال دراسة» و«سركى استكمال دراسه» بيتعرضوا مع بعض.
مفيش دمج ولا حذف تلقائي: هو اللي يعدّل الاسم أو يحذف الصف.
ولو الحذف هيسب سجلات متعلّقة، بيترفض ويقول عددها.
"""
import re

from flask import (Blueprint, current_app, flash, redirect, render_template, request,
                   session, url_for)

import db

bp = Blueprint("sarky_types", __name__)

# الأعمدة اللي ممكن يكون فيها اسم نوع السركي كنص (بتتفحص قبل أي حذف)
REFERENCE_COLUMNS = [("sarky_entries", "note"), ("sarky_docs", "note"),
                     ("sarky_docs", "address")]


def _connect():
    return db.connect(current_app.config["DB_PATH"])


def normalize(name):
    """توحيد شكل الاسم للمقارنة بس (المخزَّن ما بيتغيرش)."""
    text = (name or "").strip()
    text = text.replace("\u0640", "")                       # التطويل
    text = re.sub(r"[\u064B-\u0652]", "", text)             # التشكيل
    text = re.sub(r"[أإآٱ]", "ا", text)
    text = text.replace("ة", "ه").replace("ى", "ي").replace("ئ", "ي").replace("ؤ", "و")
    text = re.sub(r"\s+", " ", text)
    return text.strip()


def groups(conn):
    """مجموعات الأسماء المتشابهة (أكتر من صف)، مع عدد استخدام كل اسم."""
    rows = conn.execute("SELECT id, name FROM sarky_types ORDER BY id").fetchall()
    buckets = {}
    for row in rows:
        buckets.setdefault(normalize(row["name"]), []).append(dict(row))
    out = []
    for key, items in buckets.items():
        if len(items) < 2:
            continue
        for item in items:
            item["references"] = reference_count(conn, item["name"])
            item["exact_duplicate"] = sum(1 for other in items
                                          if other["name"] == item["name"]) > 1
        out.append({"key": key, "items": items, "count": len(items),
                    "identical": len({item["name"] for item in items}) == 1})
    out.sort(key=lambda group: (-group["count"], group["key"]))
    return out


def reference_count(conn, name):
    """عدد السجلات اللي فيها نفس اسم النوع كنص."""
    total = 0
    for table, column in REFERENCE_COLUMNS:
        try:
            total += conn.execute(
                "SELECT COUNT(*) c FROM %s WHERE TRIM(%s)=?" % (table, column),
                ((name or "").strip(),)).fetchone()["c"]
        except Exception:
            continue
    return total


@bp.route("/sarky_types/check")
def check():
    conn = _connect()
    items = groups(conn)
    total = conn.execute("SELECT COUNT(*) c FROM sarky_types").fetchone()["c"]
    conn.close()
    return render_template("sarky_types_check.html", groups=items, total=total,
                           columns=REFERENCE_COLUMNS)


@bp.route("/sarky_types/<int:type_id>/rename", methods=["POST"])
def rename(type_id):
    new_name = (request.form.get("name") or "").strip()
    conn = _connect()
    row = conn.execute("SELECT * FROM sarky_types WHERE id=?", (type_id,)).fetchone()
    if row is None:
        conn.close()
        flash("النوع غير موجود", "error")
        return redirect(url_for("sarky_types.check"))
    if not new_name:
        conn.close()
        flash("اكتب الاسم الجديد", "error")
        return redirect(url_for("sarky_types.check"))
    clash = conn.execute(
        "SELECT id, name FROM sarky_types WHERE id<>? AND name=?", (type_id, new_name)).fetchone()
    if clash:
        conn.close()
        flash("فيه صف تاني بنفس الاسم بالحرف («%s» رقم %d). غيّر الاسم أو احذف الزيادة."
              % (clash["name"], clash["id"]), "error")
        return redirect(url_for("sarky_types.check"))
    conn.execute("UPDATE sarky_types SET name=? WHERE id=?", (new_name, type_id))
    db.audit(conn, session["user"]["username"], "update", "sarky_types", type_id,
             "%s → %s" % (row["name"], new_name))
    conn.commit()
    conn.close()
    flash("تم تعديل الاسم إلى «%s»" % new_name, "ok")
    return redirect(url_for("sarky_types.check"))


@bp.route("/sarky_types/<int:type_id>/delete", methods=["POST"])
def delete(type_id):
    conn = _connect()
    row = conn.execute("SELECT * FROM sarky_types WHERE id=?", (type_id,)).fetchone()
    if row is None:
        conn.close()
        flash("النوع غير موجود", "error")
        return redirect(url_for("sarky_types.check"))
    used = reference_count(conn, row["name"])
    if used:
        conn.close()
        flash("مش هحذف «%s»: فيه %d سجل بيستخدم الاسم ده. عدّل الاسم بدل الحذف."
              % (row["name"], used), "error")
        return redirect(url_for("sarky_types.check"))
    import trash
    trash.soft_delete(conn, "sarky_types", type_id, session["user"]["username"])
    db.audit(conn, session["user"]["username"], "delete", "sarky_types", type_id, row["name"])
    conn.commit()
    conn.close()
    flash("تم حذف «%s»" % row["name"], "ok")
    return redirect(url_for("sarky_types.check"))
