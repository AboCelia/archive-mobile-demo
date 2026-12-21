"""شاشة المحذوفات: كل ما اتحذف من أي شاشة بيظهر هنا، ويتسترجع بضغطة،
والحذف النهائي من هنا بس وبعد تأكيد."""
from flask import (Blueprint, current_app, flash, redirect, render_template, request,
                   session, url_for)

import db
import trash

bp = Blueprint("trash", __name__)


def _connect():
    return db.connect(current_app.config["DB_PATH"])


@bp.route("/trash")
def index():
    kind = (request.args.get("kind") or "").strip()
    term = (request.args.get("q") or "").strip()
    conn = _connect()
    items = trash.entries(conn, kind, term)
    groups = trash.counts(conn)
    total = sum(group["count"] for group in groups)
    conn.close()
    return render_template("trash.html", items=items, groups=groups, total=total,
                           kind=kind, term=term,
                           kinds={key: value[0] for key, value in trash.TRASH_TABLES.items()})


def _refresh_experience(conn):
    """أي استرجاع أو حذف نهائي لقرار لازم يعيد حساب بداية الخبرة المخزّنة."""
    import experience
    experience.refresh_all(conn)


@bp.route("/trash/<int:trash_id>/restore", methods=["POST"])
def restore(trash_id):
    conn = _connect()
    ok, message = trash.restore(conn, trash_id, session["user"]["username"])
    if ok:
        _refresh_experience(conn)
        db.audit(conn, session["user"]["username"], "restore", "deleted_records", trash_id,
                 message)
    conn.commit()
    conn.close()
    flash(message, "ok" if ok else "error")
    return redirect(request.form.get("next") or url_for("trash.index"))


@bp.route("/trash/<int:trash_id>/purge", methods=["POST"])
def purge(trash_id):
    """الحذف النهائي: لازم تأكيد صريح من الشاشة، وما بيتعملش بالغلط."""
    if (request.form.get("confirm") or "") != "1":
        flash("الحذف النهائي محتاج تأكيد", "error")
        return redirect(url_for("trash.index"))
    conn = _connect()
    ok, message = trash.purge(conn, trash_id, session["user"]["username"])
    if ok:
        _refresh_experience(conn)
        db.audit(conn, session["user"]["username"], "purge", "deleted_records", trash_id,
                 message)
    conn.commit()
    conn.close()
    flash(message, "ok" if ok else "error")
    return redirect(url_for("trash.index"))
