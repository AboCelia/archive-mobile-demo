"""شاشة «الشهور المحفوظة»: حفظ الشهر بعد المراجعة، وفتح أي شهر محفوظ كما اتخزن."""
from flask import Blueprint, current_app, flash, redirect, render_template, request, session, url_for

import db
import monthly_snapshots

bp = Blueprint("months", __name__)


def _connect():
    return db.connect(current_app.config["DB_PATH"])


def _month(value):
    text = (value or "").strip()
    return text[:7] if len(text) >= 7 else db.today_cairo()[:7]


@bp.route("/months")
def index():
    conn = _connect()
    months = monthly_snapshots.list_months(conn)
    batches = conn.execute("SELECT id, title, period FROM daily_batches ORDER BY id DESC"
                           ).fetchall()
    month = _month(request.args.get("month"))
    stored = conn.execute("SELECT COUNT(*) c FROM tafreegh_codes WHERE work_month=?",
                          (month,)).fetchone()["c"]
    conn.close()
    return render_template("months.html", months=months, batches=batches, month=month,
                           stored=stored)


@bp.route("/months/save", methods=["POST"])
def save():
    month = _month(request.form.get("month"))
    batch_id = (request.form.get("batch") or "").strip() or None
    title = (request.form.get("title") or "").strip()
    conn = _connect()
    snapshot_id, version, payload = monthly_snapshots.save(
        conn, month, batch_id, title, session["user"]["username"])
    db.audit(conn, session["user"]["username"], "create", "monthly_snapshots", snapshot_id,
             "month=%s version=%d" % (month, version))
    conn.commit()
    conn.close()
    flash("اتحفظ شهر %s — الإصدار %d (%d موظف، %d كود يوم). اللقطة محفوظة ومش بتتغيّر."
          % (month, version, payload["totals"]["employees_with_codes"],
             payload["totals"]["code_days"]), "ok")
    back = (request.form.get("next") or "").strip()
    if back.startswith("/"):
        return redirect(back)
    return redirect(url_for("months.view", snapshot_id=snapshot_id))


@bp.route("/months/<int:snapshot_id>")
def view(snapshot_id):
    conn = _connect()
    snapshot = monthly_snapshots.get(conn, snapshot_id)
    conn.close()
    if snapshot is None:
        flash("الشهر المحفوظ مش موجود", "error")
        return redirect(url_for("months.index"))
    return render_template("month_view.html", snapshot=snapshot, payload=snapshot["payload"],
                           totals=snapshot["payload"]["totals"])
