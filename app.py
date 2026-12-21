"""الأرشيف الإلكتروني - تطبيق الويب الرئيسي (Flask)."""
import io
import os
import sqlite3
import re
import tempfile
import secrets
import shutil
import zipfile
from datetime import date, datetime

from flask import (Flask, current_app, flash, g, redirect, render_template, request,
                   send_file, session, url_for)

import db
import notify as notify_mod
import permissions as permissions_mod
from rules import PROMOTION_RULES_TEXT

BASE_DIR = os.path.dirname(os.path.abspath(__file__))


def _load_secret(path):
    """مفتاح جلسة عشوائي يُنشأ مرة واحدة لكل تنصيب ويُحفظ بجانب البيانات.

    - قيمة ARCHIVE_SECRET في البيئة تتقدّم على الملف إن وُجدت.
    - لا مفتاح مشترك بين الأجهزة ولا قيمة ثابتة في الكود.
    """
    env = os.environ.get("ARCHIVE_SECRET")
    if env:
        return env
    try:
        if os.path.exists(path):
            with open(path, encoding="utf-8") as fh:
                value = fh.read().strip()
            if len(value) >= 32:
                return value
        os.makedirs(os.path.dirname(path), exist_ok=True)
        value = secrets.token_hex(32)
        with open(path, "w", encoding="utf-8") as fh:
            fh.write(value)
        try:
            os.chmod(path, 0o600)
        except OSError:
            pass
        return value
    except OSError:
        # لو تعذّر الحفظ (قرص للقراءة فقط) نستخدم مفتاحًا عشوائيًا لهذه الجلسة فقط
        return secrets.token_hex(32)


def create_app(db_path=None):
    app = Flask(__name__)
    app.config["DB_PATH"] = db_path or db.DB_PATH
    app.config["SECRET_KEY"] = _load_secret(
        os.path.join(os.path.dirname(app.config["DB_PATH"]), ".session_key"))
    # الحد الافتراضي عالي، والفعلي بيتقرا من الإعدادات في كل طلب POST (uploads.py)
    app.config["MAX_CONTENT_LENGTH"] = 512 * 1024 * 1024

    db.init_db(app.config["DB_PATH"])

    # تسجيل الشاشات
    from views_crud import bp as crud_bp
    from views_employees import bp as emp_bp
    from views_promotions import bp as promo_bp
    from views_reports import bp as rep_bp
    from views_statement import bp as statement_bp
    from views_imports import bp as imports_bp
    from views_import_center import bp as import_center_bp
    from views_sarky import bp as sarky_bp
    from views_cases import bp as cases_bp
    from views_roster import bp as roster_bp
    from views_hafiz import bp as hafiz_bp
    from views_differences import bp as differences_bp
    from views_entry import bp as entry_bp
    from views_deptfiles import bp as deptfiles_bp
    from views_lifecycle import bp as lifecycle_bp
    from views_forms import bp as forms_bp
    from views_sarky_types import bp as sarky_types_bp
    from views_regions import bp as regions_bp
    from views_notes import bp as notes_bp
    from views_settlements import bp as settlements_bp
    from views_trash import bp as trash_bp
    from views_positions import bp as positions_bp
    app.register_blueprint(crud_bp)
    app.register_blueprint(emp_bp)
    app.register_blueprint(promo_bp)
    app.register_blueprint(rep_bp)
    app.register_blueprint(statement_bp)
    app.register_blueprint(imports_bp)
    app.register_blueprint(import_center_bp)
    app.register_blueprint(sarky_bp)
    app.register_blueprint(cases_bp)
    app.register_blueprint(roster_bp)
    app.register_blueprint(hafiz_bp)
    app.register_blueprint(differences_bp)
    app.register_blueprint(entry_bp)
    app.register_blueprint(deptfiles_bp)
    app.register_blueprint(lifecycle_bp)
    app.register_blueprint(forms_bp)
    app.register_blueprint(sarky_types_bp)
    app.register_blueprint(regions_bp)
    app.register_blueprint(notes_bp)
    app.register_blueprint(settlements_bp)
    import views_cleanup
    app.register_blueprint(views_cleanup.bp)
    import views_monthly_agg
    app.register_blueprint(views_monthly_agg.bp)
    app.register_blueprint(trash_bp)
    import views_oracle
    import views_records
    app.register_blueprint(views_records.bp)

    app.register_blueprint(views_oracle.bp)
    import views_attachments
    app.register_blueprint(views_attachments.bp)
    import views_tafreegh_review
    app.register_blueprint(views_tafreegh_review.bp)
    import views_months
    app.register_blueprint(views_months.bp)
    import views_review_daily
    app.register_blueprint(views_review_daily.bp)
    import views_compare_files
    app.register_blueprint(views_compare_files.bp)
    import views_comparisons
    app.register_blueprint(views_comparisons.bp)
    import views_maintenance
    app.register_blueprint(views_maintenance.bp)
    app.register_blueprint(positions_bp)

    @app.before_request
    def _upload_limit():
        """حد الرفع من الإعدادات، مش ثابت في الكود."""
        import uploads
        if request.method != "POST":
            return None
        conn = db.connect(app.config["DB_PATH"])
        try:
            app.config["MAX_CONTENT_LENGTH"] = uploads.limit_bytes(conn)
        finally:
            conn.close()
        return None

    @app.errorhandler(413)
    def _too_large(error):
        import uploads
        conn = db.connect(app.config["DB_PATH"])
        try:
            limit = uploads.limit_bytes(conn)
        finally:
            conn.close()
        size = request.content_length or 0
        message = uploads.refusal(size, limit)
        flash(message, "error")
        target = request.referrer or "/"
        return redirect(target)

    def _has_users():
        conn = db.connect(app.config["DB_PATH"])
        exists = conn.execute("SELECT 1 FROM users LIMIT 1").fetchone() is not None
        conn.close()
        return exists

    @app.before_request
    def _name_index_for_exports():
        """فهرس أسماء الموظفين لأي تصدير — عشان عمود الاسم ما يطلعش فاضي."""
        path = (request.path or "").lower()
        if not path.endswith((".xlsx", ".pdf")):
            return None
        try:
            import empnames
            conn = db.connect(current_app.config["DB_PATH"])
            try:
                empnames.set_index(empnames.name_index(conn))
            finally:
                conn.close()
        except Exception:
            try:
                import empnames
                empnames.set_index({})
            except Exception:
                pass
        return None

    @app.before_request
    def require_login():
        if request.path.startswith("/static/") or request.path == "/favicon.ico":
            return None
        if not _has_users():
            if request.path != "/setup":
                return redirect(url_for("setup"))
            return None
        if request.path == "/setup":
            return redirect(url_for("login"))
        if request.path == "/login":
            return None
        user = session.get("user")
        if not user:
            return redirect(url_for("login", next=request.path))
        # الصلاحيات: «متابعة» عرض فقط، و«مستخدم» إضافة بس — الفرض هنا على السيرفر
        reason = permissions_mod.refuse(user.get("role"), request.endpoint,
                                        request.path, request.method)
        if reason:
            flash(reason, "error")
            return redirect(request.referrer or url_for("dashboard"))
        return None

    @app.route("/setup", methods=["GET", "POST"])
    def setup():
        """أول تشغيل: إنشاء حساب المدير بكلمة سر يختارها المستخدم (لا توجد كلمة سر افتراضية)."""
        if _has_users():
            return redirect(url_for("login"))
        error = None
        if request.method == "POST":
            username = (request.form.get("username") or "").strip() or "admin"
            password = request.form.get("password") or ""
            confirm = request.form.get("confirm") or ""
            if len(password) < 8:
                error = "كلمة السر لازم تكون 8 حروف أو أرقام على الأقل"
            elif password != confirm:
                error = "كلمتا السر غير متطابقتين"
            else:
                conn = db.connect(app.config["DB_PATH"])
                conn.execute(
                    "INSERT INTO users(username, password_hash, role, full_name, created_at)"
                    " VALUES (?,?,?,?,?)",
                    (username, db.hash_password(password), "admin", "مدير النظام", db.now()))
                db.audit(conn, username, "first_run_setup")
                conn.commit()
                conn.close()
                flash("تم إنشاء الحساب. سجّل الدخول الآن.", "ok")
                return redirect(url_for("login"))
        return render_template("setup.html", error=error)

    @app.route("/login", methods=["GET", "POST"])
    def login():
        if request.method == "POST":
            username = (request.form.get("username") or "").strip()
            password = request.form.get("password") or ""
            conn = db.connect(app.config["DB_PATH"])
            row = conn.execute("SELECT * FROM users WHERE username=? AND active=1", (username,)).fetchone()
            if row and db.verify_password(password, row["password_hash"]):
                session["user"] = {"id": row["id"], "username": row["username"],
                                   "role": row["role"], "name": row["full_name"]}
                db.audit(conn, username, "login")
                conn.commit()
                conn.close()
                return redirect(request.args.get("next") or url_for("dashboard"))
            conn.close()
            flash("اسم المستخدم أو كلمة السر غير صحيحة", "error")
        return render_template("login.html")

    @app.route("/logout")
    def logout():
        session.clear()
        return redirect(url_for("login"))

    @app.route("/")
    def dashboard():
        conn = db.connect(app.config["DB_PATH"])
        stats = {
            "employees": conn.execute("SELECT COUNT(*) c FROM employees WHERE active=1"
                                      " AND COALESCE(record_kind,'employee')<>'variable'"
                                      " AND COALESCE(is_placeholder,0)=0").fetchone()["c"],
            "departments": conn.execute("SELECT COUNT(*) c FROM departments").fetchone()["c"],
            "job_codes": conn.execute("SELECT COUNT(*) c FROM job_codes").fetchone()["c"],
            "decisions": conn.execute("SELECT COUNT(*) c FROM decisions"
                                      " WHERE COALESCE(canceled,0)=0").fetchone()["c"],
            "transactions": conn.execute("SELECT COUNT(*) c FROM transactions").fetchone()["c"],
            "promotions": conn.execute("SELECT COUNT(*) c FROM promotions").fetchone()["c"],
        }
        due = _due_items(conn)
        conn2 = db.connect(app.config["DB_PATH"])
        try:
            by_type = _due_by_type(conn2)
        finally:
            conn2.close()
        conn.close()
        return render_template("dashboard.html", stats=stats, due=due, due_types=by_type,
                               next_actions=("تجديد تكليف", "تقييد", "إنهاء خدمة", "بدون"))



    # الأنواع اللي بتظهر في عدادات الرئيسية، بنفس ترتيب شاشته في الأكسس
    DUE_TYPES = [
        ("تكليف", ("تكليف", "تجديد تكليف", "انتهاء تكليف", "تقيد بالتكليف")),
        ("مرضى", ("مرضى", "مرضي")),
        ("كوميسيون", ("قوميسيون", "كوميسيون")),
        ("الجزاءات", ("جزاءات", "جزاء")),
        ("تنبيهات", ("تنبيه", "استدعاء")),
        ("ساعة خاصة", ("ساعه خاصه", "ساعة خاصة")),
        ("ساعة رضاعة", ("ساعات الرضاعة", "ساعة رضاعة", "رضاعة")),
        ("اجازة خاصة", ("اجازة خاصة", "اجازة خاصه")),
        ("اجازة وضع", ("اجازة وضع", "وضع")),
        ("نصف وقت", ("نصف وقت", "نصف الوقت")),
    ]

    def _due_by_type(conn):
        """عداد «قرب ينتهي» لكل نوع: المعاملات اللي تاريخ انتهائها جوه النافذة."""
        import datetime
        today = datetime.date.fromisoformat(db.today_cairo())
        try:
            window = int(db.get_setting(conn, "due_window_days", "30") or 30)
        except (TypeError, ValueError):
            window = 30
        limit = (today + datetime.timedelta(days=window)).isoformat()
        start = today.isoformat()
        rows = conn.execute(
            "SELECT TRIM(COALESCE(department,'')) AS kind, COUNT(*) c FROM transactions"
            " WHERE end_date IS NOT NULL AND TRIM(end_date)<>'' AND end_date>=? AND end_date<=?"
            " GROUP BY 1", (start, limit)).fetchall()
        counts = {row["kind"]: row["c"] for row in rows}
        cards, used = [], set()
        for label, keys in DUE_TYPES:
            total = sum(counts.get(key, 0) for key in keys if key not in used)
            for key in keys:
                used.add(key)
            cards.append({"label": label, "count": total,
                          "url": url_for("crud.list_view", entity_name="transactions",
                                         due="soon", **{"f_department": list(keys)})})
        # أي نوع تاني عنده مواعيد قريبة — يظهر زي ما هو بدل ما يختفي
        for kind, count in sorted(counts.items(), key=lambda item: -item[1]):
            if not kind or kind in used:
                continue
            cards.append({"label": kind, "count": count,
                          "url": url_for("crud.list_view", entity_name="transactions",
                                         due="soon", **{"f_department": kind})})
        # نفس نافذة المراجعة الرجعية اللي كشف «مواعيد فاتت» بيستخدمها،
        # عشان العدّاد يطابق عدد الصفوف اللي هتفتح قدامه بالظبط.
        try:
            lookback = int(db.get_setting(conn, "due_lookback_days", "90") or 90)
        except (TypeError, ValueError):
            lookback = 90
        oldest = (today - datetime.timedelta(days=lookback)).isoformat()
        expired = conn.execute(
            "SELECT COUNT(*) c FROM transactions WHERE end_date IS NOT NULL"
            " AND TRIM(end_date)<>'' AND end_date>=? AND end_date<?",
            (oldest, start)).fetchone()["c"]
        all_soon = conn.execute(
            "SELECT COUNT(*) c FROM transactions WHERE end_date IS NOT NULL"
            " AND TRIM(end_date)<>'' AND end_date>=? AND end_date<=?",
            (start, limit)).fetchone()["c"]
        cards.append({"label": "طلبات انتهى تاريخها", "count": expired,
                      "url": url_for("crud.list_view", entity_name="transactions", due="overdue")})
        cards.append({"label": "جميع الطلبات (قرب ينتهي)", "count": all_soon,
                      "url": url_for("crud.list_view", entity_name="transactions", due="soon")})
        return {"cards": cards, "window": window, "limit": limit,
                "today": start, "any": all_soon + expired}

    def _due_items(conn):
        """المعاملات والقرارات اللي موعدها قرب أو فات، مرتبة بالأقرب."""
        import datetime
        today = datetime.date.fromisoformat(db.today_cairo())
        try:
            window = int(db.get_setting(conn, "due_window_days", "30") or 30)
        except (TypeError, ValueError):
            window = 30
        try:
            lookback = int(db.get_setting(conn, "due_lookback_days", "90") or 90)
        except (TypeError, ValueError):
            lookback = 90
        limit = today + datetime.timedelta(days=window)
        oldest = today - datetime.timedelta(days=lookback)
        pending = ("", "لم يتم الرد")
        placeholders = {str(row["code"] or "").strip()
                        for row in conn.execute("SELECT code FROM employees"
                                                " WHERE COALESCE(is_placeholder,0)=1")}
        items = []
        for row in conn.execute(
                "SELECT id, code, name, subject, department, end_date, answer, next_action"
                " FROM transactions"
                " WHERE end_date IS NOT NULL AND TRIM(end_date)<>''"
                " AND COALESCE(converted_to_decision,0)=0"):
            date = _safe_date(row["end_date"])
            if date is None:
                continue
            if str(row["code"] or "").strip() in placeholders:
                continue                      # سجل بديل: مش موظف حقيقي
            answered = (row["answer"] or "").strip() not in pending
            if date < today and answered:
                continue                      # خلص واترد عليه: مش محتاج إجراء
            if date > limit or date < oldest:
                continue                      # بعيد، أو أقدم من حد الرجوع
            items.append({"kind": "معاملة", "kind_key": "transaction", "id": row["id"], "code": row["code"] or "",
                          "name": row["name"] or "", "subject": row["subject"] or "",
                          "department": row["department"] or "",
                          "date": date, "days": (date - today).days,
                          "answer": row["answer"] or "", "answered": answered,
                          "next_action": row["next_action"] or "",
                          "edit_url": url_for("crud.edit_view", entity_name="transactions",
                                              row_id=row["id"]),
                          "list_url": url_for("crud.list_view", entity_name="transactions",
                                              due=("overdue" if date < today else "soon"))})
        departments = {}
        for row in conn.execute("SELECT code, department FROM employees"
                                " WHERE department IS NOT NULL AND TRIM(department)<>''"):
            departments[str(row["code"] or "").strip()] = row["department"]
        for row in conn.execute(
                "SELECT id, employee_code, employee_name, decision_type, to_date, answer,"
                " next_action FROM decisions WHERE COALESCE(canceled,0)=0"
                " AND to_date IS NOT NULL AND TRIM(to_date)<>''"):
            if str(row["employee_code"] or "").strip() in placeholders:
                continue
            date = _safe_date(row["to_date"])
            if date is None:
                continue
            answered = (row["answer"] or "").strip() not in pending
            if date < today and answered:
                continue
            if date > limit or date < oldest:
                continue
            items.append({"kind": "قرار", "kind_key": "decision", "id": row["id"], "code": row["employee_code"] or "",
                          "name": row["employee_name"] or "",
                          "subject": row["decision_type"] or "",
                          "department": departments.get(str(row["employee_code"] or "").strip(), ""),
                          "date": date,
                          "days": (date - today).days, "answer": row["answer"] or "",
                          "answered": answered, "next_action": row["next_action"] or "",
                          "edit_url": url_for("crud.edit_view", entity_name="decisions",
                                              row_id=row["id"]),
                          "list_url": url_for("crud.list_view", entity_name="decisions",
                                              due=("overdue" if date < today else "soon"))})
        # الأقرب موعدًا أولًا: المسافة من النهارده بغض النظر عن إن كان فات أو لسه جاي
        items.sort(key=lambda item: (abs(item["days"]), item["date"], item["kind"]))
        overdue = [item for item in items if item["days"] < 0]
        soon = [item for item in items if item["days"] >= 0]
        import due as due_mod
        counters = {}
        for entity_name, table, date_field in (("transactions", "transactions", "end_date"),
                                               ("decisions", "decisions", "to_date")):
            # المعاملة اللي اتحوّلت لقرار ما بتتعدّش هنا: القرار هو السجل الحيّ
            extra = due_mod.CONVERTED_CLAUSE if table == "transactions" else None
            values = due_mod.counts(conn, table, date_field, "answer", today, window,
                                    lookback, extra)
            counters[entity_name] = {
                "title": "المعاملات" if entity_name == "transactions" else "القرارات",
                "items": [
                    {"key": state, "label": label, "count": values[state],
                     "url": url_for("crud.list_view", entity_name=entity_name, due=state)}
                    for state, label in due_mod.STATES]}
        # عدّاد الشفافية: كام معاملة متحوّلة لقرار بتتشال من المواعيد (القرار هو السجل الحيّ)
        converted_out = conn.execute(
            "SELECT COUNT(*) c FROM transactions WHERE COALESCE(converted_to_decision,0)=1"
            " AND TRIM(COALESCE(end_date,''))<>''").fetchone()["c"]
        return {"items": items, "overdue": overdue, "soon": soon, "window": window,
                "lookback": lookback, "converted_out": converted_out or 0,
                "today": today.isoformat(), "limit": limit.isoformat(),
                "counters": counters}

    def _safe_date(text):
        import datetime
        try:
            return datetime.date.fromisoformat(str(text)[:10])
        except (TypeError, ValueError):
            return None

    @app.route("/activity")
    def activity():
        """آخر الحركات على النظام: نفس اللي كان في الرئيسية، بمكان أوسع وفلاتر."""
        conn = db.connect(app.config["DB_PATH"])
        q = (request.args.get("q") or "").strip()
        action = (request.args.get("action") or "").strip()
        entity = (request.args.get("entity") or "").strip()
        sql = "SELECT * FROM audit WHERE 1=1"
        params = []
        if q:
            sql += (" AND (username LIKE ? OR entity LIKE ? OR action LIKE ?"
                    " OR details LIKE ? OR ts LIKE ?)")
            params += ["%" + q + "%"] * 5
        if action:
            sql += " AND action=?"
            params.append(action)
        if entity:
            sql += " AND entity=?"
            params.append(entity)
        rows = conn.execute(sql + " ORDER BY id DESC LIMIT 500", params).fetchall()
        actions = [r["action"] for r in conn.execute(
            "SELECT DISTINCT action FROM audit WHERE action IS NOT NULL ORDER BY action")]
        entities = [r["entity"] for r in conn.execute(
            "SELECT DISTINCT entity FROM audit WHERE entity IS NOT NULL AND TRIM(entity)<>''"
            " ORDER BY entity")]
        total = conn.execute("SELECT COUNT(*) c FROM audit").fetchone()["c"]
        conn.close()
        return render_template("activity.html", rows=rows, q=q, action=action, entity=entity,
                               actions=actions, entities=entities, total=total,
                               shown=len(rows))

    def _database_health(path):
        """حالة قاعدة البيانات: WAL شغال؟ انتظار كام؟ المكان متزامن؟ وآخر حوادث القفل."""
        import db as db_mod
        health = {"path": path, "journal": "", "busy": "", "wal": False,
                  "shared_folder": "", "incidents": [], "size_mb": 0,
                  "log_path": os.path.join(os.path.dirname(os.path.abspath(path)),
                                           db_mod.LOCK_LOG)}
        try:
            health["size_mb"] = round(os.path.getsize(path) / (1024.0 * 1024), 1)
        except OSError:
            pass
        folder = os.path.dirname(os.path.abspath(path)).lower()
        if "onedrive" in folder or "dropbox" in folder or "google drive" in folder:
            health["shared_folder"] = ("مجلد القاعدة داخل مجلد مزامنة (OneDrive/Dropbox) —"
                                       " ده بيعمل قفل. انقل مجلد البرنامج لمكان مش متزامن.")
        elif folder.startswith("\\\\"):
            health["shared_folder"] = ("مجلد القاعدة على الشبكة — القفل بيحصل كتير على"
                                       " الشبكة. شغّل البرنامج من قرص الجهاز نفسه.")
        try:
            conn = db_mod.connect(path)
            health["journal"] = conn.execute("PRAGMA journal_mode").fetchone()[0]
            health["busy"] = conn.execute("PRAGMA busy_timeout").fetchone()[0]
            health["wal"] = str(health["journal"]).lower() == "wal"
            conn.close()
        except Exception:              # noqa: BLE001
            pass
        health["incidents"] = db_mod.lock_incidents(path)
        try:
            conn = db_mod.connect(path)
            row = conn.execute("SELECT value FROM settings WHERE key='last_schema_repair'"
                               ).fetchone()
            health["repair"] = row["value"] if row else ""
            conn.close()
        except Exception:                 # noqa: BLE001
            health["repair"] = ""
        return health

    @app.route("/database-health")
    def database_health():
        """شاشة تشخيص القفل: بتقول سبب المشكلة والحل بالعربي."""
        return render_template("database_health.html",
                               health=_database_health(app.config["DB_PATH"]),
                               lock_message=db.LOCK_MESSAGE)

    @app.route("/open-attachments-root")
    def open_attachments_root():
        """يفتح مجلد المرفقات الرئيسي على الجهاز (من صفحة الإعدادات)."""
        import openfolder
        conn = db.connect(app.config["DB_PATH"])
        try:
            root = db.attachments_root(conn)
        finally:
            conn.close()
        ok, message, shown = openfolder.open_path(root)
        flash(message, "ok" if ok else "error")
        if shown:
            flash("مجلد المرفقات: %s" % shown, "ok")
        return redirect(url_for("settings"))

    @app.route("/settings", methods=["GET", "POST"])
    def settings():
        conn = db.connect(app.config["DB_PATH"])
        message = None
        if request.method == "POST":
            action = request.form.get("action")
            if action == "password":
                current = request.form.get("current") or ""
                new = request.form.get("new") or ""
                user = conn.execute("SELECT * FROM users WHERE username=?",
                                    (session["user"]["username"],)).fetchone()
                if not db.verify_password(current, user["password_hash"]):
                    message = ("error", "كلمة السر الحالية غير صحيحة")
                elif len(new) < 6:
                    message = ("error", "كلمة السر الجديدة لازم تكون 6 حروف أو أرقام على الأقل")
                else:
                    conn.execute("UPDATE users SET password_hash=? WHERE id=?",
                                 (db.hash_password(new), user["id"]))
                    db.audit(conn, session["user"]["username"], "change_password")
                    conn.commit()
                    message = ("ok", "تم تغيير كلمة السر")
            elif action == "promo_mode":
                db.set_setting(conn, "promo_full_years",
                               "1" if request.form.get("full_years") == "1" else "0")
                db.audit(conn, session["user"]["username"], "setting", "promo_full_years", "",
                         request.form.get("full_years"))
                conn.commit()
                message = ("ok", "تم تغيير طريقة حساب السنوات في الترقيات")
            elif action == "report_font":
                import pdf_fonts
                value = (request.form.get("report_font") or "").strip() or pdf_fonts.DEFAULT
                regular, _bold, family, fell_back = pdf_fonts.resolve(value)
                db.set_setting(conn, pdf_fonts.SETTING, value)
                db.audit(conn, session["user"]["username"], "setting", pdf_fonts.SETTING,
                         "", value)
                conn.commit()
                if fell_back:
                    message = ("error", "الخط «%s» مش موجود في مجلد fonts، فاتسجل بس الطباعة "
                                        "هتستخدم %s لحد ما الملف يتحط في المجلد." % (value, family))
                else:
                    message = ("ok", "خط الطباعة بقى %s (%s)" % (family, value))
            elif action == "sarky_region_order":
                # الترتيب اليدوي اتلغى: المنطقة أبجديًا ورقم الأداء من الأصغر للأكبر.
                import sarky_print
                db.set_setting(conn, sarky_print.REGION_ORDER_SETTING, "")
                db.audit(conn, session["user"]["username"], "setting",
                         sarky_print.REGION_ORDER_SETTING, "", "أبجدي")
                conn.commit()
                message = ("ok", "ترتيب طباعة السركي: المنطقة أبجديًا، ورقم الأداء من الأصغر "
                                 "للأكبر — أي ترتيب يدوي قديم اتلغى.")
            elif action == "upload_limit":
                raw = (request.form.get("max_upload_mb") or "").strip()
                import uploads
                try:
                    value = int(float(raw))
                except (TypeError, ValueError):
                    value = 0
                if value < 1 or value > 4096:
                    message = ("error", "اكتب حد بين 1 و4096 ميجا")
                else:
                    db.set_setting(conn, uploads.SETTING, value)
                    db.audit(conn, session["user"]["username"], "setting", uploads.SETTING,
                             "", str(value))
                    conn.commit()
                    message = ("ok", "أقصى حجم للملف المرفوع بقى %d ميجا" % value)
            elif action == "archive_root":
                db.set_setting(conn, "archive_root", (request.form.get("archive_root") or "").strip())
                db.audit(conn, session["user"]["username"], "setting", "archive_root", "",
                         request.form.get("archive_root") or "")
                conn.commit()
                message = ("ok", "اتحفظ مجلد صور الأكسس الأصلي")
            elif action == "photos_root":
                raw = (request.form.get("photos_root") or "").strip()
                if not raw:
                    db.set_setting(conn, "photos_root", "")
                    db.audit(conn, session["user"]["username"], "setting", "photos_root", "", "")
                    conn.commit()
                    message = ("ok", "رجع مجلد الصور للافتراضي data/photos")
                else:
                    target = raw
                    try:
                        os.makedirs(target, exist_ok=True)
                        ok = os.path.isdir(target)
                    except OSError:
                        ok = False
                    if ok:
                        db.set_setting(conn, "photos_root", target)
                        db.audit(conn, session["user"]["username"], "setting",
                                 "photos_root", "", target)
                        conn.commit()
                        message = ("ok", "مجلد الصور اتحفظ: %s" % target)
                    else:
                        message = ("error", "مش قادر أوصل للمجلد ده أو أنشئه: %s" % raw)
            elif action == "experience_types":
                full = (request.form.get("leave_types") or "").strip()
                half = (request.form.get("leave_half_types") or "").strip()
                db.set_setting(conn, "experience_leave_types", full)
                db.set_setting(conn, "experience_leave_half_types", half)
                db.audit(conn, session["user"]["username"], "setting",
                         "experience_leave_types", "", "full=%s | half=%s" % (full, half))
                conn.commit()
                message = ("ok", "تم حفظ أنواع الإجازات اللي بتعدل بداية الخبرة")
            elif action == "daily_rules":
                import statement as statement_mod
                fields = [
                    ("daily_permit_minutes", "دقائق التصريح"),
                    ("daily_month_threshold", "الحد الشهري للدقائق"),
                    ("daily_grace_minutes", "أقل تقدير للتأخير (دقائق)"),
                ]
                saved, problems = [], []
                for key, label in fields:
                    raw = (request.form.get(key) or "").strip()
                    try:
                        value = float(raw)
                        if value <= 0:
                            raise ValueError
                        db.set_setting(conn, key, str(int(value) if value.is_integer() else value))
                        saved.append(key)
                    except (TypeError, ValueError):
                        problems.append(label)
                for key, label in (("daily_admin_start", "بداية عمل «إداري»"),
                                   ("daily_xy_early_before", "حد الانصراف المبكر قبل التاريخ")):
                    raw = (request.form.get(key) or "").strip()
                    if statement_mod._parse_cfg_time(raw, None) is None:
                        problems.append(label)
                    else:
                        db.set_setting(conn, key, raw)
                        saved.append(key)
                for key, label in (("daily_grace_from", "تاريخ تطبيق حد التأخير"),
                                   ("daily_xy_early_from", "تاريخ قاعدة الانصراف المبكر"),
                                   ("daily_exempt_date", "اليوم المستثنى")):
                    raw = (request.form.get(key) or "").strip()
                    import datefix
                    iso = datefix.to_day(raw) if raw else ""
                    if not iso:
                        problems.append(label)
                    else:
                        db.set_setting(conn, key, iso)
                        saved.append(key)
                db.audit(conn, session["user"]["username"], "setting", "daily_rules", "",
                         " | ".join("%s=%s" % (k, request.form.get(k) or "") for k, _l in fields))
                conn.commit()
                if problems:
                    message = ("error", "القيم دي مش مظبوطة ومسيبناهاش زي ما هي: %s"
                                        % "، ".join(problems))
                else:
                    message = ("ok", "قواعد البيان اليومي اتحفظت (%d بند)" % len(saved))
            elif action == "backup_dest":
                import backup as backup_mod
                raw = (request.form.get("backup_dest") or "").strip()
                if not raw:
                    db.set_setting(conn, "backup_dest", "")
                    db.audit(conn, session["user"]["username"], "setting", "backup_dest", "", "")
                    conn.commit()
                    message = ("ok", "اتشال مجلد النسخ الاحتياطي")
                else:
                    ok, text = backup_mod.check_destination(raw)
                    if ok:
                        db.set_setting(conn, "backup_dest", raw)
                        db.audit(conn, session["user"]["username"], "setting",
                                 "backup_dest", "", raw)
                        conn.commit()
                        message = ("ok", "مجلد النسخ الاحتياطي اتحفظ: %s" % raw)
                    else:
                        message = ("error", text)
            elif action == "backup_auto":
                import backup as backup_mod
                enabled = "1" if (request.form.get("backup_auto") or "").strip() == "1" else "0"
                when = (request.form.get("backup_time") or "").strip() or backup_mod.DEFAULT_TIME
                if not re.fullmatch(r"\d{1,2}:\d{2}", when):
                    message = ("error", "وقت النسخة لازم يكون بالشكل HH:MM — زي 15:00")
                else:
                    db.set_setting(conn, "backup_auto", enabled)
                    db.set_setting(conn, "backup_time", when)
                    db.audit(conn, session["user"]["username"], "setting", "backup_auto", "",
                             "enabled=%s time=%s" % (enabled, when))
                    conn.commit()
                    message = ("ok", "النسخة التلقائية: %s — الساعة %s. مفيش مسح تلقائي لأي نسخة."
                               % ("مفعّلة" if enabled == "1" else "مقفولة", when))
            elif action == "offsite_save":
                import backup as _backup
                path = (request.form.get("offsite_dest") or "").strip()
                db.set_setting(conn, _backup.OFFSITE_SETTING, path)
                db.audit(conn, session["user"]["username"], "setting",
                         _backup.OFFSITE_SETTING, "", path)
                conn.commit()
                message = ("ok", "النسخة الخارجية: %s" % (path if path else "مقفولة (مفيش فولدر)"))
            elif action == "offsite_test":
                import backup as _backup
                path = (request.form.get("offsite_dest") or "").strip() \
                    or _backup.offsite_dest(conn)
                ok_test, note = _backup.test_offsite(path)
                db.audit(conn, session["user"]["username"], "setting", "offsite_test", path,
                         note)
                conn.commit()
                message = ("ok" if ok_test else "error", note)
            elif action == "notifications":
                want = "1" if request.form.get("notify_enabled") == "1" else "0"
                how = request.form.get("notify_mode") or "toast"
                if how not in ("toast", "summary"):
                    how = "toast"
                db.set_setting(conn, notify_mod.SETTING_ENABLED, want)
                db.set_setting(conn, notify_mod.SETTING_MODE, how)
                raw_window = (request.form.get("notify_window_days") or "").strip()
                if raw_window.isdigit() and 1 <= int(raw_window) <= 365:
                    db.set_setting(conn, notify_mod.SETTING_WINDOW, raw_window)
                db.audit(conn, session["user"]["username"], "setting",
                         notify_mod.SETTING_ENABLED, "", "enabled=%s mode=%s" % (want, how))
                conn.commit()
                message = ("ok", "التنبيهات: %s — %s" % (
                    "مفعّلة" if want == "1" else "مقفولة",
                    "تنبيه على الشاشة" if how == "toast" else "ملخص عند فتح البرنامج"))
            elif action == "due_window":
                raw = (request.form.get("due_window_days") or "").strip()
                try:
                    value = int(raw)
                except ValueError:
                    value = 0
                if 1 <= value <= 365:
                    db.set_setting(conn, "due_window_days", str(value))
                    db.audit(conn, session["user"]["username"], "setting", "due_window_days",
                             "", raw)
                    conn.commit()
                    message = ("ok", "تم حفظ نافذة المواعيد: %d يوم" % value)
                else:
                    message = ("error", "عدد الأيام لازم يكون بين 1 و365")
                raw_back = (request.form.get("due_lookback_days") or "").strip()
                if raw_back:
                    try:
                        back = int(raw_back)
                    except ValueError:
                        back = 0
                    if 1 <= back <= 3650:
                        db.set_setting(conn, "due_lookback_days", str(back))
                        db.audit(conn, session["user"]["username"], "setting",
                                 "due_lookback_days", "", raw_back)
                        conn.commit()
                    elif message and message[0] == "ok":
                        message = ("error", "حد الرجوع لازم يكون بين 1 و3650 يوم")
            elif action == "retire_rule":
                rule = request.form.get("retire_rule") or "law"
                rule = "manual" if rule == "manual" else "law"
                raw = (request.form.get("retire_age") or "").strip()
                try:
                    value = int(raw)
                except ValueError:
                    value = 60
                if not 40 <= value <= 80:
                    value = 60
                db.set_setting(conn, "retire_rule", rule)
                db.set_setting(conn, "retire_age", str(value))
                db.audit(conn, session["user"]["username"], "setting", "retire_rule", "", rule)
                conn.commit()
                message = ("ok", "تم حفظ قاعدة المعاش: %s" % (
                    "سن يدوي %d سنة" % value if rule == "manual" else "الجدول القانوني"))
            elif action == "new_database":
                # بدء قاعدة نضيفة: القديمة بتتحفظ باسم فيه التاريخ، والمستخدمين بيترحّلوا
                conn.close()
                saved, fresh = db.start_fresh(app.config["DB_PATH"])
                conn = db.connect(app.config["DB_PATH"])
                db.audit(conn, session["user"]["username"], "new_database", "database", "",
                         "saved=%s" % os.path.basename(saved))
                conn.commit()
                message = ("ok", "قاعدة بيانات جديدة جاهزة. القديمة اتحفظت زي ما هي في: %s — "
                                 "وكل حسابات المستخدمين اتنقلت، فسجّل دخول بنفس كلمة السر. "
                                 "ابدأ الاستيراد بالترتيب: موظفين ← معاملات ← قرارات ← "
                                 "صور ومرفقات ← تفريغي ← بيان يومي." % saved)
            elif action == "app_name":
                db.set_setting(conn, "app_name", request.form.get("app_name") or "الأرشيف الإلكتروني")
                conn.commit()
                message = ("ok", "تم الحفظ")
            elif action == "user":
                username = (request.form.get("username") or "").strip()
                password = request.form.get("password") or ""
                role = request.form.get("role") or "user"
                if username and len(password) >= 6:
                    try:
                        conn.execute(
                            "INSERT INTO users(username,password_hash,role,full_name,created_at) VALUES(?,?,?,?,?)",
                            (username, db.hash_password(password), role, username, db.now()))
                        conn.commit()
                        message = ("ok", "تمت إضافة المستخدم")
                    except Exception:
                        message = ("error", "اسم المستخدم موجود بالفعل")
                else:
                    message = ("error", "اسم المستخدم مطلوب وكلمة السر 6 حروف على الأقل")
        users = conn.execute("SELECT id, username, role, full_name, active FROM users").fetchall()
        app_name = db.get_setting(conn, "app_name", "الأرشيف الإلكتروني")
        full_years = db.get_setting(conn, "promo_full_years", "0") == "1"
        retire_age = db.get_setting(conn, "retire_age", "60")
        retire_rule = db.get_setting(conn, "retire_rule", "law")
        due_window_days = db.get_setting(conn, "due_window_days", "30")
        due_lookback_days = db.get_setting(conn, "due_lookback_days", "90")
        import experience as experience_mod
        import views_employees as employees_mod
        full_types_raw = db.get_setting(conn, "experience_leave_types",
                                        experience_mod.FULL_LEAVE_DEFAULT) or ""
        half_types_raw = db.get_setting(conn, "experience_leave_half_types",
                                        experience_mod.HALF_LEAVE_DEFAULT) or ""
        import uploads as uploads_mod
        import pdf_fonts
        import sarky_print
        upload_limit_mb = uploads_mod.limit_mb(conn)
        region_order_value = ", ".join(sarky_print.region_order(conn))
        report_font_value = pdf_fonts.setting_value()
        report_font_family = pdf_fonts.resolve(report_font_value)[2]
        font_choices = pdf_fonts.bundled()
        photos_root_value = db.get_setting(conn, "photos_root", "") or ""
        archive_root_value = db.get_setting(conn, "archive_root", "") or ""
        photos_root_hint = employees_mod.display_path(db.photos_root(conn))
        photos_root_ready = os.path.isdir(db.photos_root(conn))
        import backup as backup_mod
        backup_dest = backup_mod.destination(conn)
        backup_ready, backup_note = (backup_mod.check_destination(backup_dest)
                                     if backup_dest else (False, "ما فيش مجلد مختار"))
        backup_status = backup_mod.status(conn)
        daily_rules = {key: (db.get_setting(conn, key, "") or "")
                       for key in ("daily_permit_minutes", "daily_month_threshold",
                                   "daily_grace_minutes", "daily_grace_from",
                                   "daily_admin_start", "daily_xy_early_from",
                                   "daily_xy_early_before", "daily_exempt_date")}
        offsite = backup_mod.offsite_state(conn)
        notify_values = {"enabled": notify_mod.enabled(conn), "mode": notify_mod.mode(conn),
                         "window": notify_mod.window_days(conn)}
        conn.close()
        return render_template("settings.html", users=users, app_name=app_name,
                               full_years=full_years, message=message,
                               retire_age=retire_age, retire_rule=retire_rule,
                               due_window_days=due_window_days,
                               due_lookback_days=due_lookback_days,
                               backup_dest=backup_dest, backup_ready=backup_ready,
                               backup_status=backup_status,
                               backup_note=backup_note, full_types_raw=full_types_raw,
                               half_types_raw=half_types_raw,
                               photos_root_value=photos_root_value,
                               archive_root_value=archive_root_value,
                               photos_root_hint=photos_root_hint,
                               photos_root_ready=photos_root_ready,
                               upload_limit_mb=upload_limit_mb,
                               region_order_value=region_order_value,
                               region_order_default=", ".join(
                                   sarky_print.DEFAULT_REGION_ORDER),
                               daily_rules=daily_rules,
                               report_font_value=report_font_value,
                               report_font_family=report_font_family,
                               font_choices=font_choices,
                               offsite=offsite,
                               notify_enabled=notify_values["enabled"],
                               notify_mode=notify_values["mode"],
                               notify_window_days=notify_values["window"],
                               notify_on_windows=notify_mod.is_windows())

    # ===== النسخة الاحتياطية التلقائية =====
    # يومية في الوقت المختار + قبل كل استيراد/حذف/اعتماد. ما بتوقفش الشاشة لو فشلت.
    BACKUP_ACTIONS = re.compile(r"/(delete|bulk-delete|approve|unapprove)(/|$)|/import", re.I)
    _backup_clock = {"at": 0.0}

    def _backup_run(kind, now):
        import backup as backup_mod
        conn = db.connect(app.config["DB_PATH"])
        try:
            root = db.attachments_root(conn)
            if kind == "daily":
                due, _settings = backup_mod.is_due(conn, now)
                if not due:
                    return None
                return backup_mod.run_auto(conn, app.config["DB_PATH"], root, now, kind="daily")
            return backup_mod.before_action(conn, app.config["DB_PATH"], root, kind, now)
        finally:
            conn.close()

    @app.before_request
    def _auto_backup():
        if request.path.startswith("/static"):
            return
        if not app.config.get("AUTO_BACKUP", True):
            return
        forced = app.config.get("AUTO_BACKUP_FORCE")
        if not forced and (app.config.get("TESTING")
                           or str(app.config["DB_PATH"]).startswith(tempfile.gettempdir())):
            return                             # قاعدة تجريبية: مفيش نسخ احتياطي
        now = datetime.now()
        try:
            if request.method == "POST" and BACKUP_ACTIONS.search(request.path):
                report = _backup_run(request.path.strip("/")[:80], now)
                if report and not report.get("ok"):
                    flash("النسخة الاحتياطية قبل العملية ما تمتش: %s — العملية اتنفذت زي ما هي."
                          % report.get("message", ""), "error")
                return
            if now.timestamp() - _backup_clock["at"] < app.config.get("BACKUP_CHECK_SECONDS", 60):
                return
            _backup_clock["at"] = now.timestamp()
            report = _backup_run("daily", now)
            if report and not report.get("ok"):
                flash("النسخة الاحتياطية اليومية ما تمتش: %s" % report.get("message", ""), "error")
        except Exception:                      # noqa: BLE001 — النسخة ما توقفش البرنامج
            app.logger.exception("auto backup failed")

    @app.route("/backup")
    def backup():
        buf = io.BytesIO()
        stamp = datetime.now().strftime("%Y%m%d-%H%M")
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
            zf.write(app.config["DB_PATH"], "data/archive.db")
            _conn = db.connect(app.config["DB_PATH"])
            try:
                files_dir = db.attachments_root(_conn)
            finally:
                _conn.close()
            if os.path.isdir(files_dir):
                for root, _dirs, names in os.walk(files_dir):
                    for name in names:
                        full = os.path.join(root, name)
                        zf.write(full, os.path.join("data/files", os.path.relpath(full, files_dir)))
        buf.seek(0)
        return send_file(buf, mimetype="application/zip", as_attachment=True,
                         download_name="archive-backup-%s.zip" % stamp)

    @app.route("/backup/external", methods=["POST"])
    def backup_external():
        """نسخة احتياطية لمجلد مختار: قاعدة بيانات بتاريخ + مرفقات متزايدة."""
        import backup as backup_mod
        conn = db.connect(app.config["DB_PATH"])
        try:
            dest = (request.form.get("dest") or backup_mod.destination(conn) or "").strip()
            root = db.attachments_root(conn)
        finally:
            conn.close()
        report = backup_mod.run(app.config["DB_PATH"], dest, root)
        backup_mod.append_log(os.path.join(os.path.dirname(app.config["DB_PATH"]),
                                          "backup.log"), report)
        lines = backup_mod.summary_lines(report)
        flash(" · ".join(lines), "ok" if report.get("ok") else "error")
        return render_template("backup_report.html", report=report, lines=lines,
                               today=db.today_cairo())

    @app.route("/help")
    def help_page():
        conn = db.connect(app.config["DB_PATH"])
        app_name = db.get_setting(conn, "app_name", "الأرشيف الإلكتروني")
        conn.close()
        return render_template("help.html", app_name=app_name, rules=PROMOTION_RULES_TEXT,
                               today=date.today().isoformat())

    # أسماء حقول التاريخ في كل الشاشات: date / from_date / to_date / from / to / start / end
    DATE_FIELD = re.compile(r"(^date|date$|_from$|_to$|^from$|^to$|^start$|^end$|_at$)", re.I)

    @app.before_request
    def _normalize_date_fields():
        """حقول التاريخ بتيجي من الشاشة يوم/شهر/سنة أو أرقام متتالية — بنخزنها ISO."""
        import textnorm
        from werkzeug.datastructures import ImmutableMultiDict
        if request.method in ("GET", "POST", "PUT", "PATCH"):
            for store_name in ("form", "args"):
                store = getattr(request, store_name, None)
                if not store:
                    continue
                items = []
                touched = False
                for key, value in store.items(multi=True):
                    if isinstance(value, str) and value and DATE_FIELD.search(key):
                        fixed = textnorm.date_only(value)
                        if fixed != value:
                            touched = True
                        value = fixed
                    items.append((key, value))
                if touched:
                    try:
                        request.__dict__[store_name] = ImmutableMultiDict(items)
                    except Exception:            # noqa: BLE001 — نسخة werkzeug مختلفة
                        pass

    @app.before_request
    def _track_connections():
        """كل اتصال بيتفتح في الطلب بيتسجّل، عشان يتقفل في الآخر مهما حصل."""
        g.open_connections = []

    @app.teardown_appcontext
    def _close_leftover_connections(error=None):
        """أي اتصال فضل مفتوح بعد الطلب بيتقفل هنا — مفيش اتصال بيسدّ الكتابة."""
        for conn in list(getattr(g, "open_connections", []) or []):
            try:
                conn.close()
            except Exception:              # noqa: BLE001
                pass
        try:
            g.open_connections = []
        except Exception:                  # noqa: BLE001
            pass

    @app.errorhandler(sqlite3.OperationalError)
    def _database_locked(error):
        """قفل قاعدة البيانات: رسالة بسيطة بالسبب والحل بدل نص تقني أو صفحة خطأ."""
        import db as db_mod
        if not db_mod.is_lock_error(error):
            raise error
        app.logger.warning("database lock: %s", error)
        db_mod.log_lock("handler: %s %s" % (request.method, request.path),
                        app.config.get("DB_PATH"))
        try:
            flash(db_mod.LOCK_MESSAGE, "error")
        except Exception:                 # noqa: BLE001 — خارج سياق الطلب
            pass
        back = request.referrer or "/"
        if not back.startswith("/"):
            back = "/"
        return redirect(back)

    @app.template_filter("day")
    def _day(value):
        """أي تاريخ في الشاشة بيتعرض ٢٢/١٢/٢٠٢٦ — نفس التنسيق في كل الشاشات."""
        import datefix
        return datefix.display(value)

    @app.template_filter("num")
    def _num(value):
        """أرقام الشاشات: الصحيح من غير كسر عشري، والكسر بكسره، بأرقام عربية-هندية."""
        import textnorm
        return textnorm.number(value)

    @app.template_filter("ar")
    def _ar(value):
        """أرقام عربية-هندية للعدادات والإحصائيات على الشاشة (١٢٣)."""
        import textnorm
        return textnorm.arabic_digits(value)

    @app.template_filter("size")
    def _size(value):
        """أحجام الملفات: 12.3 ميجا / 940 كيلو — بأرقام عربية-هندية."""
        import backup
        return backup.human_size(value)

    @app.template_filter("ltr")
    def _ltr(value):
        """يلف القيم اللاتينية/التواريخ بعلامات اتجاه حتى لا يقلبها RTL."""
        if value is None or value == "":
            return ""
        return "\u200e%s\u200e" % value

    @app.route("/notifications/dismiss", methods=["POST"])
    def notifications_dismiss():
        """«تم الاطلاع» على شريط التنبيهات اللي جوه البرنامج."""
        conn = db.connect(app.config["DB_PATH"])
        notify_mod.dismiss_inbox(conn)
        conn.close()
        return redirect(request.form.get("next") or url_for("dashboard"))

    @app.route("/notifications/test", methods=["POST"])
    def notifications_test():
        """زرار تجربة في الإعدادات: يعرض تنبيه دلوقتي ويقول النتيجة."""
        conn = db.connect(app.config["DB_PATH"])
        result = notify_mod.run(conn, app_url=request.host_url, force=True)
        conn.close()
        if result.get("sent"):
            where = {"toast": "تنبيه ويندوز", "inbox": "صندوق التنبيهات داخل البرنامج",
                     "summary": "ملخص"}.get(result.get("channel"), result.get("channel") or "")
            flash("اتعرض تنبيه لـ%d عنصر (%s)" % (result["sent"], where), "ok")
        else:
            flash("مفيش تنبيه اتبعت: %s" % (result.get("skipped") or "مفيش عناصر مستحقة"), "error")
        return redirect(url_for("settings"))

    def _notify_startup():
        """ملخص عند الفتح (الوضع التاني) — مرة واحدة في اليوم لكل عنصر."""
        conn = db.connect(app.config["DB_PATH"])
        try:
            if notify_mod.enabled(conn) and notify_mod.mode(conn) == "summary":
                notify_mod.launch_summary(conn)
        except Exception:                          # noqa: BLE001 — التنبيه ما يوقفش البرنامج
            pass
        finally:
            conn.close()

    def _offsite_loop():
        """خيط خلفي: يعيد محاولة النسخة الخارجية المعلّقة لحد ما الفولدر يرجع."""
        import threading
        import time

        def worker():
            while True:
                conn = None
                try:
                    conn = db.connect(app.config["DB_PATH"])
                    import backup as backup_mod_inner
                    if backup_mod_inner.offsite_dest(conn):
                        backup_mod_inner.retry_offsite(conn)
                except Exception:              # noqa: BLE001 — ما يوقفش البرنامج
                    pass
                finally:
                    if conn is not None:
                        conn.close()
                time.sleep(10 * 60)

        thread = threading.Thread(target=worker, name="offsite-loop", daemon=True)
        thread.start()

    def _notify_loop():
        """خيط خلفي على ويندوز: كل فترة يعرض اللي مستحق، من غير ما يزعّج."""
        import threading
        import time

        def worker():
            while True:
                conn = None
                try:
                    conn = db.connect(app.config["DB_PATH"])
                    if notify_mod.enabled(conn) and notify_mod.mode(conn) == "toast":
                        notify_mod.run(conn, app_url="http://127.0.0.1:5000")
                    minutes = notify_mod.interval_minutes(conn)
                except Exception:                  # noqa: BLE001
                    minutes = notify_mod.DEFAULT_INTERVAL
                finally:
                    if conn is not None:
                        conn.close()
                time.sleep(max(5, minutes) * 60)

        thread = threading.Thread(target=worker, name="notify-loop", daemon=True)
        thread.start()

    if not app.config.get("TESTING"):
        try:
            _notify_startup()
        except Exception:                          # noqa: BLE001
            pass
        if notify_mod.is_windows():
            try:
                _notify_loop()
            except Exception:                      # noqa: BLE001
                pass
        try:
            _offsite_loop()
        except Exception:                          # noqa: BLE001
            pass

    @app.context_processor
    def inject_globals():
        user = session.get("user") or {}
        app_name = "الأرشيف الإلكتروني"
        try:
            conn = db.connect(app.config["DB_PATH"])
            app_name = db.get_setting(conn, "app_name", app_name)
            conn.close()
        except Exception:
            pass
        inbox = []
        try:
            conn = db.connect(app.config["DB_PATH"])
            inbox = notify_mod.inbox_items(conn)
            conn.close()
        except Exception:                          # noqa: BLE001
            inbox = []
        return {"current_user": session.get("user"), "now": datetime.now(), "app_name": app_name,
                "notify_inbox": inbox,
                "can_edit": user.get("role") != "viewer",
                "can_modify": permissions_mod.can_modify(user.get("role")),
                "is_add_only": permissions_mod.is_add_only(user.get("role")),
                "add_only_badge": permissions_mod.ADD_ONLY_BADGE,
                "is_viewer": user.get("role") == "viewer"}

    return app


app = create_app()

if __name__ == "__main__":
    import single_instance
    ok, message = single_instance.acquire(app.config["DB_PATH"])
    if not ok:
        print("")
        print("[!] " + message)
        print("")
        raise SystemExit(1)
    app.run(host="127.0.0.1", port=5000, debug=False)
