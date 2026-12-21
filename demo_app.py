"""نسخة عرض للموبايل — بيانات وهمية فقط، قراءة فقط، بدون مسار إنشاء مدير.

تشغيل محلي:
    DEMO_USER=demo DEMO_PASSWORD='...' SECRET_KEY='...' python demo_app.py
على استضافة:
    gunicorn demo_app:application --bind 0.0.0.0:$PORT --workers 1 --threads 4

قواعد الأمان المطبَّقة هنا:
- لا تُقرأ قاعدة بيانات العمل إطلاقًا: القاعدة تُبنى في مجلد مؤقت من `demo_seed` عند كل إقلاع.
- لا يوجد مسار `/setup`: أي طلب عليه يرجع 404، ولا يمكن إنشاء مدير على النسخة المنشورة.
- كل جلسة تُجبَر على دور «viewer» (قراءة فقط) مهما كان الدور في القاعدة.
- كلمة سر العرض ومفتاح الجلسة من متغيرات البيئة فقط، ولا توجد قيمة افتراضية في الكود.
- تنزيلات الملفات والتصدير والنسخ الاحتياطي والإعدادات محجوبة (نفس حارس دور المتابعة).
- رؤوس أمان + كوكي جلسة Secure + حد لمحاولات الدخول + robots.txt يمنع الفهرسة.
"""
import os
import sys
import time
from collections import defaultdict, deque

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

from flask import abort, redirect, request, session, url_for  # noqa: E402

import db  # noqa: E402
import demo_seed  # noqa: E402

DEMO_DATA_DIR = os.environ.get("DEMO_DATA_DIR") or "/tmp/archive-demo"
DEMO_DB = os.path.join(DEMO_DATA_DIR, "demo.db")
DEMO_USER = (os.environ.get("DEMO_USER") or "demo").strip()
DEMO_PASSWORD = os.environ.get("DEMO_PASSWORD") or ""

db.DATA_DIR = DEMO_DATA_DIR
db.DB_PATH = DEMO_DB
db.FILES_DIR = os.path.join(DEMO_DATA_DIR, "files")
os.makedirs(DEMO_DATA_DIR, exist_ok=True)
os.makedirs(db.FILES_DIR, exist_ok=True)

if not DEMO_PASSWORD or len(DEMO_PASSWORD) < 10:
    raise SystemExit("DEMO_PASSWORD مطلوب (10 أحرف على الأقل). لا توجد كلمة سر افتراضية.")
if not os.environ.get("SECRET_KEY"):
    raise SystemExit("SECRET_KEY مطلوب في متغيرات البيئة. لا يوجد مفتاح ثابت في الكود.")

db.init_db(DEMO_DB)
_conn = db.connect(DEMO_DB)
demo_seed.seed(_conn)
demo_seed.create_demo_user(_conn, DEMO_USER, DEMO_PASSWORD)
_conn.close()

import app as appmod  # noqa: E402

application = appmod.create_app(DEMO_DB)
application.config.update(
    SESSION_COOKIE_SECURE=True,
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    PERMANENT_SESSION_LIFETIME=3600,
    PREFERRED_URL_SCHEME="https",
)

application.jinja_env.globals["demo_mode"] = True

_ATTEMPTS = defaultdict(deque)
_WINDOW_SECONDS = 600
_MAX_ATTEMPTS = 10


def _client_ip():
    forwarded = request.headers.get("X-Forwarded-For", "")
    return (forwarded.split(",")[0].strip() or request.remote_addr or "unknown")


@application.before_request
def _demo_guard():
    path = request.path.rstrip("/") or "/"
    if path == "/robots.txt":
        return "User-agent: *\nDisallow: /\n", 200, {"Content-Type": "text/plain; charset=utf-8"}
    if path == "/setup":
        abort(404)
    # صفحات نماذج الكتابة لا تُفتح أصلًا على نسخة العرض
    if any(part in path for part in ("/new", "/edit", "/delete", "/import", "/answer", "/add")):
        abort(404)
    if path == "/login" and request.method == "POST":
        attempts = _ATTEMPTS[_client_ip()]
        now = time.time()
        while attempts and now - attempts[0] > _WINDOW_SECONDS:
            attempts.popleft()
        if len(attempts) >= _MAX_ATTEMPTS:
            abort(429)
    user = session.get("user")
    if user and user.get("role") != "viewer":
        session.clear()
        return redirect(url_for("login"))
    return None


# اجعل حارس العرض أول حارس يعمل (قبل حارس تسجيل الدخول في التطبيق)
_funcs = application.before_request_funcs.get(None) or []
if _demo_guard in _funcs:
    _funcs.remove(_demo_guard)
    _funcs.insert(0, _demo_guard)
    application.before_request_funcs[None] = _funcs


@application.after_request
def _count_failed_login(response):
    """تُحسب المحاولات الفاشلة فقط، فلا يُقفل الحساب على دخول ناجح."""
    if request.path.rstrip("/") == "/login" and request.method == "POST" and response.status_code == 200:
        attempts = _ATTEMPTS[_client_ip()]
        attempts.append(time.time())
        while len(attempts) > _MAX_ATTEMPTS * 2:
            attempts.popleft()
    return response


@application.after_request
def _security_headers(response):
    response.headers["X-Content-Type-Options"] = "nosniff"
    response.headers["X-Frame-Options"] = "DENY"
    response.headers["Referrer-Policy"] = "no-referrer"
    response.headers["Strict-Transport-Security"] = "max-age=31536000; includeSubDomains"
    response.headers["Content-Security-Policy"] = (
        "default-src 'self'; style-src 'self' 'unsafe-inline'; img-src 'self' data:;"
        " form-action 'self'; frame-ancestors 'none'")
    response.headers["Cache-Control"] = "no-store"
    return response


@application.route("/demo")
def demo_about():
    return ("نسخة عرض ببيانات وهمية — قراءة فقط. لا تحتوي أي بيانات موظفين حقيقية.", 200,
            {"Content-Type": "text/plain; charset=utf-8"})


if __name__ == "__main__":
    port = int(os.environ.get("PORT") or 5000)
    application.run(host="0.0.0.0", port=port, debug=False)
