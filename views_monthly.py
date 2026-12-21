"""حساب الملخص الشهري لدفعة بيان يومي.

شاشة «الملخص الشهري» اتشالت من المنيو والمسارات بناءً على طلب المستخدم (ديسمبر 2026).
الحساب نفسه فضل هنا لأن شاشة «مراجعة المتغيرات الشهرية» (views_differences) بتستخدمه،
وبيانات البيان اليومي ما اتغيّرتش.
"""
from flask import Blueprint, current_app

import db
import monthly
from views_statement import _attendance_for, _cfg

bp = Blueprint("monthly", __name__)   # مفيش مسارات: الشاشة اتشالت

SUMMARY_COLUMNS = [
    ("employee_code", "رقم الأداء"), ("employee_name", "الاسم"), ("days", "الأيام"),
    ("late_minutes", "دقائق التأخير"), ("permit_minutes", "دقائق التصاريح"),
    ("total_minutes", "الإجمالي"), ("over_threshold", "تجاوز 240"),
    ("friday_hours", "ساعات الجمعة"), ("ot_135", "إضافي 135%"), ("ot_170", "إضافي 170%"),
    ("overtime_total", "إجمالي الإضافي"), ("drinks", "المشروبات"), ("categories", "الفئات"),
    ("transport", "بدل الانتقال"), ("hours_deduction", "خصم الساعات"),
    ("count_اعتيادي", "اعتيادي"), ("count_عارضة", "عارضة"), ("count_مرضي", "مرضي"),
    ("count_بدل راحة", "بدل راحة"), ("count_بدل عطلة", "بدل عطلة"), ("count_اصابة عمل", "اصابة عمل"),
    ("count_غياب بدون اذن", "غياب بدون اذن"), ("meals_allowance", "بدل الوجبات"),
]


def _connect():
    return db.connect(current_app.config["DB_PATH"])


def _special_hours(conn, code, work_date=None):
    """ساعات خاصة من قرار «ساعات خاصة» الساري في التاريخ ده.

    جدول special_hours القديم مش مستخدم هنا: المصدر قرارات المستخدم نفسه.
    """
    day = str(work_date or "")[:10]
    if not day:
        return None
    row = conn.execute(
        "SELECT hours FROM decisions WHERE employee_code=? AND TRIM(decision_type)='ساعات خاصة'"
        " AND (from_date IS NULL OR TRIM(from_date)='' OR substr(from_date,1,10)<=?)"
        " AND (to_date IS NULL OR TRIM(to_date)='' OR substr(to_date,1,10)>=?)"
        " ORDER BY substr(from_date,1,10) DESC, id DESC LIMIT 1", (code, day, day)).fetchone()
    if row is None or row["hours"] in (None, ""):
        return None
    try:
        return float(row["hours"])
    except (TypeError, ValueError):
        return None


def compute_summary(conn, batch_id):
    cfg = _cfg(conn)
    rows = conn.execute("SELECT * FROM daily_rows WHERE batch_id=?", (batch_id,)).fetchall()
    days = []
    for row in rows:
        data = dict(row)
        work_date = (data.get("approved_in") or "")[:10]
        attendance = _attendance_for(conn, data["employee_code"], work_date)
        day = monthly.compute_day(data, attendance, cfg,
                                  special_hours_ref=_special_hours(conn, data["employee_code"],
                                                                   work_date))
        day["employee_code"] = data["employee_code"]
        day["employee_name"] = data["employee_name"]
        days.append(day)
    return monthly.summarize(days, cfg)
