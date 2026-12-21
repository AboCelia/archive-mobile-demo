"""الملخص الشهري ومقارنة الشهرين — منقول من «qur_one» و«qur_two» في ملف Access.

qur_one: يحسب لكل صف يومي: التأخير بالدقائق، تحويل التصاريح، ساعات الجمعة،
الإضافي 135% و170%، البدلات اليومية، وخصم الساعات.
qur_two: يجمعها لكل موظف في الشهر: تصاريح/دقائق، حد 240، ساعات الجمعة، الإضافي،
وعدد أيام كل نوع متغير (A/p/s/e/ee/i).

الثوابت القابلة للتعديل: 120 دقيقة للتصريح، 240 دقيقة، 30 دقيقة، 2:30 ساعات
الإضافي، ونسب 1.35 و1.7.
"""
import re

import db
from datetime import datetime, time, timedelta

import statement
import worktime

DEFAULT_CFG = {
    "daily_permit_minutes": "120",
    "daily_month_threshold": "240",
    "daily_grace_minutes": "30",
    "daily_grace_from": "2026-07-01",
    "daily_admin_start": "10:00",
    "monthly_ot_split_hours": "2.5",
    "monthly_ot_rate_135": "1.35",
    "monthly_ot_rate_170": "1.7",
    "monthly_mission_note": "تكليف",
    "monthly_female_exception_date": "2025-02-27",
}

VARIABLE_DAYS = {"A": "اعتيادي", "p": "عارضة", "s": "مرضي", "e": "بدل راحة",
                 "ee": "بدل عطلة", "i": "اصابة عمل", "w": "غياب بدون اذن"}


def _like(text, pattern):
    return statement._like(text, pattern)


def _to_time(value):
    if value in (None, ""):
        return None
    if isinstance(value, time):
        return value
    dt = statement._to_dt(value)
    return dt.time() if dt else None


def _cfg_get(cfg, key):
    return (cfg or {}).get(key, DEFAULT_CFG.get(key))


def _hours(value):
    """الإضافي في الملف مسجل كساعات؛ لو جاء بصيغة وقت نحوّله لساعات."""
    if value in (None, ""):
        return 0.0
    if isinstance(value, str) and ":" in value:
        try:
            h, m, *rest = value.split(":")
            return int(h) + int(m) / 60.0
        except ValueError:
            return 0.0
    try:
        return float(value)
    except (TypeError, ValueError):
        return 0.0


def compute_day(row, attendance=None, cfg=None, special_hours_ref=None):
    """يحسب القيم اليومية كما في qur_one."""
    attendance = attendance or {}
    cfg = cfg or {}
    permit_factor = float(_cfg_get(cfg, "daily_permit_minutes") or 120)
    grace = float(_cfg_get(cfg, "daily_grace_minutes") or 30)
    grace_from = statement._parse_cfg_date(_cfg_get(cfg, "daily_grace_from"), datetime(2026, 7, 1).date())
    admin_start = statement._parse_cfg_time(_cfg_get(cfg, "daily_admin_start"), time(10, 0))
    ot_split = float(_cfg_get(cfg, "monthly_ot_split_hours") or 2.5)
    rate_135 = float(_cfg_get(cfg, "monthly_ot_rate_135") or 1.35)
    rate_170 = float(_cfg_get(cfg, "monthly_ot_rate_170") or 1.7)
    mission_note = str(_cfg_get(cfg, "monthly_mission_note") or "تكليف")
    female_exception = statement._parse_cfg_date(_cfg_get(cfg, "monthly_female_exception_date"),
                                                 datetime(2025, 2, 27).date())

    variable = (row.get("variable") or "").strip()
    permits = float(row.get("permits") or 0)
    overtime = _hours(row.get("overtime"))
    # العمود الخام «الاضافي» يُستخدم في قاعدة بدل وجبات الجمعة (>= 8) كما في qur_one
    try:
        overtime_days = float(row.get("overtime_days") or 0)
    except (TypeError, ValueError):
        overtime_days = 0.0
    distance = float(row.get("distance") or 0)
    approved_in = statement._to_dt(row.get("approved_in"))
    work_date = approved_in.date() if approved_in else None
    fp_in = statement._to_dt(row.get("fp_in"))
    fp_out = statement._to_dt(row.get("fp_out"))
    # Access يقرأ الملاحظات من جدول البيان نفسه (bain_eaomy.ملاحظات) فقط
    note = (row.get("note") or "").strip()

    check_in = _to_time(attendance.get("check_in"))
    check_out = _to_time(attendance.get("check_out"))
    religion = (attendance.get("religion") or "").strip()
    site = (attendance.get("site") or "").strip()
    gender = (attendance.get("gender") or "").strip()
    # ساعات خاصة: من جدول الساعات الخاصة (كما في qur_one) وإلا من قيمة الصف
    if special_hours_ref is not None:
        special_hours = float(special_hours_ref or 0)
    else:
        special_hours = float(row.get("special_hours") or 0)

    weekday = statement.access_weekday(work_date) if work_date else 0
    is_weekend = weekday in (6, 7)

    # بداية العمل: نفس الدالة المشتركة اللي بيستخدمها مسار المراجعة
    sched_in = worktime.scheduled_start(check_in, work_date, religion, site, admin_start,
                                        weekday_of=statement.access_weekday)
    sched_out = None
    if check_out is not None:
        sched_out = (datetime.combine(datetime(1899, 12, 30).date(), check_out)
                     - timedelta(hours=special_hours)).time()

    # نفس اصطلاح Access: المقارنة بين أوقات على يوم الصفر
    sched_in_dt = datetime.combine(statement.ZERO_DATE, sched_in) if sched_in else None
    sched_out_dt = datetime.combine(statement.ZERO_DATE, sched_out) if sched_out else None
    if fp_in is not None:
        fp_in = datetime.combine(statement.ZERO_DATE, fp_in.time())
    if fp_out is not None:
        fp_out = datetime.combine(statement.ZERO_DATE, fp_out.time())

    # التأخير بالدقائق
    late_minutes = 0.0
    if not is_weekend and worktime.counts_lateness(variable) \
            and fp_in and sched_in_dt and fp_in > sched_in_dt:
        minutes = (fp_in - sched_in_dt).total_seconds() / 60.0
        if work_date >= grace_from and minutes < grace:
            late_minutes = grace
        else:
            late_minutes = round(minutes)

    # الإضافي 135% و170%
    ot_135 = ot_170 = 0.0
    if not is_weekend and note:
        if overtime <= ot_split:
            ot_135 = overtime * rate_135
        else:
            ot_135 = ot_split * rate_135
            ot_170 = (overtime - ot_split) * rate_170

    # ساعات الجمعة (تكليف)
    friday_hours = 0.0
    if is_weekend and note == mission_note and fp_in and fp_out:
        friday_hours = round((fp_out - fp_in).total_seconds() / 3600.0, 3)

    # المشروبات
    drinks = 0
    if not is_weekend and (_like(variable, "*x*") or _like(variable, "*B*") or _like(variable, "*v*")) \
            and not _like(variable, ".B") and not _like(variable, "H-X"):
        drinks = 1

    # الفئات (مأموريات)
    categories = 2 if (_like(variable, "*B*") and distance >= 1) else 0

    # بدل الانتقال (أربعة مكوّنات كما في qur_one)
    transport_1 = 1 if ((_like(variable, "X*") or _like(variable, "*X") or _like(variable, "yX*"))
                        and distance >= 1 and not (_like(variable, "XVX") or _like(variable, "XBX")
                                                   or _like(variable, "YXBX"))) else 0
    transport_2 = 2 if (_like(variable, "v") and distance >= 1) else 0
    transport_xb = 1 if (_like(variable, "yX.*") or _like(variable, "X.*")
                         or _like(variable, "xw") or _like(variable, "wx")) else 0
    transport_wz = 2 if any(_like(variable, p) for p in
                            ("-", ".B", "I", "W", "C", "Z", "N", "HH", "M", "ss", "S")) else 0
    transport = transport_1 + transport_2 + transport_xb + transport_wz

    # خصم الساعات — كما في qur_one
    hours_deduction = 0.0
    no_deduction_vars = any(_like(variable, p) for p in ("xy", "XX", "B", "v", "xv", ".v", "yxv"))
    exempt_day = statement._parse_cfg_date(_cfg_get(cfg, "daily_exempt_date"), datetime(2026, 4, 2).date())
    # Access يقارن خروج البصمة بانصراف الحضور الأصلي (قبل خصم الساعات الخاصة)
    raw_out_dt = datetime.combine(statement.ZERO_DATE, check_out) if check_out else None
    if fp_out and raw_out_dt and fp_out >= raw_out_dt:
        hours_deduction = 0.0
    elif special_hours > 0 and no_deduction_vars:
        hours_deduction = 0.0
    elif work_date == exempt_day:
        hours_deduction = 0.0
    elif special_hours > 0 and drinks >= 1:
        hours_deduction = drinks * special_hours

    # استثناء 27/2/2025 للإناث في موقع إداري
    early_override = bool(work_date == female_exception and "انث" in gender and "اداري" in site)

    # بدل الوجبات كما في qur_one: للجمعة عند 8 ساعات أو إضافي 8، ولغير الجمعة عند إضافي > 2:29
    if is_weekend:
        meals_friday = 1 if (friday_hours >= 8 or overtime_days >= 8) else 0
        meals_normal = 0
    else:
        meals_friday = 0
        meals_normal = 1 if overtime > (2 + 29 / 60.0) else 0

    return {
        "work_date": work_date.isoformat() if work_date else "",
        "variable": variable,
        "late_minutes": late_minutes,
        "permit_minutes": permits * permit_factor,
        "overtime": overtime,
        "ot_135": round(ot_135, 3),
        "ot_170": round(ot_170, 3),
        "friday_hours": friday_hours,
        "drinks": drinks,
        "categories": categories,
        "transport": transport,
        "transport_1": transport_1,
        "transport_2": transport_2,
        "transport_xb": transport_xb,
        "transport_wz": transport_wz,
        "scheduled_in": sched_in.strftime("%H:%M") if sched_in else "",
        "scheduled_out": sched_out.strftime("%H:%M") if sched_out else "",
        "hours_deduction": round(hours_deduction, 3),
        "meals_friday": meals_friday,
        "meals_normal": meals_normal,
        "has_note": 1 if note else 0,
        "review_late": int(bool(_like(variable, "y*") and fp_in and sched_in_dt
                                and fp_in <= sched_in_dt)),
        "is_weekend": int(is_weekend),
        "early_override": int(early_override),
    }


def summarize(days, cfg=None):
    """تجميع شهري لكل موظف (qur_two)."""
    threshold = float(_cfg_get(cfg, "daily_month_threshold") or 240)
    per_employee = {}
    for day in days:
        code = day.get("employee_code") or ""
        bucket = per_employee.setdefault(code, {
            "employee_code": code, "employee_name": day.get("employee_name", ""),
            "days": 0, "late_minutes": 0.0, "permit_minutes": 0.0, "ot_135": 0.0, "ot_170": 0.0,
            "friday_hours": 0.0, "drinks": 0, "categories": 0, "transport": 0,
            "hours_deduction": 0.0, "review_late": 0, "meals_allowance": 0, "notes_count": 0,
        })
        bucket["days"] += 1
        bucket["late_minutes"] += day["late_minutes"]
        bucket["permit_minutes"] += day["permit_minutes"]
        bucket["ot_135"] += day["ot_135"]
        bucket["ot_170"] += day["ot_170"]
        bucket["friday_hours"] += day["friday_hours"]
        bucket["drinks"] += day["drinks"]
        bucket["categories"] += day["categories"]
        bucket["transport"] += day["transport"]
        bucket["hours_deduction"] += day["hours_deduction"]
        bucket["review_late"] += day["review_late"]
        bucket["meals_allowance"] += day.get("meals_friday", 0) + day.get("meals_normal", 0)
        bucket["notes_count"] += day.get("has_note", 0)
        for code_key, field in VARIABLE_DAYS.items():
            if (day.get("variable") or "").strip().lower() == code_key.lower():
                bucket.setdefault("count_" + field, 0)
                bucket["count_" + field] += 1
    for bucket in per_employee.values():
        bucket["total_minutes"] = bucket["late_minutes"] + bucket["permit_minutes"]
        bucket["over_threshold"] = 1 if bucket["total_minutes"] > threshold else 0
        bucket["overtime_total"] = round(bucket["ot_135"] + bucket["ot_170"], 3)
        for field in VARIABLE_DAYS.values():
            bucket.setdefault("count_" + field, 0)
    return sorted(per_employee.values(), key=lambda b: b["employee_code"])


COMPARE_FIELDS = [
    ("meals_allowance", "بدل الوجبات"),
    ("late_minutes", "دقائق التأخير"),
    ("permit_minutes", "دقائق التصاريح"),
    ("total_minutes", "الإجمالي"),
    ("over_threshold", "تجاوز 240"),
    ("friday_hours", "ساعات الجمعة"),
    ("ot_135", "إضافي 135%"),
    ("ot_170", "إضافي 170%"),
    ("drinks", "المشروبات"),
    ("categories", "الفئات"),
    ("transport", "بدل الانتقال"),
    ("hours_deduction", "خصم الساعات"),
]


def compare(old_summary, new_summary):
    """مقارنة شهرين لكل موظف — نفس فكرة تقرير الفرق في الملف الأصلي."""
    old_map = {row["employee_code"]: row for row in old_summary}
    new_map = {row["employee_code"]: row for row in new_summary}
    results = []
    for code in sorted(set(old_map) | set(new_map)):
        old = old_map.get(code, {})
        new = new_map.get(code, {})
        diffs = []
        for field, label in COMPARE_FIELDS:
            a = float(old.get(field, 0) or 0)
            b = float(new.get(field, 0) or 0)
            if round(a, 3) != round(b, 3):
                diffs.append("%s: القديم %.3g، الجديد %.3g" % (label, a, b))
        if diffs:
            results.append({
                "employee_code": code,
                "employee_name": new.get("employee_name") or old.get("employee_name", ""),
                "differences": " | ".join(diffs),
                "diff_count": len(diffs),
            })
    return results


def minutes_summary(conn, employee_code, month):
    """دقائق التأخير والتصاريح والإجمالي والباقي من حد 240 لموظف في شهر.

    نفس قاعدة البيان اليومي بالحرف (monthly.summarize):
    - التصاريح بتتحول لدقائق: عدد التصاريح × daily_permit_minutes (افتراضي 120).
    - الإجمالي = دقائق التأخير + دقائق التصاريح.
    - الحد الشهري = daily_month_threshold (افتراضي 240)، والتجاوز = الإجمالي − الحد لما يزيد.
    الأرقام شهرية (مجموع أيام الشهر)، زي الملخص، مش يوم بيوم.
    """
    cfg = {
        "daily_permit_minutes": db.get_setting(conn, "daily_permit_minutes", "120"),
        "daily_month_threshold": db.get_setting(conn, "daily_month_threshold", "240"),
    }
    permit_factor = float(_cfg_get(cfg, "daily_permit_minutes") or 120)
    threshold = float(_cfg_get(cfg, "daily_month_threshold") or 240)
    code = (employee_code or "").strip()
    permits = minutes = 0.0
    if code and month:
        for row in conn.execute(
                "SELECT kind, SUM(COALESCE(value,0)) total FROM variable_map"
                " WHERE TRIM(COALESCE(employee_code,''))=? AND substr(work_date,1,7)=?"
                " GROUP BY kind", (code, month)):
            if row["kind"] == "permits":
                permits = float(row["total"] or 0)
            elif row["kind"] == "minutes":
                minutes = float(row["total"] or 0)
    permit_minutes = permits * permit_factor
    total = minutes + permit_minutes
    return {"month": month, "permits": permits, "permit_minutes": permit_minutes,
            "minutes": minutes, "total": total, "threshold": threshold,
            "remaining": max(threshold - total, 0.0), "over": max(total - threshold, 0.0),
            "permit_factor": permit_factor,
            "rule": "التصاريح × %d دقيقة + التأخير، والحد الشهري %d" % (permit_factor, threshold)}
