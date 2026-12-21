"""قواعد مراجعة البيان اليومي — منقولة من استعلامات ملف Access.

المصدر: «استعلام1» (الربط بالحضور)، «استعلام2» (علامات الخطأ)،
«استعلام_مؤقت» (حد الـ240 دقيقة)، «استعلام4/النهائي» (التجميع والعرض).
كل علامة هنا تقابل عمودًا في استعلام2، والثوابت (120 دقيقة للتصريح، 240 شهريًا،
30 دقيقة، تواريخ الاستثناءات) قابلة للتعديل من إعدادات النظام.
"""
import re
from datetime import date, datetime, time, timedelta

import worktime

ZERO_DATE = date(1899, 12, 30)
ZERO_DATETIME = datetime(1899, 12, 30, 0, 0)
NZ_DATE = datetime(1900, 1, 1, 0, 0)

# أسماء العلامات كما تظهر للمستخدم
LABELS = {
    "xb_انصراف": "xb انصراف",
    "xy_ساعه": "xy ساعة",
    "اجازة_مع_بصمة": "إجازة مع بصمة",
    "موقف_بدون_موافقة": "موقف بدون موافقة",
    "xbX_انصراف": "xbX انصراف",
    "بدون_موقف": "بدون موقف",
    "B_اداري": "B إداري",
    "مراجعة_تأخير": "مراجعة تأخير",
    "حضور_بدون_بصمة": "حضور بدون بصمة",
    "تأخير_X": "تأخير X",
    "غياب_بدون_اذن": "غياب بدون إذن",
    "اضافي_اجازات_بدون_ساعات": "إضافي إجازات بدون ساعات",
    "انصراف_XY_قبل_مواعيد": "انصراف XY قبل المواعيد",
    "BL_اداري": "BL إداري",
    "اختلاف_متغير": "اختلاف المتغير",
    "انصراف_قبل_مواعيد_العمل": "انصراف قبل مواعيد العمل",
    "فرق_الدقائق_2": "فرق الدقائق عن الجدول",
    "فرق_التصاريح_2": "فرق التصاريح عن الجدول",
}


# ---------------------------------------------------------------------------
# أدوات مساعدة
# ---------------------------------------------------------------------------

def _to_dt(value):
    if value in (None, ""):
        return None
    if isinstance(value, datetime):
        return value
    if isinstance(value, date):
        return datetime(value.year, value.month, value.day)
    text = str(value).strip().replace("T", " ")
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d",
                "%d/%m/%Y %H:%M:%S", "%d/%m/%Y", "%H:%M:%S", "%H:%M"):
        try:
            return datetime.strptime(text, fmt)
        except ValueError:
            continue
    try:
        return datetime.fromisoformat(text)
    except ValueError:
        return None


def _to_time(value):
    dt = _to_dt(value)
    return dt.time() if dt else None


def _like(text, pattern):
    """محاكاة Like في Access: * أي شيء، ? حرف واحد، # رقم. غير حساس لحالة الحروف."""
    if text is None:
        return False
    regex = ""
    for ch in pattern:
        if ch == "*":
            regex += ".*"
        elif ch == "?":
            regex += "."
        elif ch == "#":
            regex += r"\d"
        else:
            regex += re.escape(ch)
    return re.fullmatch(regex, str(text), flags=re.IGNORECASE) is not None


def access_weekday(d):
    """رقم اليوم كما في Access (1 = الأحد ... 7 = السبت)."""
    return ((d.weekday() + 1) % 7) + 1


def _nz_dt(value, default):
    return value if value is not None else default


def _combine(d, t):
    if d is None or t is None:
        return None
    return datetime.combine(d, t)


# ---------------------------------------------------------------------------
# تقييم صف واحد
# ---------------------------------------------------------------------------

def evaluate_row(row, attendance=None, mapping=None, cfg=None, decision_hours=None,
                 hours_missing=False):
    """يحسب علامات الخطأ والدقائق لصف بيان واحد.

    row: dict بمفاتيح variable, permits, overtime, special_hours, approved_in,
         approved_out, fp_in, fp_out, submitted_var, approval
    attendance: dict بمفاتيح check_in, check_out (وقت أو نص), religion, site, note
    mapping: dict بمفاتيح minutes, permits (قيم جدول تحويل المتغيرات)
    cfg: dict إعدادات (daily_permit_minutes ...)
    """
    cfg = cfg or {}
    attendance = attendance or {}
    mapping = mapping or {}
    permit_factor = float(cfg.get("daily_permit_minutes", 120) or 120)
    threshold = float(cfg.get("daily_month_threshold", 240) or 240)
    grace = float(cfg.get("daily_grace_minutes", 30) or 30)
    grace_from = _parse_cfg_date(cfg.get("daily_grace_from"), date(2026, 7, 1))
    admin_start = _parse_cfg_time(cfg.get("daily_admin_start"), time(10, 0))
    xy_early_from = _parse_cfg_date(cfg.get("daily_xy_early_from"), date(2026, 3, 19))
    xy_early_before = _parse_cfg_time(cfg.get("daily_xy_early_before"), time(10, 30))
    exempt_date = _parse_cfg_date(cfg.get("daily_exempt_date"), date(2026, 4, 2))

    variable = (row.get("variable") or "").strip()
    variable_ci = variable.upper()
    permits = float(row.get("permits") or 0)
    overtime = float(row.get("overtime") or 0)
    # ساعات خاصة: من القرار الساري اللي بيغطي اليوم لو موجود، وإلا من صف البيان
    if decision_hours is not None:
        special_hours = float(decision_hours or 0)
    else:
        special_hours = float(row.get("special_hours") or 0)
    approved_in = _to_dt(row.get("approved_in"))
    fp_in = _to_dt(row.get("fp_in"))
    fp_out = _to_dt(row.get("fp_out"))
    submitted = (row.get("submitted_var") or "").strip()
    work_date = approved_in.date() if approved_in else None

    # --- استعلام1: وقت الحضور/الانصراف بعد التعديل ---
    check_in = _to_time(attendance.get("check_in"))
    check_out = _to_time(attendance.get("check_out"))
    religion = (attendance.get("religion") or "").strip()
    site = (attendance.get("site") or "").strip()
    att_note = attendance.get("note")

    # بداية العمل: من صف الحضور، والاستثناء الوحيد (أحد + مسيحي + موقع إداري) في worktime
    sched_in = worktime.scheduled_start(check_in, work_date, religion, site, admin_start,
                                        weekday_of=access_weekday)
    sched_out = None
    if check_out is not None:
        sched_out = (datetime.combine(date(1899, 12, 30), check_out)
                     - timedelta(hours=special_hours)).time()

    # Access يخزّن الوقت كجزء من يوم الصفر (1899-12-30)، والمقارنات في الاستعلام
    # بين أوقات فقط؛ لذلك نبني المقارنة على نفس اليوم بدل تاريخ العمل.
    sched_in_dt = _combine(ZERO_DATE, sched_in)
    sched_out_dt = _combine(ZERO_DATE, sched_out)
    # البصمة قد تُسجَّل بتاريخ كامل أو بوقت فقط؛ نوحّدها على نفس يوم المقارنة
    if fp_in is not None:
        fp_in = _combine(ZERO_DATE, fp_in.time())
    if fp_out is not None:
        fp_out = _combine(ZERO_DATE, fp_out.time())

    flags = {}

    # --- استعلام2: العلامات ---
    # 1) xb انصراف
    flags["xb_انصراف"] = int(variable in ("xb", "yxb") and
                             _nz_dt(fp_out, NZ_DATE) >= _nz_dt(sched_out_dt, NZ_DATE))
    # 2) xy ساعة
    hours_value = float(row.get("nursing_hours") or row.get("hours") or 0)
    flags["xy_ساعه"] = int(variable in ("xy", "V", "B", "T") and hours_value >= 1
                           and special_hours > 0)
    # 3) إجازة مع بصمة
    flags["اجازة_مع_بصمة"] = int(variable in ("A", "B", "E", "P", "W") and fp_in is not None)
    # 4) موقف بدون موافقة
    flags["موقف_بدون_موافقة"] = int(variable in ("A", "E", "P", "xb", "yxb") and not submitted)
    # 5) xbX انصراف
    fp_out_time = fp_out.time() if fp_out else ZERO_DATETIME.time()
    sched_out_time = sched_out_dt.time() if sched_out_dt else ZERO_DATETIME.time()
    flags["xbX_انصراف"] = int(variable in ("xbX", "yxbX") and fp_out_time < sched_out_time)
    # 6) بدون موقف
    flags["بدون_موقف"] = int("?" in variable)
    # 7) B إداري
    # «B إداري» زي الاستعلام الأصلي: IsNull(ملاحظات_حضور) + الموقع «اداري» + «B».
    flags["B_اداري"] = int(att_note is None and site == "اداري" and variable == "B")
    # 8) مراجعة تأخير
    flags["مراجعة_تأخير"] = int(_like(variable, "y*") and
                                _nz_dt(fp_in, ZERO_DATETIME) <= _nz_dt(sched_in_dt, ZERO_DATETIME))
    # 11) حضور بدون بصمة
    if variable.strip().lower() == "xx":
        flags["حضور_بدون_بصمة"] = 0
    else:
        flags["حضور_بدون_بصمة"] = int("X" in variable_ci and fp_in is None)
    # 12) تأخير X
    flags["تأخير_X"] = int(worktime.counts_lateness(variable)
                           and fp_in is not None and sched_in_dt is not None
                           and fp_in > sched_in_dt and (fp_in - sched_in_dt).total_seconds() > 0)
    # 13) غياب بدون إذن
    flags["غياب_بدون_اذن"] = int(_like(variable, "*w*"))
    # 14) إضافي إجازات بدون ساعات
    flags["اضافي_اجازات_بدون_ساعات"] = int(
        variable in ("O-B", "O-X", "F-X", "F-B", "H-B", "H-X") and overtime == 0)
    # 15) انصراف XY قبل المواعيد
    early_ok = False
    if variable == "XY" and work_date and fp_out:
        if work_date >= xy_early_from:
            early_ok = fp_out.time() < time(10, 0)
        elif work_date <= date(2026, 3, 18):
            early_ok = fp_out.time() < xy_early_before
    flags["انصراف_XY_قبل_مواعيد"] = int(early_ok)
    # 16) BL إداري
    flags["BL_اداري"] = int(bool(site) and site != "نقاط شحن" and variable == "BL")
    # 17) اختلاف المتغير
    normalized = variable.replace("YXb", "XB").replace("yxb", "XB").replace("YXB", "XB")
    flags["اختلاف_متغير"] = int(bool(submitted) and submitted != normalized)
    # 18) انصراف قبل مواعيد العمل
    pre_time_ok = False
    if _like(site, "*اداري*") and variable in ("x", "YX", "XBX", "YXBX", "BX", "VX") \
            and variable not in ("XB", "YXB") and work_date != exempt_date \
            and sched_out_dt and fp_out and sched_out_dt > fp_out \
            and (sched_out_dt - fp_out).total_seconds() > 0:
        pre_time_ok = True
    flags["انصراف_قبل_مواعيد_العمل"] = int(pre_time_ok)

    # 9) عدد الدقائق (تأخير محسوب)
    minutes = 0.0
    exempt_patterns = ("BX", "B", "s", "?s", ".V", "A", "E", "P", "W", "T", "xx")
    is_weekend = work_date is not None and access_weekday(work_date) in (6, 7)
    is_exempt = any(_like(variable, pattern) for pattern in exempt_patterns)
    if not is_weekend and worktime.counts_lateness(variable) \
            and fp_in and sched_in_dt and fp_in > sched_in_dt:
        raw = round((fp_in - sched_in_dt).total_seconds() / 60.0)
        if work_date and work_date >= grace_from and raw < grace:
            minutes = grace
        else:
            minutes = float(raw)

    # 10) تحويل التصاريح
    permit_minutes = permits * permit_factor

    # 19) الفروق عن جدول تحويل المتغيرات
    map_minutes = float(mapping.get("minutes") or 0)
    map_permits = float(mapping.get("permits") or 0)
    flags["فرق_الدقائق_2"] = int(round(minutes - map_minutes) != 0) if mapping else 0
    flags["فرق_التصاريح_2"] = int(round(permits - map_permits) != 0) if mapping else 0

    labels = []
    for key, value in flags.items():
        if not value:
            continue
        if key == "تأخير_X":
            labels.append("تأخير %d دقيقة" % round(minutes))
        elif key == "حضور_بدون_بصمة":
            labels.append("بصمة ناقصة: مفيش دخول")
        elif key == "انصراف_قبل_مواعيد_العمل":
            labels.append("انصراف قبل مواعيد العمل")
        elif key == "انصراف_XY_قبل_مواعيد":
            labels.append("انصراف XY قبل المواعيد")
        else:
            labels.append(LABELS.get(key, key))
    # «إجازة» بنوعها من كود المتغير (كانت مش ظاهرة خالص)
    leave_codes = {"p": "عارضة", "s": "مرضي", "e": "بدل راحة", "ee": "بدل عطلة",
                   "i": "إصابة عمل"}
    if (variable or "").strip().lower() in leave_codes and not fp_in:
        labels.append("إجازة: %s" % leave_codes[variable.strip().lower()])
    # ساعات خاصة بدون قرار ساري
    if special_hours and decision_hours is None:
        labels.append("ساعات خاصة بدون قرار (%s ساعة)" % (("%g" % special_hours)))
    # بصمة خروج ناقصة
    if fp_in and not fp_out:
        labels.append("بصمة ناقصة: مفيش خروج")
    return {
        "work_date": work_date.isoformat() if work_date else "",
        "minutes": minutes,
        "permit_minutes": permit_minutes,
        "total_minutes": minutes + permit_minutes,
        "flags": flags,
        "special_hours": special_hours,
        "error_count": len(labels),
        "error_labels": " — ".join(labels),
        "scheduled_in": sched_in.strftime("%H:%M") if sched_in else "",
        "scheduled_out": sched_out.strftime("%H:%M") if sched_out else "",
    }


def _parse_cfg_date(value, default):
    if not value:
        return default
    if isinstance(value, date):
        return value
    try:
        return datetime.strptime(str(value)[:10], "%Y-%m-%d").date()
    except ValueError:
        return default


def _parse_cfg_time(value, default):
    if not value:
        return default
    if isinstance(value, time):
        return value
    try:
        return datetime.strptime(str(value)[:5], "%H:%M").time()
    except ValueError:
        return default


def summarize(results, threshold=240):
    """تجميع على مستوى الموظف: مجموع الدقائق + التصاريح، وعلامة تجاوز الحد."""
    per_employee = {}
    for item in results:
        code = item.get("employee_code") or ""
        bucket = per_employee.setdefault(code, {
            "employee_code": code, "employee_name": item.get("employee_name", ""),
            "days": 0, "minutes": 0.0, "permit_minutes": 0.0, "errors": 0,
        })
        bucket["days"] += 1
        bucket["minutes"] += item.get("minutes") or 0.0
        bucket["permit_minutes"] += item.get("permit_minutes") or 0.0
        bucket["errors"] += item.get("error_count") or 0
    for bucket in per_employee.values():
        bucket["total_minutes"] = bucket["minutes"] + bucket["permit_minutes"]
        bucket["over_threshold"] = 1 if bucket["total_minutes"] > threshold else 0
    return sorted(per_employee.values(), key=lambda b: -b["total_minutes"])


# ---------------------------------------------------------------------------
# مقارنة البيان اليومي بالتفريغي
# ---------------------------------------------------------------------------

PERMIT_MINUTES = 120  # التصاريح × 120، كما في استعلام qur_one


def compare_with_detail(app_rows, detail_map, permit_minutes=PERMIT_MINUTES, holds=None):
    """يقارن دقائق كل موظف في يوم بين البيان اليومي والتفريغي.

    الرقم المقارن هو نفسه رقم التجميع الشهري: دقائق التأخير + التصاريح × 120.
    app_rows: صفوف daily_results (employee_code, work_date, minutes, permit_minutes).
    detail_map: {(code, date): {"minutes": x, "permits": y}} من التفريغي.
    holds: {code: سبب} للموظفين الموقوفين في التفريغي (بند ناقص أو مكرر)، بيتعرضوا
    كموقوفين مش كأن مفيش تفريغي ليهم.
    """
    holds = holds or {}
    rows = []
    for item in app_rows:
        code = str(item.get("employee_code") or "").strip()
        work_date = str(item.get("work_date") or "")[:10]
        app_minutes = float(item.get("minutes") or 0)
        app_permits_minutes = float(item.get("permit_minutes") or 0)
        app_total = float(item.get("total_minutes") or (app_minutes + app_permits_minutes))
        detail = detail_map.get((code, work_date))
        entry = {"employee_code": code, "employee_name": item.get("employee_name") or "",
                 "work_date": work_date, "app_minutes": app_minutes,
                 "app_permits_minutes": app_permits_minutes, "app_total": app_total,
                 "has_detail": detail is not None,
                 "held_reason": holds.get(code), "detail_minutes": None,
                 "detail_permits": None, "detail_total": None, "difference": None}
        if detail is not None:
            detail_minutes = float(detail.get("minutes") or 0)
            detail_permits = float(detail.get("permits") or 0)
            detail_total = detail_minutes + detail_permits * permit_minutes
            entry.update({"detail_minutes": detail_minutes, "detail_permits": detail_permits,
                          "detail_total": detail_total, "difference": app_total - detail_total})
        rows.append(entry)
    rows.sort(key=lambda r: (r["difference"] is None, -abs(r["difference"] or 0),
                             r["employee_code"]))
    return rows
