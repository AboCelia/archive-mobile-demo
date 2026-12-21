"""مراجعة البيان اليومي على التفريغي — نفس قواعد استعلام2 في Access.

المصدر: نص SQL الذي أرسله المستخدم (استعلام2). كل عمود محسوب هنا له نفس شرط
العمود في الاستعلام، بنفس الأسماء وبنفس الترتيب. القواعد التي تعتمد على جدول
البيان اليومي أو على الحضور تُقرأ من الصف ومن سجل الحضور كما في استعلام_الأساسي.
"""
import re
from datetime import date, datetime, time

PERMIT_FACTOR = 120
GRACE_FROM = date(2026, 7, 1)          # من تاريخ ده الحد الأدنى 30 دقيقة
GRACE_MINUTES = 30
XY_EARLY_FROM = date(2026, 3, 19)      # قبل كده الموعد 10:30، بعده 10:00
XY_EARLY_BEFORE = time(10, 30)
XY_EARLY_AFTER = time(10, 0)
SKIP_DATE = date(2026, 4, 2)           # استثناء صريح في استعلام2

ZERO_VARIABLES = ("BX", "B", "s", "?s", ".V", "A", "E", "P", "W", "T", "xx")
LEAVE_WITH_PRINT = ("A", "B", "E", "P", "W")
STANCE_WITHOUT_APPROVAL = ("A", "E", "P", "xb", "yxb")
HOLIDAY_EXTRA = ("O-B", "O-X", "F-X", "F-B", "H-B", "H-X")
EARLY_OUT_VARIABLES = ("x", "YX", "XBX", "YXBX", "BX", "VX")
EARLY_OUT_EXCLUDED = ("XB", "YXB")


def _in(value, options):
    """In (...) بتاع Access: مقارنة مش حساسة لحالة الحروف."""
    return _text(value).lower() in {option.lower() for option in options}


def _text(value):
    return "" if value is None else str(value).strip()


def _like(value, pattern):
    """LIKE بتاع Access: * = أي حاجة، ? = حرف واحد."""
    regex = "^" + re.escape(pattern).replace(r"\*", ".*").replace(r"\?", ".") + "$"
    return re.match(regex, value or "", re.IGNORECASE) is not None


def _as_datetime(value):
    if value is None or value == "":
        return None
    if isinstance(value, datetime):
        return value
    if isinstance(value, date):
        return datetime.combine(value, time(0, 0))
    text = str(value).strip()
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%dT%H:%M:%S",
                "%Y-%m-%d", "%H:%M:%S", "%H:%M"):
        try:
            parsed = datetime.strptime(text, fmt)
        except ValueError:
            continue
        if fmt in ("%H:%M:%S", "%H:%M"):
            return datetime.combine(datetime(1899, 12, 30).date(), parsed.time())
        return parsed
    return None


def _nz(value, default=0):
    return default if value in (None, "") else value


def _nz_dt(value):
    """Nz(...,#1/1/1900#) — الفاضي بيبقى أقدم تاريخ."""
    parsed = _as_datetime(value)
    return parsed or datetime(1900, 1, 1)


def _time_value(value):
    parsed = _as_datetime(value)
    return parsed.time() if parsed else time(0, 0)


def _number(value):
    try:
        return float(str(value).replace(",", "")) if value not in (None, "") else 0.0
    except (TypeError, ValueError):
        return 0.0


def access_weekday(day):
    """Weekday(date,1): الأحد=1 … الجمعة=6، السبت=7."""
    return (day.isoweekday() % 7) + 1


def variable_2(variable):
    """Replace(المتغير,"YXb","XB").

    استعلام المستخدم بيرجّع "YXB" مساوي "XB" (الصفوف دي مش أخطاء في ملفه المرجعي)،
    يعني المقارنة عنده مش حساسة لحالة الحروف — فالاستبدال هنا كده كذلك.
    """
    return re.sub("yxb", "XB", _text(variable), flags=re.IGNORECASE)


def _date_of(row):
    for key in ("approved_in", "work_date", "date"):
        parsed = _as_datetime(row.get(key))
        if parsed:
            return parsed.date()
    return None


def flags(row, table_values=None):
    """كل الأعمدة المحسوبة في استعلام2 لنفس الصف.

    table_values: {"minutes": رقم, "permits": رقم} من q_dq/q_ts (الجدول التفريغي).
    """
    table_values = table_values or {}
    variable = _text(row.get("variable"))
    permits = _number(row.get("permits"))
    special_hours = _number(row.get("special_hours"))
    hours_count = _number(row.get("hours_count"))
    overtime = _number(row.get("overtime"))
    site = _text(row.get("site"))
    notes = row.get("attendance_notes")
    submitted = _text(row.get("submitted_var"))
    fp_in = _as_datetime(row.get("fp_in"))
    fp_out = _as_datetime(row.get("fp_out"))
    sched_in = _as_datetime(row.get("scheduled_in") or row.get("attendance_in"))
    sched_out = _as_datetime(row.get("scheduled_out") or row.get("attendance_out"))
    work_date = _date_of(row)
    # الحضور والانصراف المجدولين بيخصوا نفس يوم الصف: لو جايين بتاريخ تاني نثبتهم على تاريخه
    if work_date:
        if sched_in and sched_in.date() != work_date:
            sched_in = datetime.combine(work_date, sched_in.time())
        if sched_out and sched_out.date() != work_date:
            sched_out = datetime.combine(work_date, sched_out.time())

    minutes = 0.0
    weekday = access_weekday(work_date) if work_date else 0
    if weekday in (6, 7):
        minutes = 0.0                                  # الجمعة والسبت
    elif any(_like(variable, pattern) for pattern in ZERO_VARIABLES):
        minutes = 0.0
    elif fp_in and sched_in and fp_in > sched_in:
        value = round((fp_in - sched_in).total_seconds() / 60.0)
        if work_date and work_date >= GRACE_FROM:
            value = GRACE_MINUTES if value < GRACE_MINUTES else value
        minutes = float(value)

    late_x = 0
    if (variable != "y*" and variable != "XX" and _like(variable, "x*")
            and fp_in and sched_in and fp_in > sched_in
            and (fp_in - sched_in).total_seconds() > 0):
        late_x = 1

    xb_out = 1 if (_in(variable, ("xb", "yxb")) and _nz_dt(fp_out) >= _nz_dt(sched_out)) else 0
    xy_hour = 1 if (_in(variable, ("xy", "V", "B", "T")) and hours_count >= 1
                    and special_hours > 0) else 0
    leave_with_print = 1 if (_in(variable, LEAVE_WITH_PRINT) and fp_in is not None) else 0
    stance_without_approval = 1 if (_in(variable, STANCE_WITHOUT_APPROVAL)
                                    and not submitted) else 0
    xbx_out = 1 if (_in(variable, ("xbX", "yxbX"))
                    and _time_value(fp_out) < _time_value(sched_out)) else 0
    without_stance = 1 if "?" in variable else 0
    # B_اداري زي الاستعلام الأصلي حرفيًا: IsNull(ملاحظات_حضور) + الموقع «اداري»
    # + المتغير «B». استيراد الحضور بيخزّن الخلية الفاضية NULL، فـ IsNull بقت بتشتغل.
    b_admin = 1 if (notes is None and site == "اداري" and variable == "B") else 0
    review_late = 1 if (_like(variable, "y*") and _nz_dt(fp_in) <= _nz_dt(sched_in)) else 0
    no_print = 0 if variable.lower() == "xx" else (
        1 if ("X" in variable.upper() and fp_in is None) else 0)
    absence_without_permit = 1 if "w" in variable.lower() else 0
    holiday_extra = 1 if (_in(variable, HOLIDAY_EXTRA) and overtime == 0) else 0

    xy_early = 0
    if variable == "XY" and work_date:
        if work_date >= XY_EARLY_FROM and _time_value(fp_out) < XY_EARLY_AFTER:
            xy_early = 1
        elif work_date <= date(2026, 3, 18) and _time_value(fp_out) < XY_EARLY_BEFORE:
            xy_early = 1

    bl_admin = 1 if (site != "نقاط شحن" and variable == "BL") else 0
    variable_diff = 1 if (submitted and submitted != variable_2(variable)) else 0

    early_before_work = 0
    # قرار المستخدم (٢٠/١٢/٢٠٢٦): الصفوف اللي موقعها فاضي أصحابها ليهم بصمة واحدة بس،
    # فما تتعدّش «انصراف قبل المواعيد» — صفر. (مش زي IIf بتاع Access مع NULL.)
    if (site and _like(site, "*اداري*") and _in(variable, EARLY_OUT_VARIABLES)
            and not _in(variable, EARLY_OUT_EXCLUDED)
            and sched_out and fp_out and sched_out > fp_out
            and (sched_out - fp_out).total_seconds() > 0
            and work_date != SKIP_DATE):
        early_before_work = 1

    table_minutes = _number(table_values.get("minutes"))
    table_permits = _number(table_values.get("permits"))

    return {
        "xb_انصراف": xb_out,
        "xy_ساعه": xy_hour,
        "اجازة_مع_بصمة": leave_with_print,
        "موقف_بدون_موافقة": stance_without_approval,
        "xbX_انصراف": xbx_out,
        "متغير_2": variable_2(variable),
        "بدون_موقف": without_stance,
        "B_اداري": b_admin,
        "مراجعة_تأخير": review_late,
        "عدد_الدقائق": float(minutes),
        "تحويل_التصاريح": permits * PERMIT_FACTOR,
        "حضور_بدون_بصمة": no_print,
        "تأخير_X": late_x,
        "غياب_بدون_اذن": absence_without_permit,
        "اضافي_اجازات_بدون_ساعات": holiday_extra,
        "انصراف_XY_قبل_مواعيد": xy_early,
        "BL_اداري": bl_admin,
        "اختلاف_متغير": variable_diff,
        "انصراف_قبل_مواعيد_العمل": early_before_work,
        "دقائق_من_الجدول": table_minutes,
        "تصاريح_من_الجدول": table_permits,
        "فرق_الدقائق_2": float(minutes) - table_minutes,
        "فرق_التصاريح_2": permits - table_permits,
    }


# ترتيب الأعمدة كما في استعلام1 (الأساسي) ثم استعلام2 (المحسوبة) — من ملفات التصدير
BASE_COLUMNS = [
    # ترتيب جدول «بيان_يومي» في الأكسس، وكل أعمدته موجودة (طلب المستخدم ٢١/١٢)
    ("row_no", "مسلسل"),
    ("employee_code", "رقم_اداء"), ("employee_name", "الاسم"), ("variable", "المتغير"),
    ("permits", "التصاريح"), ("distance", "المسافة"), ("overtime", "الاضافي"),
    ("overtime_days", "عدد_ايام_الاضافي"),
    ("nursing_hours", "ساعات_الرضاعة"), ("special_hours", "ساعات_خاصة"),
    ("penalties", "الجزاءات"), ("approved_in", "دخول_معتمد"),
    ("approved_out", "خروج_معتمد"), ("fp_in", "دخول_بصمة"), ("fp_out", "خروج_بصمة"),
    ("submitted_var", "تقديم_موقف"), ("approval", "الموافقة"), ("note", "ملاحظات"),
    # أعمدة من جدول الحضور ومن حساب اليوم — مش في جدول البيان نفسه
    ("attendance_in", "حضور"), ("attendance_out", "انصراف"), ("region", "المنطقة"),
    ("religion", "الديانه"), ("site", "الموقع"), ("attendance_notes", "ملاحظات_حضور"),
    ("hours_count", "عدد_الساعات"), ("scheduled_in", "حضور_بعد_التعديل"),
    ("scheduled_out", "انصراف_بعد_التعديل"),
]

# مقارنة الدقائق جنب عمود الخطأ: التفريغي مقابل البيان اليومي والفرق
COMPARISON_COLUMNS = [
    ("دقائق_من_الجدول", "دقائق التفريغي"),
    ("عدد_الدقائق", "دقائق البيان اليومي"),
    ("فرق_الدقائق_2", "فرق الدقائق (البيان − التفريغي)"),
]


COMPUTED_COLUMNS = [
    "xb_انصراف", "xy_ساعه", "اجازة_مع_بصمة", "موقف_بدون_موافقة", "xbX_انصراف", "متغير_2",
    "بدون_موقف", "B_اداري", "مراجعة_تأخير", "عدد_الدقائق", "تحويل_التصاريح",
    "حضور_بدون_بصمة", "تأخير_X", "غياب_بدون_اذن", "اضافي_اجازات_بدون_ساعات",
    "انصراف_XY_قبل_مواعيد", "BL_اداري", "اختلاف_متغير", "انصراف_قبل_مواعيد_العمل",
    "دقائق_من_الجدول", "تصاريح_من_الجدول", "فرق_الدقائق_2", "فرق_التصاريح_2",
]


TEXT_COLUMNS = ("متغير_2",)
NUMERIC_COLUMNS = ("عدد_الدقائق", "تحويل_التصاريح", "دقائق_من_الجدول",
                   "تصاريح_من_الجدول", "فرق_الدقائق_2", "فرق_التصاريح_2")


def error_text(computed):
    """عمود «الخطأ» زي استعلام4: أسماء العلامات اللي طلعت 1، مفصولة بفاصلة."""
    names = [name for name in COMPUTED_COLUMNS
             if name not in TEXT_COLUMNS and name not in NUMERIC_COLUMNS
             and float(computed.get(name) or 0) == 1]
    return "، ".join(names)
