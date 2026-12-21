"""حساب السن والمدة: من تاريخ الميلاد أو بداية الخبرة لحد اليوم.

كل الحسابات دي بتتحسب وقت العرض، مش بتُقرأ من أعمدة محفوظة، عشان تفضل صحيحة مع الوقت.
"""
import datetime


def parse_date(value):
    """تاريخ من نص ISO أو datetime، أو None لو فاضي/مش مفهوم."""
    if value in (None, ""):
        return None
    if isinstance(value, datetime.datetime):
        return value.date()
    if isinstance(value, datetime.date):
        return value
    text = str(value).strip()
    if not text:
        return None
    try:
        return datetime.date.fromisoformat(text[:10])
    except ValueError:
        return None


def today():
    try:
        from zoneinfo import ZoneInfo
        return datetime.datetime.now(ZoneInfo("Africa/Cairo")).date()
    except Exception:
        return datetime.date.today()


def add_years(value, years):
    """نفس التاريخ بعد عدد سنين، مع 29 فبراير (يتحول لـ 28)."""
    day = value
    try:
        return day.replace(year=day.year + years)
    except ValueError:
        return day.replace(year=day.year + years, day=28)


def add_months(value, months):
    year = value.year + (value.month - 1 + months) // 12
    month = (value.month - 1 + months) % 12 + 1
    day = min(value.day, _month_days(year, month))
    return datetime.date(year, month, day)


def _month_days(year, month):
    import calendar
    return calendar.monthrange(year, month)[1]


def month_end(year, month):
    return datetime.date(year, month, _month_days(year, month))


def month_start(year, month):
    return datetime.date(year, month, 1)


def years_months_days(start, end):
    """(سنين، شهور، أيام) بين تاريخين. بيرجع None لو البداية فاضية أو في المستقبل."""
    if start is None or end is None or start > end:
        return None
    years = end.year - start.year
    months = end.month - start.month
    days = end.day - start.day
    if days < 0:
        months -= 1
        previous_end = month_start(end.year, end.month) - datetime.timedelta(days=1)
        days += previous_end.day
    if months < 0:
        years -= 1
        months += 12
    return years, months, days


def age_parts(birth_date, on=None):
    """السن دلوقتي (سنين، شهور، أيام) من تاريخ الميلاد."""
    on = on or today()
    return years_months_days(parse_date(birth_date), on)


def age_text(birth_date, on=None):
    """نص عربي للسن، أو None لو تاريخ الميلاد ناقص."""
    parts = age_parts(birth_date, on)
    if parts is None:
        return None
    years, months, days = parts
    return "%d سنة و%d شهر و%d يوم" % (years, months, days)


def service_text(start_date, on=None):
    """مدة الخبرة/الخدمة بنفس الطريقة، أو None لو البداية ناقصة."""
    parts = years_months_days(parse_date(start_date), on or today())
    if parts is None:
        return None
    years, months, days = parts
    return "%d سنة و%d شهر و%d يوم" % (years, months, days)


def days_from_today(value, on=None):
    """عدد الأيام من اليوم للتاريخ (سالب = فات)."""
    target = parse_date(value)
    if target is None:
        return None
    return (target - (on or today())).days


# ===== سن المعاش حسب الجدول القانوني (قانون 148/2019، المادة 41) =====
# السن يزيد سنة كل سنتين: 61 من 1 يوليو 2032، 62 من 1 يوليو 2034، 63 من 2036،
# 64 من 2038، 65 من 2040. النهارده السن 60 ومفيش تغيير قبل يوليو 2032.
RETIRE_SCHEDULE = [
    (datetime.date(2032, 7, 1), 61),
    (datetime.date(2034, 7, 1), 62),
    (datetime.date(2036, 7, 1), 63),
    (datetime.date(2038, 7, 1), 64),
    (datetime.date(2040, 7, 1), 65),
]
RETIRE_BASE_AGE = 60
RETIRE_BASE_UNTIL = datetime.date(2032, 7, 1)


def age_in_force(on_date):
    """السن القانوني في تاريخ معيّن."""
    age = RETIRE_BASE_AGE
    for start, value in RETIRE_SCHEDULE:
        if on_date >= start:
            age = value
    return age


def _stage_of(age, on_date):
    if age == RETIRE_BASE_AGE:
        return "60 سنة (قبل 1 يوليو 2032)"
    for start, value in RETIRE_SCHEDULE:
        if value == age and on_date >= start:
            return "المرحلة من %s — السن %d" % (start.isoformat(), age)
    return "السن %d" % age


def retirement_date(birth_date, override_age=None):
    """تاريخ المعاش وسنه والمرحلة اللي جابه.

    لو في إعداد يدوي (override_age) بنستخدمه مباشرة.
    غير كده: نجيب تاريخ بلوغ 60؛ لو قبل 1 يوليو 2032 يبقى هو تاريخ المعاش.
    وإلا ناخد السن السارية في التاريخ ده، ونعيد الحساب بالسن الجديد، وبنكرر لحد ما
    التاريخ يقع بعد التاريخ اللي السن ده بقى قانون فيه.
    """
    birth = parse_date(birth_date)
    if birth is None:
        return None
    if override_age:
        date = add_years(birth, override_age)
        return {"date": date, "age": override_age,
                "stage": "إعداد يدوي: السن %d" % override_age,
                "override": True}
    age = RETIRE_BASE_AGE
    guard = 0
    while True:
        candidate = add_years(birth, age)
        if age == RETIRE_BASE_AGE and candidate < RETIRE_BASE_UNTIL:
            return {"date": candidate, "age": age, "stage": _stage_of(age, candidate),
                    "override": False}
        new_age = age_in_force(candidate)
        if new_age == age:
            return {"date": candidate, "age": age, "stage": _stage_of(age, candidate),
                    "override": False}
        age = new_age
        guard += 1
        if guard > 10:
            return {"date": candidate, "age": age, "stage": _stage_of(age, candidate),
                    "override": False}

def months_between(start, end):
    """عدد الشهور الكاملة بين تاريخين (موجب لو end بعد start)."""
    if start is None or end is None:
        return 0
    months = (end.year - start.year) * 12 + (end.month - start.month)
    if end.day < start.day:
        months -= 1
    return months


def period_text(months):
    """مدة بالعربي: «٥ سنين»، «سنة و٧ شهور»، «٧ شهور»، «شهر»."""
    months = int(months or 0)
    if months <= 0:
        return "أقل من شهر"
    years, rest = divmod(months, 12)
    parts = []
    if years:
        if years == 1:
            parts.append("سنة")
        elif years == 2:
            parts.append("سنتين")
        elif years <= 10:
            parts.append("%d سنين" % years)
        else:
            parts.append("%d سنة" % years)
    if rest:
        if rest == 1:
            parts.append("شهر")
        elif rest == 2:
            parts.append("شهرين")
        elif rest <= 10:
            parts.append("%d شهور" % rest)
        else:
            parts.append("%d شهر" % rest)
    return " و".join(parts) if parts else "أقل من شهر"


def remaining_text(target, today):
    """النص اللي يتعرض في عمود «المتبقي»: بلغ بالفعل أو المدة الباقية."""
    if target is None:
        return "—"
    if target <= today:
        return "بلغ بالفعل"
    return period_text(months_between(today, target))
