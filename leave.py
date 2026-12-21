"""تنسيب الإجازات: نفس حسابات نموذج frmaCalculate من ملف Access بتاعه.

المصدر: كود VBA الحقيقي اللي بعته (cmbActionType_AfterUpdate و btnGetEmpInfo_Click).
كل فرع بيبدأ برقم في نوع الحالة: 1 تنسيب، 2 إجازة، 3 معاش، 4 نصف وقت.
النسب: 30% و45% والعارضة، والعارضة دايمًا محدودة بـ 7 أيام.

اللي بيتغير عن النموذج الأصلي: مفيش كتابة على أعمدة العمر والخبرة المخزَّنة؛
كل حاجة بتتحسب وتُعرض على التاريخ المرجعي اللي يختاره.
"""
import agecalc

ACTIONS = [
    ("1", "تنسيب الإجازات"),
    ("2", "إجازة"),
    ("3", "معاش"),
    ("4", "نصف وقت"),
]

RETIRE_AGE_IN_FORM = 60          # النموذج الأصلي كان بيحسب على 60 سنة ثابتة

MESSAGE_DATES = "من فضلك أدخل تاريخي البداية والنهاية أولاً."
MESSAGE_ORDER = "تاريخ النهاية يجب أن يكون بعد تاريخ البداية."
MESSAGE_ACTION = "برجاء اختيار نوع الحالة من القائمة بشكل صحيح."

MAX_3ARDA = 7


def _days(start, end):
    return (end - start).days


def _round2(value):
    """زي Round(x, 2) في Access."""
    return round(float(value), 2)


def fmt_number(value):
    """نفس شكل العرض: رقم من غير كسور زايدة، وبحد أقصى كسرين."""
    rounded = _round2(value)
    if abs(rounded - round(rounded)) < 1e-9:
        return "%d" % int(round(rounded))
    text = ("%.2f" % rounded).rstrip("0").rstrip(".")
    return text or "0"


def fmt_days(value):
    return fmt_number(value) + " يوم"


def compute(action_type, start, end):
    """يحسب النسب الثلاثة. يرجّع (نتيجة، رسالة) وواحدة منهم None."""
    if start is None or end is None:
        return None, MESSAGE_DATES
    if end <= start:
        return None, MESSAGE_ORDER
    code = (str(action_type or "")).strip()[:1]
    days = _days(start, end)
    if code == "1":
        result30 = days * 9 / 365 + 21
        result45 = days * 15 / 365 + 30
        result3arda = days * 7 / 365
    elif code == "2":
        remaining = 365 - days
        if remaining < 0:
            remaining = 0
        result30 = remaining * 30 / 365
        result45 = remaining * 45 / 365
        result3arda = remaining * 7 / 365
    elif code == "3":
        pension_days = days
        if pension_days < 0:
            pension_days = 0
        result45 = pension_days * 45 / 365
        result30 = 0
        result3arda = pension_days * 7 / 365
    elif code == "4":
        half = days / 2
        adjusted = 365 - half
        if adjusted < 0:
            adjusted = 0
        result30 = adjusted * 30 / 365
        result45 = adjusted * 45 / 365
        result3arda = adjusted * 7 / 365
    else:
        return None, MESSAGE_ACTION
    if result3arda > MAX_3ARDA:
        result3arda = MAX_3ARDA
    return {
        "action": code, "days": days,
        "result30": _round2(result30), "result45": _round2(result45),
        "result3arda": _round2(result3arda),
        # زي الشاشة الأصلية: 30% و45% بيظهروا «—» لو صفر، والعارضة دايمًا رقم
        "text30": fmt_days(result30) if result30 > 0 else "—",
        "text45": fmt_days(result45) if result45 > 0 else "—",
        "text3arda": fmt_days(result3arda),
    }, None


def retirement(birth_date, on, override_age=None):
    """تاريخ المعاش بالقاعدة القانونية (أو السن اليدوي) والمتبقي عليه من التاريخ المرجعي."""
    info = agecalc.retirement_date(birth_date, override_age)
    if info is None:
        return {"date": None, "summary": "غير متوفر", "years": "", "months": "", "days": "",
                "age": None, "stage": ""}
    date = info["date"]
    base = {"date": date, "age": info["age"], "stage": info["stage"]}
    if on >= date:
        base.update({"summary": "متقاعد", "years": 0, "months": 0, "days": 0})
        return base
    years, months, days = agecalc.years_months_days(on, date)
    base.update({"summary": "%d سنة و%d شهر و%d يوم" % (years, months, days),
                 "years": years, "months": months, "days": days})
    return base
