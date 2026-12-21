"""تنسيق التاريخ في القاعدة كلها: تخزين يوم واحد YYYY-MM-DD، وعرض dd/mm/yyyy.

بيتعامل مع اللي جاي من الأكسس وExcel: datetime، وdd/mm/yyyy، وmm/dd/yyyy،
وأرقام ملزوقة (22122026)، ونص فيه وقت. أي قيمة مش مفهومة بترجع None وبتتسجّل
في تقرير الترقية بدل ما نخمّنها.
"""
import re
from datetime import date, datetime

ISO = re.compile(r"^(\d{4})-(\d{1,2})-(\d{1,2})(?:[ T].*)?$")
DMY = re.compile(r"^(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{2,4})$")
GLUED = re.compile(r"^(\d{2})(\d{2})(\d{4})$")
ARABIC = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹", "01234567890123456789")


def _valid(year, month, day):
    try:
        datetime(year, month, day)
        return True
    except ValueError:
        return False


def _iso(year, month, day):
    return "%04d-%02d-%02d" % (year, month, day)


def to_day(value):
    """تاريخ يوم واحد YYYY-MM-DD، أو None لو القيمة مش تاريخ مفهوم."""
    if value is None:
        return None
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, date):
        return value.strftime("%Y-%m-%d")
    text = str(value).strip()
    if not text:
        return None
    text = text.translate(ARABIC)
    match = ISO.match(text)
    if match:
        year, month, day = (int(part) for part in match.groups())
        return _iso(year, month, day) if _valid(year, month, day) else None
    match = GLUED.match(text)
    if match:
        day, month, year = (int(part) for part in match.groups())
        return _iso(year, month, day) if _valid(year, month, day) else None
    match = DMY.match(text)
    if match:
        first, second, year = (int(part) for part in match.groups())
        if year < 100:
            year += 2000
        # يوم/شهر الأول (عادته)، ولو مش منطقي نجرب شهر/يوم
        if _valid(year, second, first):
            return _iso(year, second, first)
        if _valid(year, first, second):
            return _iso(year, first, second)
        return None
    return None


def display(value, arabic=True):
    """العرض في الشاشات والطباعة: dd/mm/yyyy (أرقام عربية-هندية افتراضيًا)."""
    day = to_day(value)
    if day is None:
        return "" if value in (None, "") else str(value)
    year, month, day_part = day.split("-")
    shown = "%s/%s/%s" % (day_part, month, year)
    if arabic:
        return shown.translate(str.maketrans("0123456789", "٠١٢٣٤٥٦٧٨٩"))
    return shown
