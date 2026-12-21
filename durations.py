"""المدة بالسنين والشهور والأيام → تاريخ الانتهاء.

نفس منطق شاشة المعاملات: نضيف السنين والشهور والأيام على تاريخ البداية،
وبعدين ننقص يوم واحد، فالمدة «3 شهور» من 2025-01-01 تبقى منتهية 2025-03-31.
لو مفيش مدة أو مفيش تاريخ بداية، بنرجّع "" (ما بنخمّنش تاريخ).
"""
from datetime import date, timedelta


def _int(value):
    try:
        return int(str(value).strip() or 0)
    except (TypeError, ValueError):
        return 0


def _parse(value):
    text = (value or "").strip()
    if not text:
        return None
    try:
        return date.fromisoformat(text[:10])
    except ValueError:
        return None


def split_duration(value, unit="m"):
    """(سنين، شهور، أيام، كسر يوم) من مدة ممكن تكون بكسر.

    2.5 شهر → شهرين + 15 يوم · 1.5 سنة → سنة + 6 شهور · 2.5 يوم → يومين + كسر يوم.
    الكسر اللي بيفضل بعد الأيام بيرجع في الخانة الرابعة عشان الشاشة تقوله للمستخدم
    بدل ما يتشال في صمت.
    """
    try:
        number = float(str(value).strip() or 0)
    except (TypeError, ValueError):
        return 0, 0, 0, 0.0
    if number <= 0:
        return 0, 0, 0, 0.0
    unit = (unit or "m").strip().lower()
    if unit.startswith("d"):
        whole = int(number)
        return 0, 0, whole, round(number - whole, 6)
    if unit.startswith("y"):
        years = int(number)
        rest = (number - years) * 12
    else:
        years, rest = 0, number
    months = int(rest)
    days = round((rest - months) * 30, 6)
    whole_days = int(days)
    return years, months, whole_days, round(days - whole_days, 6)


def end_date(start, years=0, months=0, days=0):
    """تاريخ الانتهاء المحسوب، أو "" لو مش ممكن يتحسب."""
    begin = _parse(start)
    # كل خانة ممكن تيجي بكسر: الكسر بينزل للوحدة الأصغر (سنة→شهور، شهر→٣٠ يوم)
    total_years = total_months = total_days = 0
    for value, unit in ((years, "yyyy"), (months, "m"), (days, "d")):
        part_years, part_months, part_days, _leftover = split_duration(value, unit)
        total_years += part_years
        total_months += part_months
        total_days += part_days
    years, months, days = total_years, total_months, total_days
    if begin is None or (years <= 0 and months <= 0 and days <= 0):
        return ""
    total = begin.month - 1 + years * 12 + months
    year = begin.year + total // 12
    month = total % 12 + 1
    # آخر يوم في الشهر الهدف لو اليوم مش موجود فيه (31 في شهر 30 يوم)
    for day in (begin.day, 30, 29, 28):
        try:
            end = date(year, month, day)
            break
        except ValueError:
            continue
    else:
        return ""
    end += timedelta(days=days) - timedelta(days=1)
    return end.isoformat()


def split(start, end):
    """(سنين، شهور، أيام) بين تاريخين — بنفس قاعدة «ناقص يوم» في end_date.

    يعني من 2026-12-21 لـ2028-02-25 بيرجّع (2, 2, 5)، ولو رجّعتهم لـend_date
    بترجع نفس تاريخ النهاية. بيرجّع None لو التاريخين مش مفهومين أو النهاية قبل البداية.
    """
    begin, finish = _parse(start), _parse(end)
    if begin is None or finish is None or finish < begin:
        return None
    effective = finish + timedelta(days=1)      # عشان القاعدة شاملة: النهاية = البداية + المدة - ١
    years = effective.year - begin.year
    months = effective.month - begin.month
    days = effective.day - begin.day
    if days < 0:
        months -= 1
        days += (effective.replace(day=1) - timedelta(days=1)).day
    if months < 0:
        years -= 1
        months += 12
    if years < 0:
        return None
    return years, months, days
