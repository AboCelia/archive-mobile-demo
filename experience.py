"""بداية الخبرة بعد التعديل: التسويات والإجازات الخاصة.

المعادلات مأخوذة حرفيًا من ملف «تسويات واجازات.xls» اللي بعته المستخدم (19 ديسمبر 2026)،
وقال إن الملف قالب فاضي والمعادلات هي المهمة:

ورقة «تسوية»:
    تاريخ بداية الخبرة = تاريخ دخول الشركة + سنتين
    فرق الخبرة        = IF(الخبرة="خبرة", DATEDIF(بداية الخبرة, تاريخ التسوية, "d")/2 + 2, 0)
    تقريب             = ROUNDUP(فرق الخبرة, 0)
    بعد التعديل       = IF(تقريب >= 1825, تاريخ التسوية - 1825 يوم, تاريخ التسوية - تقريب)

ورقة «اجازة»:
    بعد التعديل       = DATE(YEAR(بداية الخبرة)+سنة, MONTH(بداية الخبرة)+شهر, DAY(بداية الخبرة)+يوم)

المصدر واحد لكل التعديلات: شاشة القرارات (قرار «تسوية…» وقرار إجازة خاصة)، مش جداول
منفصلة ولا نموذج تاني. الشاشة بتقرا القرارات وتحسب، وما بتكتبش أي حاجة من عندها.

اللي ما بنخمّنوش: قرار تسوية من غير «الخبرة محسوبة؟»، أو من غير تاريخ تسوية، أو بتاريخ
تسوية قبل بداية الخبرة، أو إجازة من غير مدة — كل دول بيتوقفوا ويظهروا بأسبابهم، وما
بيتطبقوش على الحساب.
"""
import re
from datetime import date, timedelta

import db
import rules

CAP_DAYS = 1825                 # الحد الأقصى في المعادلة (خمس سنين)
BASE_YEARS = 2                  # تاريخ بداية الخبرة = تاريخ دخول الشركة + سنتين

SETTLEMENT_MARK = "تسويه"       # بعد تطبيع النص: أي نوع قرار فيه «تسوية» يبقى تسوية

# الإجازات اللي بتعدّل بداية الخبرة (تأكيد المستخدم، 19 ديسمبر 2026):
#   إجازة خاصة، إجازة رعاية طفل، إيقاف  → المدة كاملة
#   نصف وقت                              → نص المدة
FULL_LEAVE_DEFAULT = "اجازة خاصة;اجازة رعاية طفل;ايقاف"
HALF_LEAVE_DEFAULT = "نصف وقت"

# أنواع بتتكلم عن إجازة قائمة (إنهاء/إلغاء/قطع) مش عن إجازة جديدة
LEAVE_CLOSERS = ("انهاء", "الغاء", "قطع")

COUNTED_YES = "خبرة"
COUNTED_NO = "بدون"


# ---------------------------------------------------------------------------
# دوال Excel
# ---------------------------------------------------------------------------


def roundup(value):
    """ROUNDUP في Excel: بيبعد عن الصفر (مش بيقرّب لأقرب)."""
    import math
    number = float(value)
    return int(math.ceil(number)) if number >= 0 else int(math.floor(number))


def excel_date(year, month, day):
    """DATE() في Excel: الشهر الزايد واليوم الزايد بيتدحرجوا على الشهر اللي بعده."""
    year += (month - 1) // 12
    month = (month - 1) % 12 + 1
    return date(year, month, 1) + timedelta(days=day - 1)


def shift_ymd(start, years=0, months=0, days=0):
    """ورقة الإجازة: DATE(YEAR+y, MONTH+m, DAY+d)."""
    if start is None:
        return None
    return excel_date(start.year + int(years or 0), start.month + int(months or 0),
                      start.day + int(days or 0))


def _norm(text):
    """تطبيع نص عربي للمقارنة: الهمزات والألف المقصورة والتاء المربوطة والمسافات."""
    value = (text or "").strip()
    value = (value.replace("أ", "ا").replace("إ", "ا").replace("آ", "ا")
             .replace("ى", "ي").replace("ة", "ه").replace("ـ", ""))
    return re.sub(r"\s+", " ", value).strip()


def _strip_al(token):
    """يشيل «ال» من أول الكلمة عشان «نصف الوقت» تتطابق مع «نصف وقت»."""
    if len(token) > 3 and token.startswith("ال"):
        return token[2:]
    return token


def key(text):
    """مفتاح مطابقة أوسع من _norm: كمان «ال» التعريف في أول كل كلمة."""
    return " ".join(_strip_al(token) for token in _norm(text).split(" ") if token)


def norm_code(value):
    """رقم الأداء بدون مسافات ولا لاحقة `.0` اللي بتيجي من تصدير Access."""
    text = (value or "").strip().replace(" ", "")
    if text.endswith(".0") and text[:-2].replace(".", "").isdigit():
        text = text[:-2]
    return text


def _to_int(value):
    if value in (None, ""):
        return 0
    try:
        return int(float(str(value).strip()))
    except (TypeError, ValueError):
        return 0


# ---------------------------------------------------------------------------
# الحساب
# ---------------------------------------------------------------------------


def settlement_working(base_start, hire_date, settlement_date, counted, base_source=""):
    """حساب التسوية بخطواته. بيرجع dict فيه القيم والخطوات وسبب التوقف لو فيه.

    base_start: بداية الخبرة السارية قبل التسوية (بعد أي إجازات مسجلة).
    hire_date: تاريخ دخول الشركة، وبيستخدم بديلًا لو مفيش بداية خبرة (زي الورقة).
    counted: «خبرة» أو «بدون»؛ فاضي = مش محدد، والحساب بيتوقف.
    """
    hire_plus_2 = rules.dateadd_years(hire_date, BASE_YEARS) if hire_date else None
    if base_start is None:
        base_start = hire_plus_2
        base_source = base_source or "تاريخ دخول الشركة + سنتين (زي الورقة)"
    info = {"base": base_start, "base_source": base_source, "hire_plus_2": hire_plus_2,
            "settlement_date": settlement_date, "counted": counted, "days": None,
            "half_plus_2": None, "rounded": None, "capped": False, "adjusted": None,
            "held": "", "notes": []}
    if settlement_date is None:
        info["held"] = "تاريخ التسوية غير مسجل"
        return info
    if base_start is None:
        info["held"] = "مفيش تاريخ بداية خبرة ولا تاريخ دخول شركة"
        return info
    if counted not in (COUNTED_YES, COUNTED_NO):
        info["held"] = "«الخبرة محسوبة؟» غير محددة (خبرة / بدون)"
        return info
    if counted == COUNTED_NO:
        info["days"] = 0
        info["half_plus_2"] = 0.0
        info["rounded"] = 0
        info["adjusted"] = settlement_date
        info["notes"].append("الخبرة = «بدون»: فرق الخبرة صفر، وبداية الخبرة بقت تاريخ التسوية")
        return info
    days = (settlement_date - base_start).days
    info["days"] = days
    if days < 0:
        info["held"] = "تاريخ التسوية قبل بداية الخبرة بـ %d يوم" % abs(days)
        return info
    value = days / 2 + 2
    info["half_plus_2"] = value
    info["rounded"] = roundup(value)
    info["capped"] = info["rounded"] >= CAP_DAYS
    used = CAP_DAYS if info["capped"] else info["rounded"]
    info["adjusted"] = settlement_date - timedelta(days=used)
    info["notes"].append("التقريب %d يوم%s" % (info["rounded"],
                                               " — اتحدّد بالحد الأقصى 1825 يوم" if info["capped"] else ""))
    if hire_plus_2 and base_start != hire_plus_2:
        info["notes"].append("الورقة بتبدأ من دخول الشركة + سنتين (%s)، والحساب هنا بدأ من %s"
                             % (hire_plus_2.isoformat(), base_start.isoformat()))
    return info


def leave_amount(kind, years, months, days, from_date=None, to_date=None):
    """مدة الإجازة اللي بتتمدّ بداية الخبرة.

    kind: «full» المدة كاملة، «half» نص المدة.
    المدة الكاملة: من حقول سنة/شهر/يوم لو مكتوبة، وإلا من مدة القرار (من/إلى) شاملة الطرفين.
    نص المدة: من مدة القرار ÷ 2، وبتُقرَّب لأعلى لو طلع كسر يوم (والتقريب بيظهر في الشاشة).

    بيرجع (dict أو None، مصدر المدة، سبب التوقف).
    """
    span = None
    if from_date and to_date:
        if to_date < from_date:
            return None, "", "تاريخ نهاية الإجازة قبل بدايتها"
        span = (to_date - from_date).days + 1
    y, m, d = _to_int(years), _to_int(months), _to_int(days)
    if kind == "half":
        if span is None:
            return None, "", "نصف وقت: مدة الإجازة (من تاريخ / إلى تاريخ) مطلوبة لحساب نص المدة"
        exact = span / 2
        used = roundup(exact)
        source = "نصف المدة (%d يوم ÷ 2 = %s)" % (span, ("%g" % exact))
        if used != exact:
            source += " — اتقرّبت لـ%d يوم" % used
        if y or m or d:
            source += " — حقول سنة/شهر/يوم مش مستخدمة في نصف الوقت"
        return {"years": 0, "months": 0, "days": used, "half_of": span}, source, ""
    if y or m or d:
        return {"years": y, "months": m, "days": d}, "من حقول القرار", ""
    if span is not None:
        return {"years": 0, "months": 0, "days": span}, "من مدة الإجازة (من/إلى)", ""
    return None, "", "مدة الإجازة غير مسجلة"


def leave_working(start, years, months, days):
    """ورقة الإجازة بخطوتها."""
    if start is None:
        return {"start": None, "adjusted": None, "held": "بداية الخبرة غير مسجلة"}
    adjusted = shift_ymd(start, years, months, days)
    return {"start": start, "adjusted": adjusted, "held": ""}


# ---------------------------------------------------------------------------
# قراءة القرارات
# ---------------------------------------------------------------------------


def settlement_types(conn):
    return [SETTLEMENT_MARK]


def _split_types(raw):
    return [part.strip() for part in re.split(r"[;\n,،]+", raw or "") if part.strip()]


def leave_types(conn):
    """أنواع الإجازات اللي بتعدّل الخبرة كاملة المدة (من الإعدادات)."""
    return _split_types(db.get_setting(conn, "experience_leave_types", FULL_LEAVE_DEFAULT))


def half_leave_types(conn):
    """أنواع الإجازات اللي بتعدّل الخبرة بنص المدة (من الإعدادات)."""
    return _split_types(db.get_setting(conn, "experience_leave_half_types", HALF_LEAVE_DEFAULT))


def is_settlement(decision_type, marks=None):
    text = _norm(decision_type)
    if not text:
        return False
    return any(mark in text for mark in (marks or [SETTLEMENT_MARK]))


def leave_kind(decision_type, full=None, half=None):
    """نوع الإجازة: «full» مدة كاملة، «half» نص المدة، أو "" مش إجازة بتعدّل الخبرة.

    المطابقة بتشيل «ال» والهمزات، فـ«إجازة رعاية طفل» تطابق «اجازة رعايه طفل»،
    و«نصف الوقت» تطابق «نصف وقت». القرارات اللي بتبدأ بـ«إنهاء» أو «إلغاء» أو «قطع»
    بتتكلم عن إجازة قائمة، فمش بتتعدّ إجازة جديدة.
    """
    text = _norm(decision_type)
    if not text:
        return ""
    for closer in LEAVE_CLOSERS:
        if text.startswith(closer) or (" " + closer) in text:
            return ""
    field = key(decision_type)
    for name in (half if half is not None else _split_types(HALF_LEAVE_DEFAULT)):
        if key(name) and key(name) in field:
            return "half"
    for name in (full if full is not None else _split_types(FULL_LEAVE_DEFAULT)):
        if key(name) and key(name) in field:
            return "full"
    return ""


def _decisions(conn):
    rows = conn.execute(
        "SELECT * FROM decisions WHERE COALESCE(canceled,0)=0"
        " AND decision_type IS NOT NULL AND TRIM(decision_type)<>''"
        " ORDER BY substr(COALESCE(from_date,''),1,10), id").fetchall()
    return [dict(row) for row in rows]


def _employees(conn, codes):
    if not codes:
        return {}
    out = {}
    marks = ", ".join("?" for _ in codes)
    for row in conn.execute("SELECT code, experience_start, hire_date, company_start"
                            " FROM employees WHERE code IN (%s)" % marks, list(codes)):
        out[norm_code(row["code"])] = dict(row)
    return out


def adjustments(conn, codes=None):
    """تعديلات بداية الخبرة لكل موظف: التسويات والإجازات بالترتيب الزمني.

    codes: لو محدد، بيتحسب للموظفين دول بس.
    بيرجع {كود: {"original", "adjusted", "note", "steps", "held"}}.
    """
    wanted = {norm_code(code) for code in codes} if codes else None
    marks = settlement_types(conn)
    full = leave_types(conn)
    half = half_leave_types(conn)
    rows = _decisions(conn)
    relevant = []
    for row in rows:
        kind = row.get("decision_type")
        if is_settlement(kind, marks):
            row["_kind"] = "settlement"
        else:
            leave = leave_kind(kind, full, half)
            if not leave:
                continue
            row["_kind"] = leave
        code = norm_code(row.get("employee_code"))
        if not code or (wanted is not None and code not in wanted):
            continue
        row["_code"] = code
        relevant.append(row)
    employees = _employees(conn, {row["_code"] for row in relevant})
    result = {}
    for row in relevant:
        code = row["_code"]
        if code not in result:
            employee = employees.get(code) or {}
            result[code] = {"original": rules.parse_date(employee.get("experience_start")),
                            "hire_date": rules.parse_date(employee.get("hire_date")
                                                          or employee.get("company_start")),
                            "employee_missing": code not in employees,
                            "adjusted": rules.parse_date(employee.get("experience_start")),
                            "steps": [], "held": []}
        item = result[code]
        start = item["adjusted"]
        when = rules.parse_date(row.get("from_date"))
        if row["_kind"] == "settlement":
            work = settlement_working(start, item["hire_date"], when, (row.get("experience_counted") or "").strip(),
                                      base_source="بداية الخبرة السارية")
            step = {"kind": "settlement", "decision_id": row.get("id"),
                    "decision_type": (row.get("decision_type") or "").strip(),
                    "decision_no": row.get("decision_no"), "date": when, "work": work}
            if work["held"]:
                item["held"].append({"decision_id": row.get("id"), "type": step["decision_type"],
                                     "date": when.isoformat() if when else "", "reason": work["held"]})
            else:
                item["adjusted"] = work["adjusted"]
            item["steps"].append(step)
        else:
            amount, source, problem = leave_amount(row["_kind"], row.get("leave_years"),
                                                   row.get("leave_months"), row.get("leave_days"),
                                                   when, rules.parse_date(row.get("to_date")))
            step = {"kind": "leave", "leave_kind": row["_kind"], "decision_id": row.get("id"),
                    "decision_type": (row.get("decision_type") or "").strip(),
                    "decision_no": row.get("decision_no"), "date": when,
                    "amount": amount, "amount_source": source, "problem": problem}
            if problem:
                item["held"].append({"decision_id": row.get("id"), "type": step["decision_type"],
                                     "date": when.isoformat() if when else "", "reason": problem})
            else:
                work = leave_working(start, amount["years"], amount["months"], amount["days"])
                step["work"] = work
                if work["held"]:
                    item["held"].append({"decision_id": row.get("id"), "type": step["decision_type"],
                                         "date": when.isoformat() if when else "",
                                         "reason": work["held"]})
                else:
                    item["adjusted"] = work["adjusted"]
            item["steps"].append(step)
    for code, item in result.items():
        item["note"] = note_for(item)
    return result


def note_for(item):
    """جملة قصيرة تشرح إزاي بداية الخبرة اتغيرت (أو فاضية لو ما اتغيرتش)."""
    parts = []
    for step in item.get("steps") or []:
        if step["kind"] == "settlement":
            work = step["work"]
            if work["held"]:
                continue
            parts.append("تسوية %s: بداية الخبرة %s" % (
                work["settlement_date"].isoformat(), work["adjusted"].isoformat()))
        else:
            work = step.get("work")
            if not work or work["held"]:
                continue
            amount = step["amount"]
            parts.append("إجازة %d سنة و%d شهر و%d يوم: بداية الخبرة %s" % (
                amount["years"], amount["months"], amount["days"],
                work["adjusted"].isoformat()))
    return " · ".join(parts)


def refresh_stored(conn, codes=None):
    """يحسب بداية الخبرة المعدّلة ويخزّنها على الموظف (employees.experience_start_adjusted).

    ده المكان الوحيد اللي بيكتب العمود: كل مسار بيغيّر قرار (إضافة/تعديل/حذف/استرجاع/
    استيراد) بينادي الدالة دي للموظف صاحب القرار، فالقيمة المخزّنة ما بتخرجش عن
    الحساب من القرارات. الموظف اللي مالهوش قرارات بتتخزن له بدايته الأصلية.
    """
    data = adjustments(conn, codes)
    for code, item in data.items():
        value = item["adjusted"].isoformat() if item["adjusted"] else None
        conn.execute("UPDATE employees SET experience_start_adjusted=? WHERE TRIM(code)=?",
                     (value, code))
    if codes is None:
        # الموظفين اللي مالهومش قرارات: العمود = بدايته الأصلية
        conn.execute("UPDATE employees SET experience_start_adjusted=experience_start"
                     " WHERE TRIM(COALESCE(code,''))<>''"
                     " AND TRIM(COALESCE(code,'')) NOT IN"
                     " (SELECT DISTINCT TRIM(COALESCE(employee_code,'')) FROM decisions)")
    return len(data)


def refresh_all(conn):
    """إعادة حساب العمود لكل الموظفين (تُستدعى عند الترقية/الاستيراد وزر «أعد الحساب»)."""
    return refresh_stored(conn, None)


def effective(conn, codes=None):
    """بداية الخبرة السارية للحسابات: بتقرا العمود المخزّن، والشرح بيتحسب للعرض بس."""
    data = adjustments(conn, codes)
    stored = {}
    if data:
        marks = ",".join("?" for _ in data)
        for row in conn.execute("SELECT TRIM(code) c, experience_start_adjusted v,"
                                " experience_start o FROM employees WHERE TRIM(code) IN (%s)"
                                % marks, list(data.keys())):
            stored[row["c"]] = row
    out = {}
    for code, item in data.items():
        row = stored.get(code)
        value = rules.parse_date(row["v"]) if row is not None else None
        out[code] = {"original": item["original"],
                     "adjusted": value if value is not None else item["adjusted"],
                     "stored": value is not None,
                     "note": item["note"], "held": item["held"]}
    return out


def detail_rows(conn, codes=None):
    """صف لكل قرار بيعدّل الخبرة، بخطوته ونتيجته وسبب التوقف لو فيه.

    الشاشة بتعرض الصفوف دي زي ما هي؛ ما فيهاش أي حساب تاني.
    """
    names = {}
    for row in conn.execute("SELECT employee_code, employee_name, decision_type, decision_no,"
                            " from_date, to_date FROM decisions"):
        key = norm_code(row["employee_code"])
        if key and row["employee_name"]:
            names[key] = row["employee_name"]
    out = []
    for code, item in adjustments(conn, codes).items():
        held = {entry["decision_id"]: entry["reason"] for entry in item["held"]}
        for step in item["steps"]:
            work = step.get("work") or {}
            out.append({
                "code": code,
                "name": names.get(code, ""),
                "decision_id": step["decision_id"],
                "type": step["decision_type"],
                "decision_no": step.get("decision_no") or "",
                "kind": step["kind"],
                "date": step["date"].isoformat() if step.get("date") else "",
                "amount": step.get("amount"),
                "amount_source": step.get("amount_source") or "",
                "work": work,
                "held": held.get(step["decision_id"], ""),
                "adjusted": (work.get("adjusted").isoformat()
                             if work.get("adjusted") else ""),
                "start": (work.get("start").isoformat() if work.get("start") else
                          (work.get("base").isoformat() if work.get("base") else "")),
            })
    return out


def years_text(days):
    """تحويل عدد أيام لمدة مقروءة (365 يوم للسنة و30 للشهر) — تقديري ومكتوب على الشاشة."""
    total = int(days or 0)
    years, rest = divmod(total, 365)
    months, days_left = divmod(rest, 30)
    return "%d سنة و%d شهر و%d يوم" % (years, months, days_left)


def leave_summary(conn, code):
    """إجمالي الإجازات والإيقاف المسجلة للموظف، بالمدة اللي اتحسبت على الخبرة.

    بيرجع: أنواع بعددها وأيامها، المدة الكاملة ونص المدة منفصلين، الإجمالي بالأيام
    وبالسنين، وبداية الخبرة بعد التعديل، والقرارات اللي ما اتحسبتش وأسبابها.
    """
    item = adjustments(conn, [code]).get(norm_code(code))
    summary = {"found": bool(item), "types": [], "days_full": 0, "days_half": 0,
               "days_total": 0, "years_text": "0 سنة و0 شهر و0 يوم", "years": 0.0,
               "adjusted": None, "note": "", "held": [], "steps": 0}
    if not item:
        return summary
    groups = {}
    for step in item["steps"]:
        if step["kind"] != "leave":
            continue
        work = step.get("work") or {}
        amount = step.get("amount")
        if step.get("problem") or not amount or work.get("held"):
            continue
        summary["steps"] += 1
        entry = groups.setdefault(step["decision_type"],
                                  {"type": step["decision_type"],
                                   "kind": step.get("leave_kind") or "full",
                                   "count": 0, "days": 0, "span": 0, "from": "", "to": ""})
        entry["count"] += 1
        entry["days"] += int(amount.get("days") or 0)
        entry["span"] += int(amount.get("half_of") or amount.get("days") or 0)
        if step.get("date") and not entry["from"]:
            entry["from"] = step["date"].isoformat()
        if step.get("date"):
            entry["to"] = step["date"].isoformat()
        if entry["kind"] == "half":
            summary["days_half"] += int(amount.get("days") or 0)
        else:
            summary["days_full"] += int(amount.get("days") or 0)
    summary["types"] = sorted(groups.values(), key=lambda row: -row["days"])
    summary["days_total"] = summary["days_full"] + summary["days_half"]
    summary["years_text"] = years_text(summary["days_total"])
    summary["years"] = round(summary["days_total"] / 365.0, 2)
    summary["adjusted"] = item["adjusted"]
    summary["note"] = item["note"]
    summary["held"] = item["held"]
    return summary
