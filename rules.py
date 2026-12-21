"""قواعد العمل المستخرجة من ملف Access الأصلي.

كل قاعدة هنا مأخوذة من تعريف استعلام أو ماكرو في قاعدة Access، وليست اجتهادًا.
المصدر مكتوب أعلى كل دالة حتى يمكن الرجوع إليه.
"""
from datetime import date, datetime

# ---------------------------------------------------------------------------
# أدوات تواريخ تحاكي دوال Access
# ---------------------------------------------------------------------------


def parse_date(value):
    """يحوّل نص تاريخ إلى date، ويرجع None لو القيمة فاضية."""
    if value in (None, "", "None"):
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = str(value).strip()
    if not text:
        return None
    text = text.replace("T00:00", "").replace("Z", "")
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%Y-%m-%d %H:%M:%S", "%m/%d/%Y", "%Y/%m/%d"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    try:
        return datetime.fromisoformat(text).date()
    except ValueError:
        return None


def dateadd_years(d, years):
    """مثل DateAdd("yyyy", n, d) في Access: 29 فبراير يتحول إلى 28."""
    if d is None:
        return None
    years = int(years or 0)
    try:
        return d.replace(year=d.year + years)
    except ValueError:
        return d.replace(year=d.year + years, day=28)


def datediff_years(start, asof):
    """مثل DateDiff("yyyy", start, asof) في Access: فرق السنوات الميلادية.

    لاحظ أن Access يحسب حدود السنوات لا السنوات الكاملة: من 2004-12-25 إلى
    2026-01-01 يساوي 22 سنة وليس 21.
    """
    if start is None or asof is None:
        return None
    return asof.year - start.year


def full_years(start, asof):
    """عدد السنوات الكاملة (بعد تاريخ الذكرى)."""
    if start is None or asof is None:
        return None
    diff = asof.year - start.year
    try:
        anniversary = date(asof.year, start.month, start.day)
    except ValueError:            # 29 فبراير في سنة غير كبيسة
        anniversary = date(asof.year, start.month, 28)
    if asof < anniversary:
        diff -= 1
    return diff


def years_since(start, asof, full_year_mode=False):
    """عدد السنوات المستخدم في حساب الترقيات.

    الوضع الافتراضي (full_year_mode=False) هو الذي يطابق نتائج جدول «ترقيات»
    المحفوظ في ملفه: فرق السنوات الميلادية + سنة إذا لم يكن تاريخ الذكرى قد جاء
    بعد (نفس صورة المعادلة في الاستعلام الأصلي).

    الوضع الآخر (full_year_mode=True) يحسب السنوات الكاملة فقط، وهو الأقرب
    للمعنى الوظيفي، ويُستخدم عند اختيار «السنوات الكاملة» في الإعدادات.
    """
    if full_year_mode:
        return full_years(start, asof)
    if start is None or asof is None:
        return None
    diff = datediff_years(start, asof)
    try:
        anniversary = date(asof.year, start.month, start.day)
    except ValueError:
        anniversary = date(asof.year, start.month, 28)
    if asof < anniversary:
        diff += 1
    return diff


# ---------------------------------------------------------------------------
# قواعد الترقيات
# المصدر: استعلام «استعلام ترقية» و«استعلام ترقية 2» في قاعدة Access،
# وجدول «كود الوظائف» الذي يحدد عدد سنين الترقية والوظيفة المرشح عليها.
# ---------------------------------------------------------------------------

MIN_YEARS_BETWEEN_PROMOTIONS = 2          # شرط «فرق السنتين >= 2»
SPECIAL_RULE_YEARS = 4                    # شرط «ضوابط جديدة» = فرق السنتين >= 4

# النصوص كما هي في الاستعلام الأصلي بالحرف (المسافات حول الشرطة المائلة مهمة)
SPECIAL_RULE_JOBS = {
    "مدير ادارة/منسق ممتاز": "ترقية مدير إدارة — ضوابط جديدة",
    "مدير عام مساعد / خبير": "ترقية مدير عام مساعد — ضوابط جديدة",
}

ZERO_DATE = date(1899, 12, 30)            # تاريخ الصفر في Access


def _not_eligible_note(last_promo, due_date, years_experience, years_required, as_of):
    """سبب عدم الاستحقاق بنص عربي قصير — للملاحظات في الشاشة والتصدير والطباعة."""
    if last_promo is None:
        return "مفيش تاريخ ترقية مسجل"
    if due_date is not None and due_date > as_of:
        months = (due_date.year - as_of.year) * 12 + (due_date.month - as_of.month)
        if months <= 0:
            remaining = "أقل من شهر"
        elif months < 12:
            remaining = "%d شهر" % months
        else:
            years, rest = divmod(months, 12)
            remaining = "%d سنة" % years
            if rest:
                remaining += " و%d شهر" % rest
        return "يتبقى %s على الاستحقاق (آخر ترقية: %s)" % (remaining, last_promo.strftime("%d/%m/%Y"))
    if years_experience is not None and years_experience < years_required:
        return "سنوات الخبرة أقل من المطلوب (%s من %s)" % (years_experience, years_required)
    return "لسه ما استوفاش شرط الاستحقاق"


def compute_promotions(employees, job_codes, as_of, min_years=None, full_year_mode=False,
                       adjustments=None):
    """يحسب استحقاق الترقية لكل موظف حتى تاريخ معيّن.

    employees: صفوف جدول الموظفين (dict أو sqlite3.Row)
    job_codes: قاموس {اسم الوظيفة: صف كود الوظائف}
    as_of: تاريخ الحساب (date)
    full_year_mode: False = مطابقة Access تمامًا (افتراضي)، True = سنوات كاملة
    adjustments: {رقم الأداء: {"adjusted": date، "note": نص}} = بداية الخبرة بعد التعديل
                 (تسوية أو إجازة خاصة مسجلة في القرارات). لو مفيش، بيُستخدم تاريخ
                 بداية الخبرة المسجل في ملفه زي ما هو.

    يرجع (results, excluded) حيث excluded قائمة بأسباب الاستبعاد.
    """
    gap = MIN_YEARS_BETWEEN_PROMOTIONS if min_years is None else int(min_years)
    results = []
    excluded = []
    for emp in employees:
        code = emp["code"] or ""
        name = emp["name"] or ""
        # منتهي الخدمة بيتشال من جدول الترقيات خالص (قرار المستخدم ٢٠/١٢/٢٠٢٦)
        try:
            ended_on = parse_date(emp["end_date"])
        except (IndexError, KeyError):
            ended_on = None
        if ended_on is not None:
            excluded.append({"employee_code": code, "employee_name": name,
                             "reason": "منتهي الخدمة", "ended": True,
                             "end_date": ended_on.isoformat()})
            continue
        job_title = (emp["job_code_title"] or "").strip()
        if not job_title:
            excluded.append({"employee_code": code, "employee_name": name,
                             "reason": "لا توجد وظيفة مسجلة في خانة «الوظائف»"})
            continue
        code_row = job_codes.get(job_title)
        if code_row is None:
            excluded.append({"employee_code": code, "employee_name": name,
                             "reason": "الوظيفة «%s» غير موجودة في جدول كود الوظائف" % job_title})
            continue
        experience_start = parse_date(emp["experience_start"])
        adjust = (adjustments or {}).get(str(code).strip()) or {}
        adjusted_start = parse_date(adjust.get("adjusted"))
        if adjusted_start is not None:
            experience_start = adjusted_start
        if experience_start is None:
            excluded.append({"employee_code": code, "employee_name": name,
                             "reason": "تاريخ بداية الخبرة غير مسجل"})
            continue

        warnings = []
        last_promo = parse_date(emp["last_promotion_date"])
        if last_promo is None:
            warnings.append("تاريخ آخر ترقية غير مسجل — شرط السنتين لا يتحقق")
        elif last_promo == ZERO_DATE:
            warnings.append("تاريخ آخر ترقية مسجل بتاريخ صفر (1899-12-30) — يعطي فرق سنين غير واقعي")

        years_required = code_row["years_required"] or 0
        years_experience = years_since(experience_start, as_of, full_year_mode)
        two_year_diff = years_since(last_promo, as_of, full_year_mode) if last_promo else None

        r_two_years = 1 if (two_year_diff is not None and two_year_diff >= gap) else 0
        r_experience = 1 if (years_experience is not None and years_experience >= years_required) else 0
        r_secondment = 1 if (emp["secondment"] or "").strip() == "(ندب)" else 0
        r_both = 1 if (r_two_years and r_experience) else 0
        result = 1 if (r_both or r_secondment) else 0
        eligibility = "يستحق" if result else "لايستحق"

        due_by_experience = dateadd_years(experience_start, years_required)
        due_by_last_promo = dateadd_years(last_promo, gap) if last_promo else None
        due_date = max([d for d in (due_by_experience, due_by_last_promo) if d], default=None)

        # الضوابط الجديدة: عمودان منفصلان في Access، لا يغيّران عمود «الاستحقاق»
        candidate_job = (code_row["next_title"] or "").strip()
        special_flag = ""
        special_rule = ""
        if candidate_job in SPECIAL_RULE_JOBS and two_year_diff is not None \
                and two_year_diff >= SPECIAL_RULE_YEARS:
            special_flag = "يستحق"
            special_rule = SPECIAL_RULE_JOBS[candidate_job]

        results.append({
            "employee_code": code,
            "employee_name": name,
            "job_title": emp["job_title"],
            "region": emp["region"],
            "technical_dep": emp["technical_dep"],
            "grade": emp["grade"],
            "experience_start": experience_start.isoformat(),
            "experience_start_original": parse_date(emp["experience_start"]).isoformat()
                                         if parse_date(emp["experience_start"]) else "",
            "experience_start_adjusted": adjusted_start.isoformat() if adjusted_start else "",
            "experience_note": adjust.get("note") or "",
            "last_promotion_date": last_promo.isoformat() if last_promo else "",
            "job_code_title": job_title,
            "years_required": years_required,
            "years_experience": years_experience if years_experience is not None else 0,
            "two_year_diff": two_year_diff if two_year_diff is not None else 0,
            "r_two_years": r_two_years,
            "r_experience": r_experience,
            "r_secondment": r_secondment,
            "r_both": r_both,
            "result": result,
            "eligibility": eligibility,
            "candidate_job": candidate_job,
            "special_flag": special_flag,
            "special_rule": special_rule,
            "due_date": due_date.isoformat() if due_date else "",
            "warnings": "; ".join(warnings),
            "note_text": "" if result else _not_eligible_note(
                last_promo, due_date, years_experience, years_required, as_of),
        })
    results.sort(key=lambda r: (r["eligibility"] != "يستحق", str(r["employee_code"])))
    return results, excluded


PROMOTION_RULES_TEXT = [
    ("شرط المدة بين الترقيات",
     "لا تُحسب الترقية إلا إذا كان فرق السنوات من تاريخ آخر ترقية سنتين أو أكثر."),
    ("شرط الخبرة",
     "فرق السنوات من تاريخ بداية الخبرة حتى تاريخ الحساب يجب أن يكون مساويًا أو أكبر من "
     "«عدد سنين الترقية» المسجل في جدول كود الوظائف لوظيفة الموظف الحالية."),
    ("طريقة حساب السنوات",
     "الوضع الافتراضي «مطابقة نتائج الملف»: فرق السنوات الميلادية، ويُضاف سنة إذا لم يكن تاريخ "
     "الذكرى قد جاء بعد (من 2004-12-25 إلى 2026-01-01 = 23). هذا هو ما يطابق الأرقام المحفوظة في "
     "جدول «ترقيات» بملفه (تطابق 97.6% في فرق السنتين و99.5% في الاستحقاق). "
     "وهناك وضع «السنوات الكاملة» (21 في المثال) وهو الأدق وظيفيًا وأشد تحفظًا، ويُختار من إعدادات النظام. "
     "الصيغة الحرفية في استعلام Access تعطي 21 أيضًا، لذلك يُستحسن تأكيد أي الوضعين تريد قبل الاعتماد على النتيجة."),
    ("الندب",
     "الموظف المسجل في خانة الندب في ملفه بالقيمة «(ندب)» يُعتبر مستحقًا بغض النظر عن شرطي الخبرة والسنتين. "
     "وجود «(ندب)» داخل اسم الوظيفة نفسها شيء مختلف: هذه وظيفة أخرى في جدول كود الوظائف ولها سنين ترقية خاصة."),
    ("النتيجة",
     "يستحق = (شرط السنتين وشرط الخبرة) أو (ندب). وإلا يكون «لايستحق»."),
    ("تاريخ الاستحقاق",
     "هو الأحدث بين: تاريخ بداية الخبرة + عدد سنين الترقية، وتاريخ آخر ترقية + سنتين. "
     "وهو بيان مساعد، وقد يكون في المستقبل حتى لو كان الموظف مستحقًا بالندب أو بالضوابط الجديدة."),
    ("الضوابط الجديدة",
     "عمودان منفصلان في الملف الأصلي: لو كانت الوظيفة المرشح عليها «مدير ادارة/منسق ممتاز» أو "
     "«مدير عام مساعد / خبير» وكان فرق السنتين 4 سنوات أو أكثر، يظهر «يستحق» في عمود الضوابط الجديدة، "
     "ولا يتغيّر عمود الاستحقاق الأساسي. البرنامج يعرضهما منفصلين مثل الأصل."),
    ("بداية الخبرة بعد التعديل",
     "الترقيات بتتحسب من تاريخ بداية الخبرة بعد التعديل، مش من المسجل في الملف لو فيه قرار يعدّله. "
     "قرار نوعه فيه «تسوية» بيعيد تحديد بداية الخبرة بمعادلة ملف «تسويات واجازات»: "
     "فرق الخبرة = نصف المدة من بداية الخبرة لتاريخ التسوية + 2 يوم، ويُقرَّب لأعلى، ثم "
     "بداية الخبرة = تاريخ التسوية − التقريب (بحد أقصى 1825 يوم = 5 سنين). "
     "وقرارات الإجازة (خاصة، رعاية طفل، إيقاف) بتمدّ بداية الخبرة بمدة الإجازة كاملة، "
     "و«نصف وقت» بنص المدة. الترتيب بالتاريخ. القرارات الناقصة بتتوقف وتظهر بسببها ولا تدخل الحساب."),
    ("الاستبعاد",
     "الموظف الذي ليس له تاريخ بداية خبرة، أو وظيفته غير موجودة في جدول كود الوظائف، لا يدخل الحساب، "
     "ويظهر في قائمة «مستبعدون وأسبابهم» أسفل الشاشة."),
]
