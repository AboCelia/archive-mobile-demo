"""توحيد شكل النص للمقارنة فقط (المخزَّن ما بيتغيرش)، وقاعدة التواريخ: يوم كامل بس."""
import re
from datetime import date, datetime

# أرقام عربية-هندية/فارسية → لاتينية، عشان التاريخ يتقري في أي صيغة
_TO_LATIN = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹", "01234567890123456789")

# تاريخ كامل بيوم وشهر وسنة، وممكن يكون معاه وقت أو لا
_DAY_ONLY = re.compile(
    r"^(\d{4})-(\d{1,2})-(\d{1,2})"
    r"(?:[ T]\d{1,2}:\d{2}(?::\d{2}(?:\.\d+)?)?)?$")


# التاريخ المعروض: يوم/شهر/سنة (٢٠/١٢/٢٠٢٦ أو 20/12/2026)
_DAY_FIRST = re.compile(r"^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$")


def display_date(value, arabic=False):
    """التاريخ زي ما بيتعرض للمستخدم: dd/mm/yyyy.

    بيتعامل مع المخزَّن (YYYY-MM-DD) ومع أي تاريخ جاي من ملف، وبيرجع النص زي ما هو
    لو مش تاريخ (مفيش قص لأي كلام).
    """
    text = date_only(value)
    if not text:
        return ""
    match = _DAY_ONLY.match(text)
    if match:
        year, month, day = match.groups()
        shown = "%02d/%02d/%04d" % (int(day), int(month), int(year))
    else:
        other = _DAY_FIRST.match(text)
        if not other:
            return text
        day, month, year = other.groups()
        shown = "%02d/%02d/%04d" % (int(day), int(month), int(year))
    return arabic_digits(shown) if arabic else shown


def number(value, arabic=True):
    """رقم للعرض: الصحيح من غير «.0» (٣)، والكسر بكسره (٢.٥)، بأرقام عربية-هندية."""
    if value is None or value == "":
        return ""
    if isinstance(value, bool):
        return str(value)
    try:
        number_value = float(value)
    except (TypeError, ValueError):
        return str(value)
    if number_value == int(number_value):
        shown = str(int(number_value))
    else:
        shown = ("%.3f" % number_value).rstrip("0").rstrip(".")
    return arabic_digits(shown) if arabic else shown


def arabic_digits(text):
    """أرقام عربية-هندية (١٢٣) زي الورقة المطبوعة. الصفر بيتحوّل لـ«٠» مش لنص فاضي."""
    if text is None:
        return ""
    return str(text).translate(str.maketrans("0123456789", "٠١٢٣٤٥٦٧٨٩"))


def date_only(value):
    """التاريخ كيوم كامل `YYYY-MM-DD` من غير أي جزء وقت.

    البرنامج كله بيتعامل بالتواريخ كأيام (تاريخ الإرسال، من تاريخ، تاريخ الرد...)،
    فلو القيمة جايه من Excel كـ datetime أو نص فيه وقت بناخد اليوم بس. أي نص تاني
    بيرجع زي ما هو (مفيش قص لأجزاء وسط الكلام).
    """
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, date):
        return value.strftime("%Y-%m-%d")
    text = str(value).strip()
    if not text:
        return ""
    text = text.translate(_TO_LATIN)        # ٢٠/١٢/٢٠٢٦ → 20/12/2026
    match = _DAY_ONLY.match(text)
    if match:
        year, month, day = match.groups()
        return "%04d-%02d-%02d" % (int(year), int(month), int(day))
    if re.match(r"^\d{8}$", text):        # 20122026 = 20/12/2026 (الكتابة السريعة)
        return "%s-%s-%s" % (text[4:], text[2:4], text[0:2])
    day_first = _DAY_FIRST.match(text)
    if day_first:                       # تاريخ مكتوب يوم/شهر/سنة (تصديرنا أو ملفه)
        day, month, year = day_first.groups()
        return "%04d-%02d-%02d" % (int(year), int(month), int(day))
    return text


def normalize(name):
    """يشيل التطويل والتشكيل، ويوحّد الهمزات والتاء المربوطة والياء والمسافات."""
    text = (name or "").strip()
    text = text.replace("\u0640", "")
    text = re.sub(r"[\u064B-\u0652]", "", text)
    text = re.sub(r"[أإآٱ]", "ا", text)
    text = text.replace("ة", "ه").replace("ى", "ي").replace("ئ", "ي").replace("ؤ", "و")
    text = re.sub(r"\s+", " ", text)
    return text.strip()


def safe_text(value):
    """يحوّل أي قيمة خلية إلى نص من غير ما يقع.

    تصدير Access بيطلع الأرقام والتواريخ كأرقام وتواريخ فعلية، ونداء .strip()
    عليها بيرمي AttributeError ويوقّع الاستيراد كله بـ 500.
    """
    if value is None:
        return ""
    if isinstance(value, (datetime, date)):
        return date_only(value)          # تواريخ Excel بتيجي datetime — بنخزن اليوم بس
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return repair_control_bytes(str(value).strip())


def repair_control_bytes(text):
    """يرجّع العربي اللي اتقرأ بايت بايت من الأكسس.

    الحروف اللاتينية بتفضل زي ما هي، وكل حرف عربي جاي كزوج بايتات (low, high)
    بيتجمع تاني لحرفه. مثال حقيقي من جدول الصور:
    'B\x06H\x06E\x06' = «قوميس». من غير الإصلاح ده المسار بيفضل رمز غريب
    والصورة مش بتتلاقى على القرص.
    """
    if not text or not any(ord(ch) < 32 and ch not in "\t\n\r" for ch in text):
        return text
    out, index, total = [], 0, len(text)
    while index < total:
        ch = text[index]
        code = ord(ch)
        nxt = text[index + 1] if index + 1 < total else ""
        ncode = ord(nxt) if nxt else -1
        pair = code >= 128 or (0 <= ncode < 32 and nxt not in "\t\n\r")
        if pair and index + 1 < total:
            out.append(chr((code & 0xFF) | ((ncode & 0xFF) << 8)))
            index += 2
        else:
            out.append(ch)
            index += 1
    return "".join(out)
