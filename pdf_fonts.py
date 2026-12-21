"""اختيار خط الـPDF: خط نسخ عربي مرفق مع البرنامج، وقابل للتغيير من الإعدادات.

الافتراضي: Noto Naskh Arabic (مرفق في مجلد fonts). المستخدم يقدر يكتب اسم ملف خط
تاني (زي خط Access اللي بيستخدمه) ولو الملف موجود في fonts بيتسجل مكانه. لو الملف
مش موجود بنرجع للافتراضي وبنسجّل ده، عشان الطباعة ما تفشلش أبدًا.

الإعداد اسمه report_font وممكن يكون:
- اسم ملف: NotoNaskhArabic-Regular.ttf
- اسم عائلة معروف: naskh / amiri / dejavu
"""
import os

import db

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
FONTS_DIR = os.path.join(BASE_DIR, "fonts")

SETTING = "report_font"

FAMILIES = {
    # نفس خط البرنامج (طلب المستخدم ٢١/١٢): المطبوع يبقى بنفس شكل الشاشة
    "plex": ("IBMPlexSansArabic-Regular.ttf", "IBMPlexSansArabic-Bold.ttf",
             "IBM Plex Sans Arabic"),
    "naskh": ("NotoNaskhArabic-Regular.ttf", "NotoNaskhArabic-Bold.ttf", "Noto Naskh Arabic"),
    "amiri": ("Amiri-Regular.ttf", "Amiri-Bold.ttf", "Amiri"),
    "dejavu": ("DejaVuSans.ttf", "DejaVuSans-Bold.ttf", "DejaVu Sans"),
}
DEFAULT = "plex"

_registered = {}


def _db_path():
    try:
        from flask import current_app
        return current_app.config.get("DB_PATH")
    except Exception:                      # noqa: BLE001 — بره سياق التطبيق (سكربتات)
        return None


def setting_value():
    """اسم الخط المختار من الإعدادات."""
    conn = None
    try:
        conn = db.connect(_db_path())
        value = db.get_setting(conn, SETTING, DEFAULT) or DEFAULT
    except Exception:                      # noqa: BLE001
        value = DEFAULT
    finally:
        if conn is not None:
            conn.close()
    return str(value).strip()


def bundled():
    """كل ملفات الخطوط المتاحة في مجلد fonts."""
    try:
        return sorted(name for name in os.listdir(FONTS_DIR) if name.lower().endswith(".ttf"))
    except OSError:
        return []


def resolve(value=None):
    """يرجّع (ملف العادي، ملف العريض، اسم العائلة، هل رجعنا للافتراضي)."""
    value = (value if value is not None else setting_value()) or DEFAULT
    key = value.strip().lower()
    if key in FAMILIES:
        regular, bold, family = FAMILIES[key]
        return (os.path.join(FONTS_DIR, regular), os.path.join(FONTS_DIR, bold), family, False)
    candidate = value if value.lower().endswith(".ttf") else value + ".ttf"
    path = os.path.join(FONTS_DIR, os.path.basename(candidate))
    if os.path.exists(path):
        bold_name = candidate.replace("-Regular", "-Bold")
        bold_path = os.path.join(FONTS_DIR, os.path.basename(bold_name))
        if not os.path.exists(bold_path):
            bold_path = ""
        return path, bold_path, os.path.splitext(os.path.basename(candidate))[0], False
    regular, bold, family = FAMILIES[DEFAULT]
    return (os.path.join(FONTS_DIR, regular), os.path.join(FONTS_DIR, bold), family, True)


FALLBACK_FILE = "DejaVuSans.ttf"
FALLBACK_NAME = "Arabic-Fallback"

# حروف مش موجودة في خط نسخ وليها مقابل عربي
SUBSTITUTES = {"-": "\u2010", ";": "\u061b", "%": "\u066a"}

_cmap_cache = {}


def primary_cmap():
    """خريطة الحروف الموجودة في الخط الحالي (أو None لو مش معروف)."""
    regular = resolve()[0]
    if regular in _cmap_cache:
        return _cmap_cache[regular]
    cmap = None
    try:
        from fontTools.ttLib import TTFont
        cmap = set(TTFont(regular).getBestCmap().keys())
    except Exception:                      # noqa: BLE001 — من غير fontTools بنكمل
        cmap = None
    _cmap_cache[regular] = cmap
    return cmap


def fallback_available():
    return os.path.exists(os.path.join(FONTS_DIR, FALLBACK_FILE))


def register():
    """يسجّل الخط الحالي في reportlab بأسماء Arabic / Arabic-Bold."""
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    regular, bold, family, fell_back = resolve()
    key = (regular, bold)
    if _registered.get("key") != key:
        for name in ("Arabic", "Arabic-Bold"):
            try:
                pdfmetrics.unregisterFont(name)
            except Exception:              # noqa: BLE001 — مش مسجل أصلًا
                pass
        if os.path.exists(regular):
            pdfmetrics.registerFont(TTFont("Arabic", regular))
        if bold and os.path.exists(bold):
            pdfmetrics.registerFont(TTFont("Arabic-Bold", bold))
        _registered["key"] = key
    # خط احتياطي للرموز اللي مش في خط النسخ (أقواس، شرطة، ...) — بيتسجل دايمًا
    fallback_path = os.path.join(FONTS_DIR, FALLBACK_FILE)
    if os.path.exists(fallback_path) and FALLBACK_NAME not in pdfmetrics.getRegisteredFontNames():
        pdfmetrics.registerFont(TTFont(FALLBACK_NAME, fallback_path))
    return {"regular": regular, "bold": bold, "family": family, "fallback": fell_back,
            "bold_available": bool(bold and os.path.exists(bold))}


def has_bold():
    info = register()
    return info["bold_available"]
