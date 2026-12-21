"""حد حجم الملفات المرفوعة: إعداد يغيّره المستخدم، ورسالة واضحة عند التجاوز.

الحد الافتراضي عالي (512 ميجا) لأن ملفات Excel اللي بتتصدّر من Access عنده بتوصل
لمئات الميجا. الحد بيتقرا من جدول settings في كل طلب POST، فتغييره من شاشة الإعدادات
بيسري على طول من غير إعادة تشغيل.
"""
import db

SETTING = "max_upload_mb"
DEFAULT_MB = 512


def limit_mb(conn):
    try:
        value = int(float(db.get_setting(conn, SETTING, DEFAULT_MB) or DEFAULT_MB))
    except (TypeError, ValueError):
        value = DEFAULT_MB
    return max(1, value)


def limit_bytes(conn):
    return limit_mb(conn) * 1024 * 1024


def human(size):
    """حجم مقروء: 3.4 ميجا / 512 ميجا."""
    try:
        size = float(size or 0)
    except (TypeError, ValueError):
        size = 0
    if size >= 1024 * 1024 * 1024:
        return "%.2f جيجا" % (size / (1024.0 ** 3))
    if size >= 1024 * 1024:
        return "%.1f ميجا" % (size / (1024.0 * 1024))
    if size >= 1024:
        return "%.0f كيلو" % (size / 1024.0)
    return "%.0f بايت" % size


def refusal(size, limit):
    """نص الرفض: الحجم، الحد الحالي، ومكان تغييره."""
    return ("الملف حجمه %s والحد الحالي للملفات المرفوعة %s. تقدر ترفع الحد من "
            "«إعدادات النظام» ← «أقصى حجم للملف المرفوع»." % (human(size), human(limit)))
