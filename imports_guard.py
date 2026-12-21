"""حماية مسارات الاستيراد: أي استثناء بيتحوّل رسالة عربية على الصفحة، مش 500.

كمان بيسجّل التتبّع كامل في اللوج (app.logger + stderr) عشان العطل الحقيقي يتقرأ
من الكونسول بدل صفحة الخطأ العامة.
"""
import functools
import sqlite3
import sys
import traceback

from flask import current_app, flash, redirect, request
from werkzeug.exceptions import HTTPException

MESSAGE = ("ما تمّ الاستيراد: %s. الملف ما اتغيّرش والبيانات القديمة زي ما هي. "
           "لو المشكلة في شكل الملف، جرّب تصدير تاني من Access أو ابعتلنا الملف.")


def _safe_target():
    """صفحة الرجوع بعد فشل الاستيراد — لازم تكون صفحة بتتفتح بـGET.

    لو الـreferrer كان مسار POST بس (زي /import/xxx/confirm لما المستخدم يعيد الإرسال)،
    التحويل ليه بيرمي «Method Not Allowed» بدل رسالة الخطأ. في الحالة دي نرجع للرئيسية.
    """
    target = request.referrer or "/"
    if not target.startswith("/"):
        return "/"
    path = target.split("?")[0]
    try:
        current_app.url_map.bind("localhost").match(path, method="GET")
    except Exception:                          # noqa: BLE001 — مسار مش متاح بـGET
        return "/"
    return target


def import_guard(view):
    @functools.wraps(view)
    def wrapper(*args, **kwargs):
        try:
            return view(*args, **kwargs)
        except HTTPException:
            raise                                  # 413 وغيرها ليها معالجها ورسالتها
        except Exception as error:                 # noqa: BLE001 — أي عطل في الاستيراد
            text = "".join(traceback.format_exception(type(error), error, error.__traceback__))
            try:
                current_app.logger.error("import failed on %s: %s", request.path, text)
            except Exception:                      # noqa: BLE001
                pass
            sys.stderr.write("IMPORT FAILED %s\n%s\n" % (request.path, text))
            sys.stderr.flush()
            flash(MESSAGE % _reason(error), "error")
            return redirect(_safe_target())
    return wrapper


DB_MESSAGE = ("فيه مشكلة في قاعدة البيانات، جرّب تقفل البرنامج وتفتحه تاني، "
              "ولو كمّل ابعتلنا التفاصيل. الملف ما اتغيّرش والبيانات القديمة زي ما هي.")


def _reason(error):
    if isinstance(error, sqlite3.Error):
        # أخطاء القاعدة مش أخطاء ملف — رسالة مفهومة من غير اسم الاستثناء الخام
        return ("مشكلة في قاعدة البيانات (%s) — قفل البرنامج وافتحه تاني، "
                "ولو كمّلت ابعتلنا التفاصيل" % str(error).strip()[:160])
    name = type(error).__name__
    text = str(error).strip()
    known = {
        "BadZipFile": "الملف مش ملف Excel صالح (xlsx). اتأكد إنه مش CSV أو RAR أو نسخة قديمة xls",
        "InvalidFileException": "صيغة الملف مش مدعومة — المطلوب xlsx",
        "KeyError": "عمود مطلوب مش موجود في الملف",
        "AttributeError": "قيمة في الملف بشكل مش متوقع (نص مكان رقم أو العكس)",
        "IntegrityError": "فيه تعارض في البيانات (رقم مكرر أو مرجع مش موجود)",
        "ValueError": "قيمة في الملف مش صالحة",
    }
    hint = known.get(name)
    detail = ("%s: %s" % (name, text[:200])) if text else name
    return "%s (%s)" % (hint, detail) if hint else detail
