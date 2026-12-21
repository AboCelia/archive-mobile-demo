# -*- coding: utf-8 -*-
"""مواعيد العمل: مصدر واحد للحقيقة يستخدمه الحساب الشهري ومراجعة البيان اليومي.

قرار المستخدم ٢٠/١٢/٢٠٢٦:
- الحضور والانصراف الأساسي بييجي من صف الحضور (check_in / check_out) — جدول الحضور هو المرجع.
- استثناء واحد بس: **الأحد + الديانة «مسيحي» + الموقع ضمن مواقع الإداري** → بداية العمل
  ١٠:٠٠ بدل ميعاد الصف (`daily_admin_start`).
- المقارنة على اسم الموقع بعد التطبيع (همزة/بدون، مسافات زيادة، ى/ي) — قبل كده كان
  في مسار المراجعة شرط `site == "إداري"` بالهمزة، وكل بيانات المستخدم مكتوبة «اداري»،
  فالقاعدة ما كانتش بتشتغل خالص، وكان مسيحي في موقع غير إداري بياخد ١٠:٠٠ غلط.

أي تعديل على المواعيد يتعمل هنا بس — المسارين بينادوا الدوال دي.
"""
from datetime import time

from textnorm import normalize

# مواقع الإداري اللي بتاخد بداية العمل من `daily_admin_start` يوم الأحد للمسيحيين
ADMIN_SITES = ("اداري", "اداري تسويق")

CHRISTIAN = "مسيحي"


def normalize_site(value):
    """اسم الموقع موحّد: «إداري» و«اداري» و« ادارى » كلهم «اداري»."""
    return normalize((value or "").strip())


def is_admin_site(site):
    """الموقع ضمن مواقع الإداري؟ (بعد التطبيع)"""
    return normalize_site(site) in ADMIN_SITES


def is_christian(religion):
    return normalize((religion or "").strip()) == normalize(CHRISTIAN)


def scheduled_start(check_in, work_date, religion, site, admin_start,
                    weekday_of=None):
    """بداية العمل المحسوبة لليوم.

    `check_in` ميعاد الحضور من صف الحضور (None لو مفيش صف)، و`work_date` تاريخ اليوم،
    و`admin_start` إعداد `daily_admin_start`. `weekday_of` دالة ترقيم الأيام (1 = الأحد)
    عشان المسارين يستخدموا نفس ترقيم Access.
    """
    if work_date is not None and weekday_of is not None:
        if weekday_of(work_date) == 1 and is_christian(religion) and is_admin_site(site):
            return admin_start
    return check_in


# قرار المستخدم ٢٠/١٢: التأخير بيتحسب بس للكود اللي فيه «YX» (YX / YXB / YXBX).
# كل كود تاني (X، XB، XY، B، A، P، BL…) مالوش تأخير خالص.
LATE_MARKER = "yx"


def counts_lateness(variable):
    """الكود ده بيتحسب له تأخير؟ (فيه YX) — مصدر واحد للمسارين."""
    return LATE_MARKER in (variable or "").strip().lower()
