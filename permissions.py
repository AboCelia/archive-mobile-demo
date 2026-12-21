"""صلاحيات الأدوار.

- **مدير (admin)**: كل حاجة.
- **مستخدم (user)**: إضافة بس — ينشئ سجل جديد، وما يعدّلش ولا يحذف ولا يسترجع،
  وممنوع عليه الاستيراد والتنزيل/التصدير وشاشات الإعدادات.
- **متابعة (viewer)**: عرض فقط — كل POST ممنوع، والتنزيلات والإعدادات ممنوعة.

الفرض على السيرفر في before_request لكل طلب، مش بإخفاء أزرار. أي مسار POST جديد لازم
يتصنّف في ALLOWED_POST أو DENY_FOR_USER، وفي اختبار بيتأكد إن مفيش مسار سايب من غير تصنيف.
"""
ROLE_ADMIN = "admin"
ROLE_USER = "user"
ROLE_VIEWER = "viewer"
ROLE_LABELS = {ROLE_ADMIN: "مدير", ROLE_USER: "مستخدم (إضافة فقط)", ROLE_VIEWER: "متابعة (عرض فقط)"}

# الدور الوحيد اللي مسموح له بالـ POST المسجّل هنا
ALLOWED_POST = {
    # إضافة سجلات جديدة
    "crud.create_view", "attachments.files", "entry.attachments",
    "cases.new",
    "employees.upload_file",
    "crud.record_files_view",
    "forms_library.upload",
    "roster.new_doc",
    "roster.add_entry",
    "roster.add_address",
    "notifications_dismiss",            # «تم الاطلاع» على شريط التنبيهات = إجراء شخصي لكل مستخدم
    "regions_check.add_missing",
    "notes_check.add",
    "notes_check.import_notes",         # استيراد جدول الملاحظات = إضافة/تحديث بيانات مسموح
    # شاشة الإدخال اليومي: إنشاء صف اليوم وردّه في نفس الحركة
    "entry.entry",
    "entry.resolve",
    # تسجيل الدخول وأول تشغيل
    "login",
    "setup",
    # نماذج بحث/فلترة (POST للعرض، مش بتغيّر بيانات)
    "promotions.index",
    "deptfiles.page",
    "tafreegh_review.compare_upload",   # مقارنة كشفين للعرض — مش بتخزّن حاجة
    "compare_files.run",                # مقارنة ملفين للعرض — مش بتخزّن حاجة
}

# تعديل / حذف / استرجاع / استيراد / إعدادات: للمدير بس
DENY_FOR_USER = {
    # الصيانة: حذف ملفات الاستيراد المؤقتة — للإدارة بس (النسخ الاحتياطية ما بتتمسحش)
    "maintenance.clean_imports",
    # تعديل وحذف واسترجاع
    "crud.edit_view", "records.edit_record", "differences.import_from_center", "differences.approve_batch", "differences.unapprove_batch", "tafreegh_review.approve_import", "tafreegh_review.unapprove_import", "crud.delete_view", "crud.quick_answer", "crud.record_file_delete",
    "records.answer_state",             # تغيير «تسجيل الرد» من الشاشة = تعديل سجل
    "employees.terminated_sync",        # حساب منتهي الخدمة من المعاملات = تعديل بيانات موظفين
    "crud.convert_prompt",              # تحويل معاملة لقرار = إنشاء قرار
    "crud.unconverted_convert",         # تحويل من شاشة المراجعة = إنشاء قرار
    "records.next_action",              # «الإجراء المتوقع» من الصف = تعديل سجل
    "records.answer_all",               # إجراء جماعي على النتائج المفلترة = تعديل سجلات
    "employees.cv_save",                # حفظ أقسام السيرة الذاتية = تعديل بيانات الموظف
    "sarky.sarky_answer_state",         # «تسجيل الرد» من صف السركي = تعديل سجل
    "notifications_test",               # تجربة تنبيه من الإعدادات = تغيير إعدادات النظام
    "employees.archive_image_link",     # ربط صورة قديمة بسجل = تعديل بيانات موجودة
    "imports_ui.image_disk_copy",       # نسخ ملفات من مجلد (وقد يحذف الأصل) = تعديل
    "employees.form_view",              # /employees/<id>/edit — الإنشاء /employees/new مسموح
    "employees.delete_view", "employees.delete_file", "employees.set_placeholder",
    "employees.rehire",                 # رجوع موظف منتهي الخدمة = تعديل بيانات موجودة
    "employees.set_record_kind",        # تعليم سجل «نوع متغير» أو رجوعه موظف
    "cleanup.run",                      # تنظيف القاعدة (تحويل أنواع + دمج أقسام) = تعديل بيانات
    "monthly_agg.index",                # استيراد الكشف التجميعي = إدخال بيانات
    "forms_library.edit", "forms_library.delete",
    "sarky_types.rename", "sarky_types.delete",
    "statement.delete_batch", "statement.recompute",
    "statement.approve", "statement.unapprove",
    "crud.bulk_delete", "oracle.bulk_delete",
    "trash.purge", "trash.restore",
    "roster.delete_entry", "roster.delete_doc", "roster.set_answer", "roster.edit_doc", "roster.import_access_view",
    "roster.answer_all", "crud.answer_all", "cases.answer_all", "sarky.sarky_answer_all",
    "sarky.sarky_row_answer", "sarky.sarky_row_delete",
    "cases.set_answer",
    "promotions.save", "hafiz.apply_batch",
    # استيراد
    "oracle.import_view", "oracle.answer_all", "oracle.delete_row",
    "employees.import_view", "employees.import_confirm",
    "imports_ui.preview", "imports_ui.confirm",
    "hafiz.import_file", "statement.import_batch", "statement.tafreegh_import",
    "roster.import_entries", "sarky.differences_import", "differences.import_new",
    "positions.import_boxes",
    "differences.upload_two", "statement.review_two",
    "months.save",                      # حفظ الشهر = اعتماد، للمدير بس
    # إعدادات
    "settings", "positions.save", "positions.map_title", "positions.adopt",
    "positions.delete", "tafreegh_review.import_view", "tafreegh_review.fix",
    # أخرى
    "backup_external", "deptfiles.download",
}

USER_REFUSED = ("صلاحية «مستخدم» للإضافة بس: ما ينفعش تعدّل أو تحذف أو تسترجع أو تستورد."
                " التعديل والحذف من حساب المدير.")
USER_NO_FILE = "صلاحية «مستخدم» ما تنزّلش ملفات. التنزيل والتصدير من حساب المدير."
USER_NO_SETTINGS = "صلاحية «مستخدم» ما تفتحش الإعدادات. الإعدادات من حساب المدير."
VIEWER_REFUSED = "حساب المتابعة للعرض فقط. التعديل من حساب المدير على الكمبيوتر."
VIEWER_NO_FILE = "حساب المتابعة لا ينزّل ملفات. التنزيل من حساب المدير على الكمبيوتر."
VIEWER_NO_SETTINGS = "حساب المتابعة لا يفتح هذه الصفحة."
ADD_ONLY_BADGE = "صلاحية إضافة فقط — التعديل والحذف من حساب المدير"


def is_add_only(role):
    return (role or "") == ROLE_USER


def can_modify(role):
    return (role or "") == ROLE_ADMIN


def is_viewer(role):
    return (role or "") == ROLE_VIEWER


def is_download_path(path):
    """مسارات التنزيل/التصدير الممنوعة على «مستخدم» و«متابعة»."""
    path = (path or "").lower()
    return (path.startswith("/files/") or path == "/backup"
            or "export" in path or "template" in path
            or path.startswith("/import/")
            or path.endswith((".xlsx", ".pdf", ".csv", ".zip", ".accdb")))


def is_settings_path(path):
    """شاشة الإعدادات (المتابعة كانت ممنوعة منها من الأول)."""
    return (path or "").rstrip("/") == "/settings"


def is_config_path(path):
    """شاشات ضبط الأعداد (الصناديق) — إعدادات بطبيعتها."""
    return (path or "").startswith("/positions")


def post_allowed(role, endpoint, path=""):
    """هل الـ POST ده مسموح للدور؟"""
    if not is_add_only(role):
        return True
    endpoint = endpoint or ""
    path = (path or "").rstrip("/")
    if endpoint == "employees.form_view":
        return path.endswith("/new")     # تعديل موظف ممنوع، إضافة موظف مسموحة
    return endpoint in ALLOWED_POST


def refuse(role, endpoint, path, method):
    """سبب الرفض للدور، أو None لو مسموح."""
    role = role or ""
    path = path or ""
    if is_viewer(role):
        if method == "POST":
            return VIEWER_REFUSED
        if is_download_path(path):
            return VIEWER_NO_FILE
        if is_settings_path(path):
            return VIEWER_NO_SETTINGS
        return None
    if is_add_only(role):
        if method == "POST" and not post_allowed(role, endpoint, path):
            return USER_REFUSED
        if is_download_path(path):
            return USER_NO_FILE
        if is_settings_path(path) or is_config_path(path):
            return USER_NO_SETTINGS
        return None
    return None
