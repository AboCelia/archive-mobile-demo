"""تعريف حقول ملف الموظف وربط عناوين ملف Access بها."""

# (اسم العمود, العنوان في الشاشة, النوع, المجموعة)
FIELDS = [
    ("code", "رقم الأداء", "text", "بيانات أساسية"),
    ("name", "الاسم", "text", "بيانات أساسية"),
    ("national_id", "الرقم القومي", "text", "بيانات أساسية"),
    ("birth_date", "تاريخ الميلاد", "date", "بيانات أساسية"),
    ("gender", "الجنس", "text", "بيانات أساسية"),
    ("religion", "الديانة", "text", "بيانات أساسية"),
    ("nationality", "الجنسية", "text", "بيانات أساسية"),
    ("marital_status", "الحالة الاجتماعية", "text", "بيانات أساسية"),
    ("birth_place", "محل الميلاد", "text", "بيانات أساسية"),
    ("governorate", "المحافظة", "text", "بيانات أساسية"),
    ("city", "المدينة / الحي / القرية", "text", "بيانات أساسية"),
    ("address", "العنوان", "text", "بيانات أساسية"),
    ("id_issue_date", "تاريخ إصدار الرقم القومي", "date", "بيانات أساسية"),
    ("id_expiry_date", "تاريخ نهاية الرقم القومي", "date", "بيانات أساسية"),
    ("home_phone", "تليفون المنزل", "text", "اتصال"),
    ("mobile", "الموبايل", "text", "اتصال"),
    ("qual_type", "نوع المؤهل", "text", "المؤهل"),
    ("qual", "المؤهل", "text", "المؤهل"),
    ("specialization", "التخصص", "text", "المؤهل"),
    ("grad_year", "سنة التخرج", "number", "المؤهل"),
    ("university", "الجامعة", "text", "المؤهل"),
    ("company_start", "تاريخ العمل بالشركة", "date", "التواريخ الوظيفية"),
    ("hire_date", "تاريخ التعيين", "date", "التواريخ الوظيفية"),
    ("experience_start", "تاريخ بداية الخبرة", "date", "التواريخ الوظيفية"),
    ("sector_start", "تاريخ العمل بالقطاع", "date", "التواريخ الوظيفية"),
    ("level", "المستوى الوظيفي", "text", "الوضع الوظيفي"),
    ("grade", "الدرجة الوظيفية", "text", "الوضع الوظيفي"),
    ("job_title", "الوظيفة", "text", "الوضع الوظيفي"),
    ("job_code_title", "الوظائف (كود الوظائف)", "text", "الوضع الوظيفي"),
    ("variable_admin", "إدارة المتغيرات", "text", "الوضع الوظيفي"),
    ("technical_dep", "التبعية الفنية", "text", "الوضع الوظيفي"),
    ("original_admin", "الإدارة الأصلية", "text", "الوضع الوظيفي"),
    ("department", "القسم", "text", "الوضع الوظيفي"),
    ("region", "المنطقة", "text", "الوضع الوظيفي"),
    ("housing_region", "منطقة التسكين", "text", "الوضع الوظيفي"),
    ("site", "الموقع", "text", "الوضع الوظيفي"),
    ("secondment", "الندب", "text", "الوضع الوظيفي"),
    ("last_job_date", "تاريخ الحصول على آخر وظيفة", "date", "الوضع الوظيفي"),
    ("last_promotion_date", "تاريخ آخر ترقية", "date", "الترقيات"),
    ("promotion_year_date", "تاريخ سنة الترقية", "date", "الترقيات"),
    ("promotion_date_override", "تحديد تاريخ الترقية", "date", "الترقيات"),
    ("notes", "ملاحظات", "textarea", "ملاحظات"),
]

GROUPS = []
for _f in FIELDS:
    if _f[3] not in GROUPS:
        GROUPS.append(_f[3])

# ربط أسماء أعمدة ملف Access (بالعربي) بأعمدة البرنامج
IMPORT_MAP = {
    "idddd": "code", "رقم الاداء": "code", "رقم الأداء": "code",
    "الاســــــــــم": "name", "الاسم": "name", "اسم الموظف": "name",
    "الرقم القومي": "national_id", "تاريخ الميلاد": "birth_date",
    "الجنس": "gender", "الديانه": "religion", "الديانة": "religion",
    "الجنسية": "nationality", "الحالة الاجتماعية": "marital_status",
    "محل الميلاد": "birth_place", "المحافظة": "governorate",
    "االمدينة/الحي/القرية": "city", "المدينة": "city", "العنوان": "address",
    "اتاريخ الاصدار": "id_issue_date", "اتاريخ نهاية الرقم القومي": "id_expiry_date",
    "نوع المؤهل": "qual_type", "المؤهل": "qual", "التخصص": "specialization",
    "سنة التخرج": "grad_year", "الجامعه": "university", "الجامعة": "university",
    "تاريخ العمل بالشركة": "company_start", "تاريخ التعيين": "hire_date",
    "تاريخ بداية الخبرة": "experience_start", "تاريخ العمل بالقطاع": "sector_start",
    "المستوى الوظيفي": "level", "الدرجة الوظيفية": "grade", "الوظيفة": "job_title", "الوظيفية": "job_title",
    "إدارة المتغيرات": "variable_admin", "التبعية الفنية": "technical_dep",
    "الادارة الاصلية": "original_admin", "المنطقة": "region",
    "منطقة التسكين": "housing_region", "تليفون المنزل": "home_phone",
    "الموبايل": "mobile", "تاريخ الحصول على اخر وظيفة": "last_job_date",
    "القسم": "department", "الموقع": "site", "الندب": "secondment",
    "الوظائف": "job_code_title", "تاريخ اخر ترقية": "last_promotion_date",
    "تاريخ سنة الترقية": "promotion_year_date", "تحديد تاريخ الترقية": "promotion_date_override",
    "ملاحظات": "notes",
}
for _name, _label, _type, _group in FIELDS:
    IMPORT_MAP.setdefault(_label, _name)


