"""طبقة قاعدة البيانات: الاتصال، المخطط، كلمات السر، السجل."""
import hashlib
import os
import re
import secrets
import sqlite3
from datetime import datetime

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(BASE_DIR, "data")
DB_PATH = os.path.join(DATA_DIR, "archive.db")
FILES_DIR = os.path.join(DATA_DIR, "files")
PHOTOS_DIR = os.path.join(DATA_DIR, "photos")


def attachments_root(conn=None):
    """جذر المرفقات اللي البرنامج بيقرا منه.

    الافتراضي data/files، ويمكن تغييره من الإعدادات لمكان أرشيفه القديم (مثل
    D:\tanfizya) فيشتغل في مكانه بدون نسخ 13 ألف ملف.
    """
    root = ""
    if conn is not None:
        try:
            root = (get_setting(conn, "files_root", "") or "").strip()
        except Exception:
            root = ""
    return root or FILES_DIR


def photos_root(conn=None):
    """مجلد صور الموظفين، منفصل عن شجرة المرفقات.

    الافتراضي data/photos جوه مجلد البرنامج، ويمكن تغييره من الإعدادات.
    الصور بتُقرأ من المجلد ده ومن مجلداته الفرعية (مش بس المستوى الأول).
    """
    root = ""
    if conn is not None:
        try:
            root = (get_setting(conn, "photos_root", "") or "").strip()
        except Exception:
            root = ""
    return root or PHOTOS_DIR

# ثوابت قواعد البيان اليومي كما هي في استعلامات Access (قابلة للتعديل من الإعدادات)
DAILY_DEFAULTS = {
    "daily_permit_minutes": "120",        # كل تصريح = 120 دقيقة
    "daily_month_threshold": "240",       # حد فرق الدقائق الشهري
    "daily_grace_minutes": "30",          # أقل تقدير للتأخير
    "daily_grace_from": "2026-07-01",     # تطبيق حد الـ30 دقيقة من هذا التاريخ
    "daily_admin_start": "10:00",         # بداية العمل لموقع «إداري» وللأحد للمسيحيين
    "daily_xy_early_from": "2026-03-19",  # حد الانصراف المبكر XY من هذا التاريخ = 10:00
    "daily_xy_early_before": "10:30",     # وقبله = 10:30
    "daily_exempt_date": "2026-04-02",    # يوم مستثنى من قاعدة الانصراف قبل المواعيد
}

SCHEMA = """
CREATE TABLE IF NOT EXISTS users(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  username TEXT UNIQUE NOT NULL,
  password_hash TEXT NOT NULL,
  role TEXT NOT NULL DEFAULT 'user',
  full_name TEXT,
  active INTEGER NOT NULL DEFAULT 1,
  created_at TEXT
);

CREATE TABLE IF NOT EXISTS employees(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  code TEXT UNIQUE,
  name TEXT NOT NULL,
  birth_date TEXT, gender TEXT, religion TEXT, nationality TEXT, marital_status TEXT,
  birth_place TEXT, governorate TEXT, city TEXT, address TEXT,
  national_id TEXT, id_issue_date TEXT, id_expiry_date TEXT,
  qual_type TEXT, qual TEXT, specialization TEXT, grad_year INTEGER, university TEXT,
  company_start TEXT, hire_date TEXT, experience_start TEXT,
  experience_start_adjusted TEXT,   -- بداية الخبرة بعد التسويات والإجازات (محسوبة ومخزّنة)
  sector_start TEXT,
  level TEXT, grade TEXT, job_title TEXT, variable_admin TEXT, technical_dep TEXT,
  original_admin TEXT, region TEXT, housing_region TEXT,
  home_phone TEXT, mobile TEXT, last_job_date TEXT,
  department TEXT, site TEXT, secondment TEXT, job_code_title TEXT,
  last_promotion_date TEXT, promotion_year_date TEXT, promotion_date_override TEXT,
  photo_path TEXT, notes TEXT,
  source_id TEXT,                  -- رقم الصف في Access (لنقل البيانات بدون تكرار)
  active INTEGER NOT NULL DEFAULT 1,
  created_at TEXT, updated_at TEXT
);
CREATE INDEX IF NOT EXISTS idx_emp_code ON employees(code);
CREATE INDEX IF NOT EXISTS idx_emp_name ON employees(name);
CREATE INDEX IF NOT EXISTS idx_emp_region ON employees(region);

CREATE TABLE IF NOT EXISTS job_codes(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  title TEXT UNIQUE NOT NULL,      -- الوظائف (المسمى المستخدم في ملف الموظف)
  code TEXT,                       -- كود الوظيفة
  years_required INTEGER,          -- عدد سنين الترقية
  next_title TEXT                  -- الوظيفة المرشح عليها
);

CREATE TABLE IF NOT EXISTS departments(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  direction TEXT,                  -- وارد / صادر
  name TEXT NOT NULL,              -- القسم
  deduction TEXT                   -- خصم
);

CREATE TABLE IF NOT EXISTS authorities(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  name TEXT UNIQUE NOT NULL        -- جهة الإرسال
);

CREATE TABLE IF NOT EXISTS regions(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  name TEXT UNIQUE NOT NULL        -- المنطقة
);

CREATE TABLE IF NOT EXISTS decision_types(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  name TEXT UNIQUE NOT NULL,       -- نوع القرار كما هو مكتوب في ملفه
  source_count INTEGER DEFAULT 0,  -- عدد مرات ظهوره في الملف الأصلي (للترتيب فقط)
  created_at TEXT
);

CREATE TABLE IF NOT EXISTS note_types(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  title TEXT,
  body TEXT,
  d TEXT,
  instructions TEXT,   -- عمود nots في جدول tpl_NOTS بالأكسس
  source_id TEXT       -- عمود ids في tpl_NOTS (مفتاح المطابقة عند الاستيراد)
);

CREATE TABLE IF NOT EXISTS employee_cv(
  employee_code TEXT PRIMARY KEY,   -- رقم الأداء (مفتاح الملف)
  summary TEXT,                     -- نبذة قصيرة تحت الاسم
  courses TEXT,                     -- دورات (سطر لكل دورة)
  languages TEXT,                   -- لغات (سطر لكل لغة)
  hobbies TEXT,                     -- هوايات
  skills TEXT,                      -- مهارات
  updated_at TEXT
);

CREATE TABLE IF NOT EXISTS sarky_types(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  name TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS promotions(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  as_of_date TEXT,
  employee_code TEXT, employee_name TEXT, job_title TEXT, region TEXT,
  technical_dep TEXT, grade TEXT, experience_start TEXT, last_promotion_date TEXT,
  job_code_title TEXT, years_required REAL, years_experience REAL, two_year_diff REAL,
  r_two_years INTEGER, r_experience INTEGER, r_secondment INTEGER, r_both INTEGER,
  result INTEGER, eligibility TEXT, candidate_job TEXT, special_flag TEXT,
  special_rule TEXT, warnings TEXT, due_date TEXT, created_at TEXT
);
CREATE INDEX IF NOT EXISTS idx_promo_code ON promotions(employee_code);

-- قرارات أوراكل: بيانات مستوردة للبحث بس، مش بيتعدّل فيها من البرنامج
CREATE TABLE IF NOT EXISTS oracle_decisions(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  oracle_key TEXT UNIQUE,           -- مفتاح ثابت من التصدير (رقم القرار + رقم الأداء)
  decision_no TEXT, employee_code TEXT, employee_name TEXT,
  decision_type TEXT, from_date TEXT, to_date TEXT,
  region TEXT, notes TEXT,
  answer TEXT, date_answer TEXT,
  created_at TEXT, updated_at TEXT
);
CREATE INDEX IF NOT EXISTS idx_oracle_code ON oracle_decisions(employee_code);
CREATE INDEX IF NOT EXISTS idx_oracle_type ON oracle_decisions(decision_type);

CREATE TABLE IF NOT EXISTS decisions(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  employee_code TEXT, employee_name TEXT,
  decision_type TEXT, decision_no TEXT,
  from_date TEXT, to_date TEXT,
  region TEXT, notes TEXT,
  duration_years INTEGER, duration_months INTEGER, duration_days INTEGER,  -- المدة → إلى تاريخ
  answer TEXT, date_answer TEXT,     -- الرد وتاريخه (زي المعاملات) للإجراء السريع من القائمة
  canceled INTEGER DEFAULT 0,        -- قرار ملغي: اتشال رقم قرار معاملته (قرار المستخدم ٢١/١٢)
  created_at TEXT, updated_at TEXT
);
CREATE INDEX IF NOT EXISTS idx_dec_code ON decisions(employee_code);

CREATE TABLE IF NOT EXISTS files(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  owner_type TEXT NOT NULL,        -- employee / decision
  owner_id INTEGER NOT NULL,
  category TEXT,
  original_name TEXT,
  stored_name TEXT NOT NULL,
  note TEXT,
  added_at TEXT
);

CREATE TABLE IF NOT EXISTS store_moves(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  employee_code TEXT, employee_name TEXT,
  admin TEXT, region TEXT,
  amount REAL, month TEXT, note TEXT,
  created_at TEXT
);

CREATE TABLE IF NOT EXISTS transactions(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  direction TEXT,                  -- وارد / صادر
  code TEXT, name TEXT, region TEXT,
  authority TEXT, department TEXT,
  from_date TEXT, duration INTEGER, interval TEXT, end_date TEXT,
  subject TEXT, note TEXT, answer TEXT, decision_no TEXT, sarky TEXT,
  sarky_no TEXT,                   -- رقم السركي لو الصف جاي من مستند سركي
  date_answer TEXT,
  created_at TEXT, updated_at TEXT
);
CREATE INDEX IF NOT EXISTS idx_tr_code ON transactions(code);
CREATE INDEX IF NOT EXISTS idx_tr_sarky ON transactions(sarky);
CREATE INDEX IF NOT EXISTS idx_tr_created ON transactions(created_at);
CREATE INDEX IF NOT EXISTS idx_tr_decision_no ON transactions(decision_no);
CREATE INDEX IF NOT EXISTS idx_tr_from_date ON transactions(from_date);
CREATE INDEX IF NOT EXISTS idx_tr_answer ON transactions(answer);
CREATE INDEX IF NOT EXISTS idx_oracle_no ON oracle_decisions(decision_no);
CREATE INDEX IF NOT EXISTS idx_dec_type ON decisions(decision_type);
CREATE INDEX IF NOT EXISTS idx_dec_from ON decisions(from_date);

CREATE TABLE IF NOT EXISTS attendance(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  code TEXT, name TEXT, gender TEXT, religion TEXT,
  level TEXT, dependency TEXT, region TEXT, site TEXT,
  check_in TEXT, check_out TEXT, note TEXT,
  from_date TEXT, to_date TEXT
);
CREATE INDEX IF NOT EXISTS idx_att_code ON attendance(code);

CREATE TABLE IF NOT EXISTS daily_batches(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  title TEXT, period TEXT, source_name TEXT, rows_count INTEGER,
  created_at TEXT, created_by TEXT,
  approved INTEGER DEFAULT 0,      -- 1 = البيان الشهري معتمد
  approved_by TEXT, approved_at TEXT, approved_note TEXT
);

CREATE TABLE IF NOT EXISTS daily_rows(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  batch_id INTEGER NOT NULL,
  employee_code TEXT, employee_name TEXT, work_date TEXT,
  variable TEXT, permits REAL, distance REAL, overtime REAL, overtime_days REAL,
  nursing_hours REAL, special_hours REAL, penalties REAL,
  approved_in TEXT, approved_out TEXT, fp_in TEXT, fp_out TEXT,
  submitted_var TEXT, approval TEXT, note TEXT,
  FOREIGN KEY(batch_id) REFERENCES daily_batches(id) ON DELETE CASCADE
);
CREATE INDEX IF NOT EXISTS idx_daily_batch ON daily_rows(batch_id);
CREATE INDEX IF NOT EXISTS idx_daily_code ON daily_rows(employee_code);

CREATE TABLE IF NOT EXISTS daily_results(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  batch_id INTEGER NOT NULL,
  row_id INTEGER,
  employee_code TEXT, employee_name TEXT, work_date TEXT,
  minutes REAL, permit_minutes REAL, total_minutes REAL,
  flags TEXT, error_count INTEGER, error_labels TEXT,
  note TEXT,
  FOREIGN KEY(batch_id) REFERENCES daily_batches(id) ON DELETE CASCADE
);
CREATE INDEX IF NOT EXISTS idx_daily_res ON daily_results(batch_id, employee_code);

CREATE TABLE IF NOT EXISTS tafreegh_rows(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  work_month TEXT,      -- YYYY-MM، الشهر اللي بيغطيه الملف (بيتحدد في الشاشة)
  work_date TEXT,       -- تاريخ اليوم داخل الشهر
  day INTEGER,          -- رقم اليوم في الملف (1..31)
  employee_code TEXT, employee_name TEXT,
  kind TEXT,            -- code / missions / permits / overtime / minutes
  label TEXT,           -- البند كما ظهر في الملف
  value REAL,
  status_code TEXT,     -- كود يوم الموظف نفسه (kind='code') — نفس صفوف البنود بنفس رقم الأداء
  row_no INTEGER,       -- رقم الصف في ملف الإكسل
  held INTEGER DEFAULT 0,        -- 1 = موقوف للمراجعة ومش داخل المقارنة
  hold_reason TEXT,
  created_at TEXT
);
CREATE INDEX IF NOT EXISTS idx_tafreegh_key ON tafreegh_rows(work_date, employee_code);

CREATE TABLE IF NOT EXISTS forms_library(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  title TEXT NOT NULL,
  note TEXT, category TEXT,
  kind TEXT,                 -- image / pdf / word / excel
  filename TEXT,             -- الاسم الأصلي اللي بيظهر للمستخدم
  stored_name TEXT UNIQUE,   -- اسم التخزين الفريد في data/files/forms
  size_bytes INTEGER,
  uploaded_at TEXT, uploaded_by TEXT
);

-- الصناديق (الوظائف المعتمدة) لكل منطقة: العدد بيدخله المستخدم بنفسه من الشاشة
CREATE TABLE IF NOT EXISTS position_boxes(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  region TEXT NOT NULL,
  department TEXT NOT NULL DEFAULT '',  -- الإدارة: مطلوبة لمدير إدارة ورئيس قسم، وفاضية لمدير عام مساعد
  level TEXT NOT NULL,            -- assistant / manager_main / manager_sub / head_main / head_sub
  boxes INTEGER NOT NULL DEFAULT 0,
  note TEXT,
  created_at TEXT, updated_at TEXT,
  UNIQUE(region, department, level)
);
CREATE INDEX IF NOT EXISTS idx_boxes_region ON position_boxes(region);

-- تصحيح ربط مسمّى وظيفة بمستوى (بيغلب قاعدة المطابقة)
CREATE TABLE IF NOT EXISTS title_level_map(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  job_title TEXT NOT NULL UNIQUE,
  level TEXT NOT NULL,            -- assistant / manager / head، وفاضي = مستبعد
  updated_at TEXT
);

-- سلة المحذوفات: نسخة كاملة من كل صف محذوف (مع مرفقاته وأبنائه) للاسترجاع
CREATE TABLE IF NOT EXISTS deleted_records(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  table_name TEXT NOT NULL,
  row_id INTEGER,
  label TEXT,
  payload TEXT,
  files_payload TEXT,
  children_payload TEXT,
  deleted_at TEXT, deleted_by TEXT
);

-- كل استيراد تفريغي بيتحفظ كنسخة مستقلة للأبد (ما بيتحذفش عند استيراد جديد).

CREATE TABLE IF NOT EXISTS monthly_imports(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  work_month TEXT, file_name TEXT, sheets INTEGER, rows INTEGER,
  imported_at TEXT, imported_by TEXT
);
CREATE TABLE IF NOT EXISTS monthly_agg(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  import_id INTEGER, work_month TEXT, sheet TEXT, region TEXT,
  code TEXT, name TEXT, serial TEXT,
  permits REAL, total REAL, data TEXT, created_at TEXT
);
CREATE INDEX IF NOT EXISTS idx_monthly_agg_code ON monthly_agg(import_id, code);

CREATE TABLE IF NOT EXISTS tafreegh_imports(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  work_month TEXT,
  title TEXT,
  file_name TEXT, rows INTEGER, employees INTEGER, held INTEGER, problems INTEGER,
  imported_at TEXT, imported_by TEXT, note TEXT,
  approved INTEGER DEFAULT 0, approved_by TEXT, approved_at TEXT
);
CREATE INDEX IF NOT EXISTS idx_tafreegh_import_month ON tafreegh_imports(work_month);

-- أكواد المواقف اليومية من كشف التفريغي (كود كل موظف في كل يوم)
CREATE TABLE IF NOT EXISTS tafreegh_codes(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  import_id INTEGER, work_month TEXT, work_date TEXT, day INTEGER,
  employee_code TEXT, employee_name TEXT, region TEXT, region_source TEXT,
  code TEXT, corrected INTEGER DEFAULT 0, created_at TEXT,
  UNIQUE(import_id, employee_code, day)
);
CREATE INDEX IF NOT EXISTS idx_codes_month ON tafreegh_codes(work_month);
CREATE INDEX IF NOT EXISTS idx_codes_code ON tafreegh_codes(code);

CREATE TABLE IF NOT EXISTS variable_map(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  employee_code TEXT, work_date TEXT, kind TEXT, value REAL
);

CREATE TABLE IF NOT EXISTS case_families(
  key TEXT PRIMARY KEY,
  label TEXT NOT NULL,
  main_mode TEXT, main_pattern TEXT,
  status_mode TEXT, status_pattern TEXT,
  alert_days INTEGER,
  pending_answer TEXT, done_answer TEXT,
  end_date_rule TEXT,
  conflict_note TEXT,
  main_query TEXT, tam_query TEXT, notam_query TEXT,
  sort_order INTEGER
);

CREATE TABLE IF NOT EXISTS hafiz_import(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  batch_id TEXT, employee_code TEXT, name TEXT, department TEXT, region TEXT,
  value REAL, month_label TEXT, colect TEXT, status TEXT, reason TEXT, created_at TEXT
);
CREATE INDEX IF NOT EXISTS idx_hafiz_imp_batch ON hafiz_import(batch_id);

CREATE TABLE IF NOT EXISTS hafiz_store(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  employee_code TEXT, name TEXT, department TEXT, region TEXT,
  value REAL, month_label TEXT, colect TEXT UNIQUE, source TEXT, created_at TEXT
);
CREATE INDEX IF NOT EXISTS idx_hafiz_month ON hafiz_store(month_label);
CREATE INDEX IF NOT EXISTS idx_hafiz_region ON hafiz_store(region);

CREATE TABLE IF NOT EXISTS new_system_rows(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  batch_id TEXT, employee_code TEXT, name TEXT, region TEXT, admin TEXT,
  regular REAL, casual REAL, sick REAL, rest REAL, holiday REAL, injury REAL,
  overtime_pay REAL, hours_after_45 REAL, meals REAL, military_call REAL,
  cat1 REAL, cat2 REAL, cat3 REAL, transport_deduction REAL, drinks REAL, permits REAL,
  nursing REAL, early_leave REAL, absence REAL, checkout_hours REAL, checkout_count REAL,
  late_hours REAL, late_count REAL, absence_penalty REAL, checkout_penalty REAL,
  late_penalty REAL, total_penalty REAL, unapproved_sick REAL, created_at TEXT
);
CREATE INDEX IF NOT EXISTS idx_new_sys_batch ON new_system_rows(batch_id);

-- اسم الدفعة لملف النظام الآخر (طلب المستخدم ٢٠/١٢): زي اسم البيان اليومي
CREATE TABLE IF NOT EXISTS new_system_batches(
  batch_id TEXT PRIMARY KEY,
  name TEXT,
  rows_count INTEGER DEFAULT 0,
  created_at TEXT,
  period TEXT,
  file_name TEXT,
  imported_by TEXT,
  approved INTEGER DEFAULT 0,
  approved_by TEXT,
  approved_at TEXT
);

CREATE TABLE IF NOT EXISTS case_types(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  name TEXT UNIQUE, direction TEXT, is_deduction INTEGER DEFAULT 0
);

CREATE TABLE IF NOT EXISTS archive_files(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  source_table TEXT,               -- Images / FilesTable
  source_id TEXT,
  record_source_id TEXT,           -- images.id2 = tpl_entry.id (رقم السجل اللي الصورة بتاعته)
  link_manual INTEGER DEFAULT 0,   -- 1 = الربط اتعمل بإيد المستخدم مش من الأكسس
  employee_code TEXT,
  department TEXT,
  path_original TEXT,              -- المسار كما هو في ملف Access بالحرف
  rel_path TEXT,                   -- المسار نسبةً لجذر المرفقات (لو داخل الجذر)
  file_name TEXT,
  file_date TEXT,
  note TEXT,
  created_at TEXT
);

CREATE TABLE IF NOT EXISTS sarky_addresses(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  name TEXT UNIQUE
);

CREATE TABLE IF NOT EXISTS sarky_docs(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  sarky_no TEXT,                  -- رقم السركي (id_sarky في Access) — مفتاح الاستيراد
  doc_date TEXT,
  address TEXT,
  note TEXT,
  created_at TEXT
);

CREATE TABLE IF NOT EXISTS sarky_entries(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  doc_id INTEGER NOT NULL,
  employee_code TEXT,
  employee_name TEXT,
  note TEXT,
  answer TEXT,
  answer_date TEXT,
  nom INTEGER,
  created_at TEXT,
  FOREIGN KEY(doc_id) REFERENCES sarky_docs(id) ON DELETE CASCADE
);
CREATE INDEX IF NOT EXISTS idx_sarky_doc ON sarky_entries(doc_id);
CREATE INDEX IF NOT EXISTS idx_sarky_code ON sarky_entries(employee_code);

CREATE TABLE IF NOT EXISTS differences_rows(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  batch_id INTEGER,
  employee_code TEXT, employee_name TEXT, region TEXT,
  regular_days REAL, casual_days REAL, sick_days REAL,
  rest_allowance REAL, holiday_allowance REAL, work_injury REAL,
  overtime REAL, hours_after_45 REAL, meals_allowance REAL,
  categories REAL, transport_allowance REAL, drinks REAL,
  permits REAL, minutes_diff REAL, hours REAL,
  absence_without_permission REAL, checkout_hours REAL, checkout_count REAL,
  late_hours REAL, late_count REAL, absence_penalty REAL,
  checkout_penalty REAL, late_penalty REAL, total_penalty REAL,
  unapproved_sick REAL, error_fields TEXT,
  created_at TEXT
);

CREATE TABLE IF NOT EXISTS special_hours(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  employee_code TEXT,
  hours REAL,
  note TEXT
);
CREATE INDEX IF NOT EXISTS idx_sph_code ON special_hours(employee_code);

CREATE TABLE IF NOT EXISTS settings(
  key TEXT PRIMARY KEY,
  value TEXT
);

-- تنبيهات المواعيد: سجل يومي لكل عنصر عشان ما يتكررش، وصندوق داخل البرنامج للبديل
CREATE TABLE IF NOT EXISTS notification_log(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  item_key TEXT NOT NULL, day TEXT NOT NULL, channel TEXT, title TEXT, created_at TEXT,
  UNIQUE(item_key, day)
);

CREATE TABLE IF NOT EXISTS notification_inbox(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  item_key TEXT, kind TEXT, title TEXT, body TEXT, url TEXT,
  created_at TEXT, seen INTEGER DEFAULT 0
);

CREATE TABLE IF NOT EXISTS audit(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  ts TEXT, username TEXT, action TEXT, entity TEXT, entity_id TEXT, details TEXT
);
"""


# أعمدة أُضيفت بعد النسخة التجريبية الأولى: تُضاف تلقائيًا عند الترقية
ADDED_COLUMNS = [
    ("promotions", "special_flag", "TEXT"),
    ("promotions", "warnings", "TEXT"),
    ("daily_rows", "note", "TEXT"),
    ("transactions", "sarky", "TEXT"),
    ("transactions", "date_answer", "TEXT"),
    ("daily_rows", "overtime_days", "REAL"),
    ("promotions", "note_text", "TEXT"),
    ("tafreegh_rows", "work_month", "TEXT"),
    ("tafreegh_rows", "day", "INTEGER"),
    ("tafreegh_rows", "held", "INTEGER DEFAULT 0"),
    ("tafreegh_rows", "hold_reason", "TEXT"),
    ("hafiz_store", "updated_at", "TEXT"),
    ("employees", "source_id", "TEXT"),
    ("transactions", "entry_id", "TEXT"),
    ("employees", "is_placeholder", "INTEGER DEFAULT 0"),
    ("employees", "record_kind", "TEXT DEFAULT 'employee'"),  # employee / variable
    ("employees", "end_date", "TEXT"),          # تاريخ انتهاء الخدمة (من تاريخ القرار)
    ("employees", "end_reason", "TEXT"),        # نوع القرار: وفاة / تقاعد / أنقطاع ...
    ("employees", "end_decision_no", "TEXT"),   # رقم القرار اللي خرج بيه
    ("daily_batches", "approved", "INTEGER DEFAULT 0"),
    ("daily_batches", "approved_by", "TEXT"),
    ("daily_batches", "approved_at", "TEXT"),
    ("daily_batches", "approved_note", "TEXT"),

    ("decisions", "source_id", "TEXT"),
    ("transactions", "source_id", "TEXT"),
    ("store_moves", "source_id", "TEXT"),
    ("decisions", "answer", "TEXT"),
    ("decisions", "date_answer", "TEXT"),
    ("employees", "service_last_event", "TEXT"),        # آخر حدث خدمة: انهاء خدمة / رجوع للخدمة
    ("employees", "service_last_event_date", "TEXT"),
    ("transactions", "converted_to_decision", "INTEGER DEFAULT 0"),  # اتحوّلت لقرار؟
    ("decisions", "source_transaction_id", "INTEGER"),               # القرار ده جاي من أنهي معاملة
    ("transactions", "next_action", "TEXT"),   # الإجراء المتوقع بعد انتهاء القرار
    ("decisions", "next_action", "TEXT"),
    ("note_types", "instructions", "TEXT"),
    ("note_types", "source_id", "TEXT"),
    # مصدر نوع الملاحظة: nots = جدول tpl_NOTS في الأكسس / legacy = قايمة قديمة / records / manual
    ("note_types", "origin", "TEXT"),
    ("daily_rows", "row_no", "INTEGER"),        # عمود «مسلسل» من ملف البيان
    # هوية واعتماد دفعات الملف التجميعي والتفريغي (طلب المستخدم ٢٠/١٢)
    ("new_system_batches", "period", "TEXT"),
    ("new_system_batches", "file_name", "TEXT"),
    ("new_system_batches", "imported_by", "TEXT"),
    ("new_system_batches", "approved", "INTEGER DEFAULT 0"),
    ("new_system_batches", "approved_by", "TEXT"),
    ("new_system_batches", "approved_at", "TEXT"),
    ("tafreegh_imports", "title", "TEXT"),
    ("tafreegh_imports", "approved", "INTEGER DEFAULT 0"),
    ("tafreegh_imports", "approved_by", "TEXT"),
    ("tafreegh_imports", "approved_at", "TEXT"),
    ("sarky_docs", "source_id", "TEXT"),
    ("sarky_docs", "sarky_no", "TEXT"),
    ("transactions", "sarky_no", "TEXT"),
    ("sarky_entries", "source_id", "TEXT"),
    ("files", "rel_path", "TEXT"),
    ("decisions", "hours", "REAL"),
    ("daily_results", "decision_hours", "REAL"),
    ("daily_results", "hours_missing", "INTEGER DEFAULT 0"),
    ("tafreegh_rows", "import_id", "INTEGER"),
    ("variable_map", "import_id", "INTEGER"),
    # تعديل بداية الخبرة: تسوية أو إجازة خاصة، والقرار نفسه هو المصدر
    ("decisions", "experience_counted", "TEXT"),
    ("employees", "experience_start_adjusted", "TEXT"),
    ("decisions", "duration_years", "INTEGER"),
    ("decisions", "duration_months", "INTEGER"),
    ("decisions", "duration_days", "INTEGER"),
    ("decisions", "leave_years", "INTEGER"),
    ("decisions", "leave_months", "INTEGER"),
    ("decisions", "leave_days", "INTEGER"),
    ("forms_library", "form_date", "TEXT"),
    ("promotions", "experience_start_adjusted", "TEXT"),
    ("promotions", "experience_note", "TEXT"),
]


def _has_table(conn, table):
    return conn.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name=?",
                        (table,)).fetchone() is not None


# ثواني الانتظار قبل ما SQLite يقول «مقفولة»: ١٠ ثواني بدل الفشل الفوري
BUSY_TIMEOUT_MS = 10000
LOCK_MESSAGE = ("قاعدة البيانات مقفولة — فيه نسخة تانية من البرنامج شغالة في نفس الوقت."
                " اقفل النسخة التانية (نافذة الكونسول السودة أو تاب تاني على 127.0.0.1:5000)"
                " وجرّب تاني.")


def is_lock_error(error):
    text = str(error or "").lower()
    return "database is locked" in text or "database table is locked" in text


def connect(path=None):
    """اتصال واحد بقاعدة البيانات: WAL + انتظار ١٠ ثواني بدل الفشل الفوري.

    WAL بيخلي القراءة والكتابة ما يتعارضوش، والـbusy_timeout بيدي الكاتب التاني فرصة
    يستنى بدل ما يرمي «database is locked» على طول.
    """
    path = path or DB_PATH
    os.makedirs(os.path.dirname(path), exist_ok=True)
    conn = sqlite3.connect(path, timeout=BUSY_TIMEOUT_MS / 1000.0)
    conn.row_factory = sqlite3.Row
    # المعاملة بتبدأ كتابة من أولها (BEGIN IMMEDIATE): ده بيمنع «database is locked»
    # اللي بيحصل لما اتصال يبدأ قراءة وبعدين يحاول يكتب وحد تاني كتب في النص.
    try:
        conn.isolation_level = "IMMEDIATE"
    except sqlite3.Error:
        pass
    conn.execute("PRAGMA foreign_keys = ON")
    try:
        conn.execute("PRAGMA busy_timeout = %d" % BUSY_TIMEOUT_MS)
        conn.execute("PRAGMA journal_mode = WAL")
        conn.execute("PRAGMA synchronous = NORMAL")
    except sqlite3.Error:
        pass                       # قاعدة على شبكة أو نظام مش بيدعم WAL
    try:
        from flask import g, has_app_context
        if has_app_context():
            # تسجيل الاتصال في الطلب: بيتقفل تلقائيًا في نهاية الطلب لو الشاشة نسيت
            g.setdefault("open_connections", []).append(conn)
    except Exception:              # noqa: BLE001 — خارج سياق Flask (سكربت/اختبار)
        pass
    return conn


LOCK_LOG = "lock.log"


def log_lock(message, db_path=None):
    """يسجّل حادثة قفل في ملف جانب قاعدة البيانات — عشان نعرف إمتى وليه."""
    import datetime
    folder = os.path.dirname(os.path.abspath(db_path or DB_PATH)) or "."
    try:
        os.makedirs(folder, exist_ok=True)
        with open(os.path.join(folder, LOCK_LOG), "a", encoding="utf-8") as handle:
            handle.write("%s | %s\n" % (datetime.datetime.now().isoformat(timespec="seconds"),
                                        str(message)[:300]))
    except OSError:
        pass


def lock_incidents(db_path=None):
    """آخر حوادث القفل المسجّلة (للعرض في الإعدادات)."""
    folder = os.path.dirname(os.path.abspath(db_path or DB_PATH)) or "."
    path = os.path.join(folder, LOCK_LOG)
    if not os.path.exists(path):
        return []
    try:
        with open(path, encoding="utf-8") as handle:
            lines = [line.strip() for line in handle if line.strip()]
    except OSError:
        return []
    return lines[-20:]


def retry_on_lock(action, attempts=3, delay=0.4, db_path=None):
    """ينفّذ عملية كتابة ويعيد المحاولة لو القاعدة مقفولة (مرة أو مرتين قبل الرسالة)."""
    import time
    last = None
    for attempt in range(attempts):
        try:
            return action()
        except sqlite3.OperationalError as error:
            if not is_lock_error(error):
                raise
            last = error
            log_lock("retry %d: %s" % (attempt + 1, error), db_path)
            time.sleep(delay * (attempt + 1))
    raise last


# أعمدة التواريخ اللي لازم تكون يوم كامل (YYYY-MM-DD) من غير وقت.
# القائمة صريحة مش بالاسم: فيه أعمدة اسمها فيه «date» ومش تاريخ خالص (candidate_job).
DAY_COLUMNS = (
    ("archive_files", "file_date"),
    ("attendance", "from_date"), ("attendance", "to_date"),
    ("daily_results", "work_date"), ("daily_rows", "work_date"),
    ("decisions", "from_date"), ("decisions", "to_date"), ("decisions", "date_answer"),
    ("employees", "birth_date"), ("employees", "id_issue_date"),
    ("employees", "id_expiry_date"), ("employees", "hire_date"),
    ("employees", "last_job_date"), ("employees", "last_promotion_date"),
    ("employees", "promotion_year_date"), ("employees", "promotion_date_override"),
    ("forms_library", "form_date"),
    ("oracle_decisions", "from_date"), ("oracle_decisions", "to_date"),
    ("oracle_decisions", "date_answer"),
    ("promotions", "as_of_date"), ("promotions", "last_promotion_date"),
    ("promotions", "due_date"),
    ("sarky_docs", "doc_date"), ("sarky_entries", "answer_date"),
    ("tafreegh_codes", "work_date"), ("tafreegh_rows", "work_date"),
    ("transactions", "from_date"), ("transactions", "end_date"),
    ("transactions", "date_answer"), ("variable_map", "work_date"),
)


def normalize_dates_report(conn):
    """توحيد كل أعمدة التواريخ: يوم واحد YYYY-MM-DD من أي صيغة قديمة.

    بيرجع {"changed": عدد القيم اللي اتحولت، "problems": [قيم مش مفهومة]} —
    القيم المش مفهومة ما بتتغيّرش وبتتعرض في تقرير الترقية بدل التخمين.
    """
    import datefix
    changed, problems = 0, []
    for table, column in DAY_COLUMNS:
        if not _has_table(conn, table):
            continue
        columns = [row["name"] for row in conn.execute("PRAGMA table_info(%s)" % table)]
        if column not in columns:
            continue
        rows = conn.execute(
            "SELECT rowid AS rid, %s AS value FROM %s"
            " WHERE %s IS NOT NULL AND TRIM(%s)<>''" % (column, table, column, column)
        ).fetchall()
        for row in rows:
            value = row["value"]
            fixed = datefix.to_day(value)
            if fixed is None:
                if re.search(r"\d", str(value)):
                    problems.append({"table": table, "column": column,
                                     "value": str(value)[:40]})
                continue
            if fixed == str(value).strip():
                continue
            conn.execute("UPDATE %s SET %s=? WHERE rowid=?" % (table, column),
                         (fixed, row["rid"]))
            changed += 1
    return {"changed": changed, "problems": problems}


LAST_DATE_REPORT = {"changed": 0, "problems": []}


def normalize_dates(conn):
    """يقصّ أي جزء وقت من أعمدة التواريخ: التاريخ في البرنامج يوم كامل بس.

    التصدير من Excel بيجي أحيانًا datetime (`2026-12-20 00:00:00`)، والتاريخ بالوقت
    بيكسر الفلترة والمقارنة والطباعة. القص بيحصل بس لما القيمة تبدأ بتاريخ كامل،
    فمفيش خطر على أي نص تاني. بيرجع عدد القيم اللي اتغيّرت.
    """
    report = normalize_dates_report(conn)
    global LAST_DATE_REPORT
    LAST_DATE_REPORT = report          # آخر تقرير توحيد تواريخ، بيقراه تقرير الترقية
    return report["changed"]


def _declared_columns():
    """(الجدول، العمود، النوع) من نص المخطط نفسه — مصدر واحد للحقيقة."""
    out = []
    for match in re.finditer(r"CREATE TABLE IF NOT EXISTS (\w+)\s*\((.*?)\)\s*;", SCHEMA, re.S):
        table, body = match.group(1), match.group(2)
        body = re.sub(r"--[^\n]*", "", body)      # تعليقات SQL جوه تعريف الجدول
        depth = 0
        current = ""
        for char in body:
            if char == "(":
                depth += 1
            elif char == ")":
                depth -= 1
            if char == "," and depth == 0:
                out.append((table, current))
                current = ""
            else:
                current += char
        out.append((table, current))
    parsed = []
    for table, line in out:
        line = line.strip()
        if not line:
            continue
        first = line.split()[0].strip('"')
        if not re.match(r"^\w+$", first):
            continue                                # تعليق/سطر مش عمود
        upper = line.upper()
        if upper.startswith(("PRIMARY KEY", "UNIQUE", "FOREIGN KEY", "CONSTRAINT", "CHECK")):
            continue
        rest = line[len(line.split()[0]):].strip()
        # النوع + أي DEFAULT، من غير قيود ما ينفعش تتضاف بعد الإنشاء
        rest = re.sub(r"\b(NOT NULL|UNIQUE|PRIMARY KEY|REFERENCES\s+\w+(\(\w+\))?)\b",
                      "", rest).strip()
        parsed.append((table, first, rest or "TEXT"))
    return parsed


def _legacy_v1(conn):
    """قاعدة النسخة الأولى (جداول Access بأسمائها الأصلية)؟"""
    names = {row["name"] for row in conn.execute(
        "SELECT name FROM sqlite_master WHERE type='table'")}
    return "tpl_entry" in names or "tpl_employ" in names


def _schema_tables():
    """أسماء الجداول اللي في المخطط الحالي مع نص CREATE بتاعها."""
    import re as _re
    out = {}
    for match in _re.finditer(r"CREATE TABLE IF NOT EXISTS (\w+)\s*\((.*?)\n\);", SCHEMA, _re.S):
        out[match.group(1)] = match.group(0)
    return out


def repair_missing_ids(conn, skip=()):
    """يصلّح أي جدول قديم اتعمل من غير عمود `id` (مفتاح أساسي) بإعادة بنائه.

    SQLite ما بتقدرش تضيف مفتاح أساسي بـALTER، فالحل: ننشئ الجدول بالمخطط الحالي
    باسم مؤقت، ننقل الأعمدة المشتركة، نشيل القديم، ونعيد التسمية. البيانات بتفضل.
    """
    fixed = []
    for name, ddl in _schema_tables().items():
        if name in ("settings", "case_families", "sqlite_sequence") or name in skip:
            continue
        if not _has_table(conn, name):
            continue
        columns = [row["name"] for row in conn.execute("PRAGMA table_info(%s)" % name)]
        if "id" in columns:
            continue
        temp = "%s__repair" % name
        conn.execute("DROP TABLE IF EXISTS %s" % temp)
        conn.execute(ddl.replace("CREATE TABLE IF NOT EXISTS %s" % name,
                                 "CREATE TABLE %s" % temp, 1))
        new_columns = [row["name"] for row in conn.execute("PRAGMA table_info(%s)" % temp)]
        common = [column for column in columns if column in new_columns]
        if common:
            listed = ",".join(common)
            conn.execute("INSERT INTO %s(%s) SELECT %s FROM %s" % (temp, listed, listed, name))
        conn.execute("DROP TABLE %s" % name)
        conn.execute("ALTER TABLE %s RENAME TO %s" % (temp, name))
        fixed.append(name)
    return fixed


def sync_columns(conn):
    """يضيف أي عمود موجود في المخطط وناقص في قاعدة البيانات — أي قاعدة قديمة.

    الترقية القديمة كانت بتشتغل بقائمة أعمدة مكتوبة بإيد؛ أي عمود جديد يتنسى في
    القائمة كان بيوقع الاستيراد بـ «table ... has no column named ...».
    دلوقتي المقارنة مع المخطط نفسه، فمفيش عمود يتنسى.
    """
    added = []
    legacy_v1 = _legacy_v1(conn)
    for table, column, ddl in _declared_columns():
        if not _has_table(conn, table):
            continue
        # قاعدة النسخة الأولى: جدول المستخدمين بيترحّل جانبًا بمخططه القديم،
        # فما نضيفش عليه أعمدة قبل الترحيل وإلا مايتعرفش عليها.
        if legacy_v1 and table == "users":
            continue
        columns = [row["name"] for row in conn.execute("PRAGMA table_info(%s)" % table)]
        if column in columns:
            continue
        try:
            conn.execute("ALTER TABLE %s ADD COLUMN %s %s" % (table, column, ddl))
            added.append("%s.%s" % (table, column))
        except sqlite3.OperationalError:
            continue                    # عمود ما ينفعش يتضاف (مفتاح أساسي/قيد خاص)
    return added


def start_fresh(path=None):
    """بدء قاعدة بيانات جديدة: القديمة تتغيّر تسميتها (تتحفظ) والجديدة تتُنشأ من المخطط.

    بترجّع (مسار النسخة المحفوظة، مسار القاعدة الجديدة). مفيش حذف خالص.
    """
    import datetime
    path = path or DB_PATH
    path = os.path.abspath(path)
    folder = os.path.dirname(path)
    os.makedirs(folder, exist_ok=True)
    stamp = datetime.datetime.now().strftime("%Y-%m-%d-%H%M")
    base = os.path.splitext(os.path.basename(path))[0]
    saved = os.path.join(folder, "%s-%s.db" % (base, stamp))
    counter = 1
    while os.path.exists(saved):
        counter += 1
        saved = os.path.join(folder, "%s-%s-%d.db" % (base, stamp, counter))
    users = []
    if os.path.exists(path):
        try:
            old = connect(path)
            users = [dict(row) for row in old.execute(
                "SELECT username, password_hash, role, full_name, active FROM users")]
            old.close()
        except Exception:                 # noqa: BLE001 — قاعدة قديمة تالفة: نكمّل
            users = []
        for suffix in ("", "-wal", "-shm"):
            source = path + suffix
            if os.path.exists(source):
                os.replace(source, saved + suffix)
    init_db(path)
    if users:
        conn = connect(path)
        for user in users:
            conn.execute("INSERT OR IGNORE INTO users(username,password_hash,role,full_name,"
                         "active) VALUES(?,?,?,?,?)",
                         (user["username"], user["password_hash"], user["role"],
                          user["full_name"], user["active"]))
        conn.commit()
        conn.close()
    return saved, path


def _upgrade_note_origins(conn):
    """يميّز مصدر أنواع الملاحظات مرة واحدة: المفتاح من tpl_NOTS يبقى nots، والباقي legacy."""
    if not _has_table(conn, "note_types"):
        return
    columns = [row["name"] for row in conn.execute("PRAGMA table_info(note_types)")]
    if "origin" not in columns:
        return
    if conn.execute("SELECT 1 FROM note_types WHERE origin IS NOT NULL LIMIT 1").fetchone():
        return
    conn.execute("UPDATE note_types SET origin = CASE"
                 " WHEN TRIM(COALESCE(source_id,''))<>'' THEN 'nots' ELSE 'legacy' END")


def init_db(path=None):
    conn = connect(path)
    conn.executescript(SCHEMA)

    # ترقية قواعد قديمة: إضافة أي عمود جديد لم يكن في النسخ السابقة
    for table, column, ddl in ADDED_COLUMNS:
        if not _has_table(conn, table):
            continue
        columns = [row["name"] for row in conn.execute("PRAGMA table_info(%s)" % table)]
        if column not in columns:
            conn.execute("ALTER TABLE %s ADD COLUMN %s %s" % (table, column, ddl))
    sync_columns(conn)
    _upgrade_note_origins(conn)
    # جداول قديمة من غير مفتاح أساسي id — ما نلمسش users في قاعدة النسخة الأولى
    # لأن ترحيلها ليه مساره (users_v1_backup) قبل الترقية.
    repaired = repair_missing_ids(conn, skip=("users",) if _legacy_v1(conn) else ())
    if repaired:
        conn.execute("INSERT OR REPLACE INTO settings(key, value) VALUES (?,?)",
                     ("last_schema_repair", now() + " | " + ", ".join(repaired)))
    conn.executescript(SARKY_REPORT_VIEW)
    _upgrade_position_boxes(conn)
    _upgrade_sarky_numbers(conn)
    if _has_table(conn, "tafreegh_rows"):
        conn.execute("CREATE INDEX IF NOT EXISTS idx_tafreegh_month"
                     " ON tafreegh_rows(work_month, employee_code)")
    conn.execute(
        "INSERT OR IGNORE INTO settings(key, value) VALUES ('app_name', 'الأرشيف الإلكتروني')")
    conn.execute(
        "INSERT OR IGNORE INTO settings(key, value) VALUES ('promo_min_years_gap', '2')")
    # 0 = مطابقة Access (فرق السنوات الميلادية)، 1 = السنوات الكاملة
    conn.execute(
        "INSERT OR IGNORE INTO settings(key, value) VALUES ('promo_full_years', '0')")
    for key, value in DAILY_DEFAULTS.items():
        conn.execute("INSERT OR IGNORE INTO settings(key, value) VALUES (?,?)", (key, value))
    # فهارس على أعمدة بتتضاف بعد إنشاء الجداول (زي entry_id) — بعد الترقية مش قبلها
    for statement in (
            "CREATE INDEX IF NOT EXISTS idx_tr_entry ON transactions(entry_id)",
            "CREATE INDEX IF NOT EXISTS idx_tr_phone ON transactions(sarky_no)",
            "CREATE INDEX IF NOT EXISTS idx_files_record ON archive_files(record_source_id)",
            "CREATE INDEX IF NOT EXISTS idx_files_code ON archive_files(employee_code)"):
        try:
            conn.execute(statement)
        except Exception:                 # noqa: BLE001 — العمود لسه ما اتضافش
            pass
    # كل التواريخ أيام كاملة: قص أي وقت اتحفظ من تصدير Excel أو نسخة قديمة
    normalize_dates(conn)
    import cases
    cases.seed(conn)
    # بداية الخبرة المعدّلة عمود مخزّن: بنعبّيه مرة عند الترقية/الفتح، وبعدها كل
    # كتابة على القرارات بتعيد حسابه للموظف صاحب القرار (شوف experience.refresh_stored).
    try:
        import experience
        experience.refresh_all(conn)
    except Exception:
        pass
    # لا تُنشأ كلمة سر افتراضية: أول تشغيل يمر على شاشة إنشاء حساب المدير.
    conn.commit()
    conn.close()


def _upgrade_sarky_numbers(conn):
    """رقم السركي: عمود جديد، فريد لما يكون مليان، وبيتعبّى من رقم المستند في Access.

    في Access الرقم هو id_sarky على tpl_sarky_new (مستند السركي)، وكل تكليف في
    tpl_inter_sarky بيشاور عليه. فالرقم للمستند، والصفوف اللي جوه بتاخده منه.
    """
    if not _has_table(conn, "sarky_docs"):
        return
    conn.execute("UPDATE sarky_docs SET sarky_no=TRIM(source_id)"
                 " WHERE TRIM(COALESCE(sarky_no,''))=''"
                 " AND TRIM(COALESCE(source_id,''))<>''")
    conn.execute("CREATE UNIQUE INDEX IF NOT EXISTS idx_sarky_no ON sarky_docs(sarky_no)"
                 " WHERE TRIM(COALESCE(sarky_no,''))<>''")


SARKY_REPORT_VIEW = """
-- تقرير السركي بيقرا من المعاملات ومن مستندات السركي المستوردة (sarky_docs/sarky_entries)
-- في نفس الشكل، وإلا المستندات اللي جاية من ملف Access ما كانتش بتظهر في التقرير خالص.
DROP VIEW IF EXISTS sarky_report_rows;
CREATE VIEW sarky_report_rows AS
SELECT t.id AS id, t.direction AS direction, t.code AS code, t.name AS name,
       t.region AS region, t.authority AS authority, t.department AS department,
       t.from_date AS from_date, t.duration AS duration, t.interval AS interval,
       t.end_date AS end_date, t.subject AS subject, t.note AS note, t.answer AS answer,
       t.decision_no AS decision_no, t.sarky AS sarky, t.sarky_no AS sarky_no,
       t.date_answer AS date_answer, t.created_at AS created_at,
       emp.job_title AS job_title,
       emp.region AS emp_region,
       COALESCE(NULLIF(TRIM(t.from_date), ''), t.created_at) AS incoming_date,
       t.subject AS topic
FROM transactions t
LEFT JOIN employees emp ON emp.code = t.code
WHERE TRIM(COALESCE(t.sarky, '')) <> ''
UNION ALL
SELECT 1000000 + e.id, 'صادر', e.employee_code,
       COALESCE(e.employee_name, ''),
       emp.region,
       '', '', d.doc_date, '', '', '',
       d.address, e.note, e.answer, '', 'سركي', d.sarky_no, e.answer_date,
       d.created_at,
       emp.job_title,
       emp.region,
       COALESCE(NULLIF(TRIM(d.doc_date), ''), d.created_at),
       e.note
FROM sarky_entries e
JOIN sarky_docs d ON d.id = e.doc_id
LEFT JOIN employees emp ON emp.code = e.employee_code;
"""

POSITION_BOXES_DDL = """
CREATE TABLE IF NOT EXISTS position_boxes(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  region TEXT NOT NULL,
  department TEXT NOT NULL DEFAULT '',
  level TEXT NOT NULL,
  boxes INTEGER NOT NULL DEFAULT 0,
  note TEXT,
  created_at TEXT, updated_at TEXT,
  UNIQUE(region, department, level)
);
"""


def _upgrade_position_boxes(conn):
    """قاعدة قديمة: الصناديق كانت (منطقة + مستوى) بس. بقت (منطقة + إدارة + مستوى).

    نعيد بناء الجدول وننقل الأعداد القديمة على إدارة فاضية (المستوى كان للمنطقة كلها).
    """
    if not _has_table(conn, "position_boxes"):
        return
    columns = [row["name"] for row in conn.execute("PRAGMA table_info(position_boxes)")]
    if "department" in columns:
        return
    old = "position_boxes_old"
    conn.execute("DROP TABLE IF EXISTS %s" % old)
    conn.execute("ALTER TABLE position_boxes RENAME TO %s" % old)
    conn.executescript(POSITION_BOXES_DDL)
    old_columns = [row["name"] for row in conn.execute("PRAGMA table_info(%s)" % old)]
    if "level" in old_columns:
        conn.execute("INSERT INTO position_boxes(region, department, level, boxes, note,"
                     " created_at, updated_at)"
                     " SELECT region, '', level, boxes, note, created_at, updated_at"
                     " FROM %s" % old)
    conn.execute("DROP TABLE %s" % old)
    conn.execute("CREATE INDEX IF NOT EXISTS idx_boxes_region ON position_boxes(region)")


def retire_override(conn):
    """السن اليدوي للمعاش لو الإعداد manual، وإلا None (يعني الجدول القانوني)."""
    rule = (get_setting(conn, "retire_rule", "law") or "law").strip()
    if rule != "manual":
        return None
    try:
        value = int(get_setting(conn, "retire_age", "60") or 60)
    except (TypeError, ValueError):
        return None
    return value if 40 <= value <= 80 else None


def today_cairo():
    """تاريخ اليوم بتوقيت القاهرة (يُستخدم لتعبئة تاريخ الرد تلقائيًا).

    إن لم تتوفر قاعدة المناطق الزمنية (ويندوز بلا حزمة tzdata) نرجع لتوقيت الجهاز،
    وهو توقيت القاهرة على جهازه.
    """
    try:
        from zoneinfo import ZoneInfo
        return datetime.now(ZoneInfo("Africa/Cairo")).date().isoformat()
    except Exception:
        return datetime.now().date().isoformat()


def now():
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def hash_password(password):
    salt = secrets.token_hex(16)
    dk = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt.encode("utf-8"), 120000)
    return "pbkdf2_sha256$120000$%s$%s" % (salt, dk.hex())


def verify_password(password, stored):
    try:
        algo, iters, salt, digest = stored.split("$")
        dk = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt.encode("utf-8"), int(iters))
        return secrets.compare_digest(dk.hex(), digest)
    except Exception:
        return False


def audit(conn, username, action, entity="", entity_id="", details=""):
    conn.execute(
        "INSERT INTO audit(ts, username, action, entity, entity_id, details) VALUES (?,?,?,?,?,?)",
        (now(), username, action, entity, str(entity_id), details))


def get_setting(conn, key, default=None):
    row = conn.execute("SELECT value FROM settings WHERE key=?", (key,)).fetchone()
    return row["value"] if row else default


def set_setting(conn, key, value):
    conn.execute(
        "INSERT INTO settings(key, value) VALUES (?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",
        (key, str(value)))
