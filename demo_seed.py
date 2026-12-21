"""بيانات تجريبية بالكامل لنسخة العرض على الموبايل.

كل شيء هنا مُختلَق: أسماء الشركة والإدارات والمناطق والوظائف والموظفين والأرقام القومية
والهواتف. لا يُقرأ أي ملف من ملفات العمل (`seed_rules.json` و`seed_org.json` غير مستخدمين)،
ولا يُستورد أي شيء من ملف Access.
"""
from datetime import date, timedelta

import db

COMPANY = "شركة النموذج التجريبية"

REGIONS = ["منطقة ألفا", "منطقة بيتا", "منطقة جاما"]
DEPARTMENTS = ["إدارة العرض", "إدارة المتابعة", "إدارة التقارير", "إدارة الموارد"]
AUTHORITIES = ["جهة الاختبار الأولى", "جهة الاختبار الثانية"]
JOB_CODES = [
    ("وظيفة تمثيلية 1", "J-101", 3, "وظيفة تمثيلية 2"),
    ("وظيفة تمثيلية 2", "J-102", 4, "وظيفة تمثيلية 3"),
    ("وظيفة تمثيلية 3", "J-103", 5, ""),
    ("وظيفة تمثيلية 4", "J-104", 2, "وظيفة تمثيلية 5"),
    ("وظيفة تمثيلية 5", "J-105", 6, ""),
]
NOTE_TYPES = ["ملاحظة نموذجية 1", "ملاحظة نموذجية 2", "ملاحظة نموذجية 3"]
SARKY_TYPES = ["سركي نموذجي 1", "سركي نموذجي 2", "سركي نموذجي 3"]
SARKY_ADDRESSES = ["موقع ألفا", "موقع بيتا", "موقع جاما"]

FIRST = ["سالم", "نادر", "ريم", "هالة", "كريم", "لمياء", "فادي", "سمر", "باسم", "دينا",
         "عادل", "منال"]
LAST = ["التجريبي", "الافتراضي", "النموذجي", "الاختباري"]


def _clear(conn):
    for table in ("sarky_entries", "sarky_docs", "sarky_addresses", "daily_results", "daily_rows",
                  "daily_batches", "differences_rows", "case_families", "promotions", "decisions",
                  "transactions", "attendance", "store_moves", "files", "employees", "job_codes",
                  "departments", "authorities", "regions", "note_types", "sarky_types", "users",
                  "audit", "settings"):
        conn.execute("DELETE FROM %s" % table)
    conn.commit()


def seed(conn):
    """يبني قاعدة عرض نظيفة كل مرة (القرص على الاستضافة المجانية مؤقت)."""
    _clear(conn)
    db.set_setting(conn, "app_name", COMPANY)
    db.set_setting(conn, "company_name", COMPANY)
    for name in REGIONS:
        conn.execute("INSERT OR IGNORE INTO regions(name) VALUES(?)", (name,))
    for name in DEPARTMENTS:
        conn.execute("INSERT OR IGNORE INTO departments(name) VALUES(?)", (name,))
    for name in AUTHORITIES:
        conn.execute("INSERT OR IGNORE INTO authorities(name) VALUES(?)", (name,))
    for name in NOTE_TYPES:
        conn.execute("INSERT OR IGNORE INTO note_types(title, body) VALUES(?,?)", (name, ""))
    for name in SARKY_TYPES:
        conn.execute("INSERT OR IGNORE INTO sarky_types(name) VALUES(?)", (name,))
    for name in SARKY_ADDRESSES:
        conn.execute("INSERT OR IGNORE INTO sarky_addresses(name) VALUES(?)", (name,))
    for title, code, years, nxt in JOB_CODES:
        conn.execute("INSERT OR IGNORE INTO job_codes(title, code, years_required, next_title)"
                     " VALUES(?,?,?,?)", (title, code, years, nxt))

    today = date.today()
    employees = []
    for i in range(10):
        code = "D%04d" % (100 + i)
        name = "%s %s %d" % (FIRST[i % len(FIRST)], LAST[i % len(LAST)], i + 1)
        employees.append(code)
        conn.execute(
            "INSERT INTO employees(code, name, gender, religion, region, department, job_title,"
            " job_code_title, experience_start, last_promotion_date, mobile, national_id,"
            " created_at, updated_at) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
            (code, name, "ذكر" if i % 2 == 0 else "أنثى", "", REGIONS[i % len(REGIONS)],
             DEPARTMENTS[i % len(DEPARTMENTS)], "وظيفة تمثيلية %d" % (i % 5 + 1),
             JOB_CODES[i % len(JOB_CODES)][0],
             (today - timedelta(days=2000 + i * 120)).isoformat(),
             (today - timedelta(days=800 + i * 90)).isoformat(),
             "0100000%04d" % i, "29000000%05d" % i, db.now(), db.now()))

    # حالات: أنواع من عائلات الحالات المعروفة، وأرقام أداء تجريبية
    kinds = [("مرضى", "لم يتم الرد", -40, 1), ("مرضى", "تم الرد", -10, 1),
             ("تكليف", "لم يتم الرد", -5, 2), ("تجديد تكليف", "لم يتم الرد", -3, 2),
             ("قوميسيون", "تنفيذ", -20, 1), ("ساعه خاصه", "تم الرد", -8, 1),
             ("اجازة خاصه", "لم يتم الرد", -15, 1), ("كورونا", "لم يتم الرد", -1, 1),
             ("نصف وقت", "تم الرد", -25, 1), ("اجازة وضع", "لم يتم الرد", -60, 3)]
    for i, (kind, answer, offset, duration) in enumerate(kinds):
        conn.execute(
            "INSERT INTO transactions(direction, code, name, region, authority, department,"
            " from_date, duration, interval, answer, subject, note, sarky, created_at)"
            " VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
            ("وارد", employees[i % len(employees)], "موظف تجريبي %d" % (i + 1),
             REGIONS[i % len(REGIONS)], AUTHORITIES[i % len(AUTHORITIES)], kind,
             (today + timedelta(days=offset)).isoformat(), duration, "m", answer,
             "طلب نموذجي %d" % (i + 1), "ملاحظة نموذجية", SARKY_TYPES[i % len(SARKY_TYPES)],
             db.now()))

    # سركي تجريبي
    cur = conn.execute("INSERT INTO sarky_docs(doc_date, address, note, created_at) VALUES(?,?,?,?)",
                       (today.isoformat(), SARKY_ADDRESSES[0], "سركي تجريبي", db.now()))
    doc_id = cur.lastrowid
    for i in range(5):
        conn.execute(
            "INSERT INTO sarky_entries(doc_id, employee_code, employee_name, note, answer,"
            " answer_date, nom, created_at) VALUES(?,?,?,?,?,?,?,?)",
            (doc_id, employees[i], "موظف تجريبي %d" % (i + 1), "ملاحظة %d" % (i + 1),
             ["لم يتم الرد", "تم الرد", "تنفيذ", "لم يتم الرد", "تم الرد"][i],
             today.isoformat() if i % 2 else "", i + 1, db.now()))

    # بيان يومي تجريبي
    cur = conn.execute("INSERT INTO daily_batches(title, period, created_at) VALUES(?,?,?)",
                       ("بيان نموذجي", today.strftime("%Y-%m"), db.now()))
    batch_id = cur.lastrowid
    for i, code in enumerate(employees[:6]):
        conn.execute(
            "INSERT INTO daily_rows(batch_id, employee_code, employee_name, work_date, variable,"
            " permits, overtime, distance, special_hours, approved_in, approved_out, fp_in, fp_out,"
            " note) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
            (batch_id, code, "موظف تجريبي %d" % (i + 1),
             (today - timedelta(days=i)).isoformat(),
             ["A", "x", "p", "s", "e", "ee"][i], i, i % 3, 0, i % 2,
             (today - timedelta(days=i)).isoformat(), (today - timedelta(days=i)).isoformat(),
             (today - timedelta(days=i)).isoformat() + " 08:%02d" % (20 + i),
             (today - timedelta(days=i)).isoformat() + " 15:15", "عمل" if i % 2 == 0 else ""))

    # قرارات تجريبية
    for i, code in enumerate(employees[:4]):
        conn.execute(
            "INSERT INTO decisions(employee_code, employee_name, decision_type, decision_no,"
            " from_date, notes, created_at) VALUES(?,?,?,?,?,?,?)",
            (code, "موظف تجريبي %d" % (i + 1), "ترقية", str(900 + i),
             (today - timedelta(days=30 * (i + 1))).isoformat(), "قرار نموذجي", db.now()))
    conn.commit()
    return {"employees": len(employees), "doc": doc_id, "batch": batch_id}


def create_demo_user(conn, username, password):
    """حساب عرض واحد بدور «متابعة» — لا يوجد مدير على النسخة المستضافة."""
    conn.execute("DELETE FROM users")
    conn.execute("INSERT INTO users(username, password_hash, role, full_name, created_at)"
                 " VALUES(?,?,?,?,?)",
                 (username, db.hash_password(password), "viewer", "حساب العرض", db.now()))
    conn.commit()
