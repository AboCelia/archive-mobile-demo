"""تهيئة البيانات الأساسية.

- `seed_rules.json` (يُحمَّل تلقائيًا): جدول «كود الوظائف» فقط — 61 وظيفة بعدد سنين
  الترقية والوظيفة المرشح عليها. هذا هو الحد الأدنى اللازم ليعمل حساب الترقيات
  بنفس قواعد الملف الأصلي، ولا يحتوي أي بيانات موظفين.
- `seed_org.json` (بالخيار --org): بياناته التنظيمية التشغيلية (الأقسام، المناطق،
  جهات الإرسال، الملاحظات، أنواع السركي) منقولة من ملفه. لا تُحمَّل افتراضيًا لأنها
  بيانات عمله، ويمكنه تعديلها أو حذفها من الشاشات.
- `--demo`: موظفون تجريبيون بأسماء وهمية وبيانات اتصال غير حقيقية.

الاستخدام:
    python seed.py              # قواعد الترقيات فقط
    python seed.py --org        # + البيانات التنظيمية
    python seed.py --demo       # + موظفون تجريبيون (يمكن مع --org)
"""
import argparse
import json
import os
import random
from datetime import date, timedelta

import db

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
RULES_FILE = os.path.join(BASE_DIR, "seed_rules.json")
ORG_FILE = os.path.join(BASE_DIR, "seed_org.json")

FIRST_NAMES = ["أحمد", "محمد", "محمود", "مصطفى", "إبراهيم", "خالد", "سامي", "هشام",
               "منى", "سارة", "هدى", "نهى", "إيمان", "أمل"]
LAST_NAMES = ["تجريبي", "نموذجي", "افتراضي", "اختباري"]


def _insert_many(conn, table, items, columns):
    if conn.execute("SELECT COUNT(*) c FROM %s" % table).fetchone()["c"]:
        return 0
    count = 0
    for item in items:
        try:
            conn.execute(
                "INSERT INTO %s (%s) VALUES (%s)" % (table, ", ".join(columns),
                                                    ", ".join("?" for _ in columns)),
                [item.get(c, "") for c in columns])
            count += 1
        except Exception:
            continue
    return count


def load_rules(conn):
    with open(RULES_FILE, encoding="utf-8") as fh:
        data = json.load(fh)
    return {"job_codes": _insert_many(conn, "job_codes", data["job_codes"],
                                      ["title", "code", "years_required", "next_title"])}


def load_org(conn):
    if not os.path.exists(ORG_FILE):
        return {}
    with open(ORG_FILE, encoding="utf-8") as fh:
        data = json.load(fh)
    # أنواع الحالات (tpl_alqesm في الملف الأصلي) وعلم «خصم» لكل نوع
    for item in data.get("case_types", []):
        conn.execute("INSERT OR IGNORE INTO case_types(name, direction, is_deduction) VALUES(?,?,?)",
                     (item.get("name", ""), item.get("direction", ""), item.get("is_deduction", 0)))
    # أماكن السركي (tpl_sarky في الملف الأصلي)
    for name in data.get("sarky_addresses", []):
        conn.execute("INSERT OR IGNORE INTO sarky_addresses(name) VALUES(?)", (name,))
    for item in data.get("decision_types", []):
        conn.execute("INSERT OR IGNORE INTO decision_types(name, source_count) VALUES(?,?)",
                     (item.get("name", ""), item.get("count", 0)))
    return {
        "departments": _insert_many(conn, "departments", data.get("departments", []),
                                    ["direction", "name", "deduction"]),
        "authorities": _insert_many(conn, "authorities", data.get("authorities", []), ["name"]),
        "regions": _insert_many(conn, "regions", data.get("regions", []), ["name"]),
        "note_types": _insert_many(conn, "note_types", data.get("note_types", []),
                                   ["title", "body", "d"]),
        "sarky_types": _insert_many(conn, "sarky_types", data.get("sarky_types", []), ["name"]),
    }


def load_org_missing(conn):
    """يضيف الصفوف التنظيمية الناقصة فقط (INSERT OR IGNORE) دون المساس بتعديلات المستخدم.

    تُستدعى من الترقية: النسخة الجديدة تحتاج قوائم (أنواع الحالات، أماكن السركي) التي لم تكن
    موجودة في النسخ الأقدم، ولا يجوز أن تمسح ما عدّله المستخدم.
    """
    if not os.path.exists(ORG_FILE):
        return {}
    with open(ORG_FILE, encoding="utf-8") as fh:
        data = json.load(fh)
    added = {}
    simple = {"departments": "departments", "authorities": "authorities", "regions": "regions",
              "sarky_types": "sarky_types", "sarky_addresses": "sarky_addresses"}
    for key, table in simple.items():
        count = 0
        for item in data.get(key, []):
            name = item.get("name") if isinstance(item, dict) else item
            if not name:
                continue
            cur = conn.execute("INSERT OR IGNORE INTO %s(name) VALUES(?)" % table, (name,))
            count += cur.rowcount if cur.rowcount and cur.rowcount > 0 else 0
        added[table] = count
    count = 0
    for item in data.get("note_types", []):
        name = item.get("title") if isinstance(item, dict) else item
        if not name:
            continue
        cur = conn.execute("INSERT OR IGNORE INTO note_types(title, body) VALUES(?, '')", (name,))
        count += cur.rowcount if cur.rowcount and cur.rowcount > 0 else 0
    added["note_types"] = count
    count = 0
    for item in data.get("decision_types", []):
        if not item.get("name"):
            continue
        cur = conn.execute("INSERT OR IGNORE INTO decision_types(name, source_count) VALUES(?,?)",
                           (item.get("name", ""), item.get("count", 0)))
        count += cur.rowcount if cur.rowcount and cur.rowcount > 0 else 0
    added["decision_types"] = count
    count = 0
    for item in data.get("case_types", []):
        cur = conn.execute("INSERT OR IGNORE INTO case_types(name, direction, is_deduction)"
                           " VALUES(?,?,?)",
                           (item.get("name", ""), item.get("direction", ""),
                            item.get("is_deduction", 0)))
        count += cur.rowcount if cur.rowcount and cur.rowcount > 0 else 0
    added["case_types"] = count
    count = 0
    for item in data.get("job_codes", []):
        cur = conn.execute("INSERT OR IGNORE INTO job_codes(title, code, years_required, next_title)"
                           " VALUES(?,?,?,?)",
                           (item.get("title", ""), item.get("code", ""),
                            item.get("years_required", 0), item.get("next_title", "")))
        count += cur.rowcount if cur.rowcount and cur.rowcount > 0 else 0
    added["job_codes"] = count
    conn.commit()
    return added


def add_demo_employees(conn, count=12):
    jobs = conn.execute("SELECT title FROM job_codes ORDER BY id").fetchall()
    regions = [r["name"] for r in conn.execute("SELECT name FROM regions")]
    departments = [r["name"] for r in conn.execute("SELECT name FROM departments")]
    if not jobs:
        print("حمّل قواعد الترقيات أولًا")
        return 0
    rnd = random.Random(20261217)
    added = 0
    for i in range(count):
        name = "%s %s %d" % (rnd.choice(FIRST_NAMES), rnd.choice(LAST_NAMES), i + 1)
        code = "T%05d" % (100 + i)
        experience = date(2010, 1, 1) + timedelta(days=rnd.randint(0, 4000))
        last_promo = experience + timedelta(days=rnd.randint(700, 2500))
        conn.execute(
            "INSERT OR IGNORE INTO employees(code, name, gender, religion, region, department,"
            " job_title, job_code_title, grade, level, technical_dep, original_admin, secondment,"
            " experience_start, last_promotion_date, mobile, national_id, created_at, updated_at)"
            " VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
            (code, name, rnd.choice(["ذكر", "أنثى"]), "", rnd.choice(regions) if regions else "",
             rnd.choice(departments) if departments else "", "موظف تجريبي", rnd.choice(jobs)["title"],
             "", "", "", "", "", experience.isoformat(), last_promo.isoformat(),
             "", "", db.now(), db.now()))
        added += 1
    conn.commit()
    return added


def add_demo_sarky(conn):
    """معاملات سركي تجريبية + صف فروق تجريبي (بيانات وهمية بحتة)."""
    employees = conn.execute("SELECT code, name, region FROM employees ORDER BY id LIMIT 5").fetchall()
    types = [r["name"] for r in conn.execute("SELECT name FROM sarky_types ORDER BY id")]
    if not employees or not types:
        return 0
    added = 0
    for i, emp in enumerate(employees):
        conn.execute(
            "INSERT INTO transactions(direction, code, name, region, authority, department, from_date,"
            " duration, interval, subject, note, answer, sarky, date_answer, created_at, updated_at)"
            " VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
            ("وارد", emp["code"], emp["name"], emp["region"] or "", "إدارة تجريبية",
             "قسم تجريبي", (date(2026, 9, 1) + timedelta(days=i * 7)).isoformat(), 3, "m",
             "خطاب تجريبي رقم %d" % (i + 1), "ملاحظة تجريبية", "تم" if i % 2 == 0 else "",
             types[i % len(types)], (date(2026, 9, 5) + timedelta(days=i * 7)).isoformat(),
             db.now(), db.now()))
        added += 1
    conn.execute(
        "INSERT INTO differences_rows(employee_code, employee_name, region, regular_days,"
        " casual_days, sick_days, overtime, late_hours, late_count, late_penalty, total_penalty,"
        " error_fields, created_at) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)",
        (employees[0]["code"], employees[0]["name"], employees[0]["region"] or "",
         26, 1, 0, 4.5, 1.25, 2, 15, 15, "", db.now()))
    conn.commit()
    return added


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--org", action="store_true", help="تحميل البيانات التنظيمية من ملفه")
    parser.add_argument("--demo", action="store_true", help="إضافة موظفين تجريبيين")
    args = parser.parse_args()
    db.init_db()
    conn = db.connect()
    print("قواعد الترقيات:", load_rules(conn))
    conn.commit()
    if args.org:
        print("البيانات التنظيمية:", load_org(conn))
        conn.commit()
    if args.demo:
        print("موظفون تجريبيون:", add_demo_employees(conn))
        print("معاملات سركي تجريبية:", add_demo_sarky(conn))
    conn.close()


if __name__ == "__main__":
    main()
