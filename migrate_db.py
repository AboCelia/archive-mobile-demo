"""ترقية قاعدة البيانات من نسخة سابقة بأمان.

يُستدعى من run.bat قبل تشغيل البرنامج:
  1) لو القاعدة موجودة: يأخذ نسخة احتياطية منها في data/backups/ قبل أي تغيير.
  2) يطبّق ترقيات المخطط (إضافة جداول/أعمدة ناقصة) دون حذف أي بيانات.
  3) يطبع ملخص ما تم.

الترقية آمنة لأن كل الجداول تُنشأ بـ IF NOT EXISTS، والأعمدة الجديدة تُضاف بـ ALTER TABLE،
وإعدادات القواعد الجديدة تُضاف بـ INSERT OR IGNORE فلا تُستبدل قيمة عدّلها المستخدم.
"""
import os
import shutil
import sqlite3
from datetime import datetime

import db


def backup(path):
    if not os.path.exists(path):
        return None
    folder = os.path.join(os.path.dirname(path), "backups")
    os.makedirs(folder, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
    target = os.path.join(folder, "archive-before-upgrade-%s.db" % stamp)
    shutil.copy2(path, target)
    return target


def table_columns(conn, table):
    return [row[1] for row in conn.execute("PRAGMA table_info(%s)" % table)]


def adopt_legacy_database(path, base_dir=None):
    """نسخ قاعدة بيانات قديمة وُضعت بجوار run.bat إلى مجلد data (نسخة، لا نقل).

    النسخ الأقدم من البرنامج كانت تحفظ `archive.db` في مجلد البرنامج نفسه؛ النسخة الحالية
    تقرأ من `data/archive.db` فقط. بدون هذه الخطوة، نسخ مجلد `data` وحده لا ينقل شيئًا.
    """
    legacy = os.path.join(base_dir or os.path.dirname(os.path.abspath(__file__)), "archive.db")
    if os.path.exists(path) or not os.path.exists(legacy):
        return None
    os.makedirs(os.path.dirname(path), exist_ok=True)
    shutil.copy2(legacy, path)
    return legacy


def upgrade(path=None):
    path = path or db.DB_PATH
    adopted = adopt_legacy_database(path)
    if adopted:
        print("وُجدت قاعدة بيانات قديمة بجوار run.bat وتم نسخها إلى data/archive.db:", adopted)
    existed = os.path.exists(path)
    backup_path = backup(path) if existed else None
    before = {}
    if existed:
        conn = sqlite3.connect(path)
        for (name,) in conn.execute("SELECT name FROM sqlite_master WHERE type='table'"):
            before[name] = conn.execute("SELECT COUNT(*) FROM %s" % name).fetchone()[0]
        conn.close()
    db.init_db(path)
    # قاعدة النسخة الأولى (15 ديسمبر): نقل بياناتها إلى المخطط الحالي قبل أي شيء آخر
    v1_report = None
    try:
        import migrate_v1
        v1_report = migrate_v1.migrate(path)
        if v1_report.get("v1") and not v1_report.get("already"):
            print("ترحيل من النسخة الأولى:", v1_report.get("counts"))
    except Exception as exc:
        print("تنبيه: تعذّر ترحيل بيانات النسخة الأولى:", exc)
    conn = db.connect(path)
    # إضافة الصفوف التنظيمية الناقصة فقط (لا تمسح شيئًا عدّله المستخدم)
    seeded = {}
    try:
        import seed
        seeded = seed.load_org_missing(conn)
    except Exception as exc:  # لا تفشل الترقية بسبب قوائم اختيارية
        print("تنبيه: تعذّر تحميل القوائم التنظيمية:", exc)
    # قاعدة الرد: «لم يتم الرد» = تاريخ الرد فاضي، في كل الجداول اللي فيها العمودين
    cleaned = {}
    try:
        import answer_rule
        for table, date_column in (("transactions", "date_answer"),
                                   ("decisions", "date_answer"),
                                   ("sarky_entries", "answer_date"),
                                   ("oracle_decisions", "date_answer")):
            columns = [row[1] for row in conn.execute("PRAGMA table_info(%s)" % table)]
            if date_column in columns:
                cleaned[table] = answer_rule.normalise_table(conn, table,
                                                             date_column=date_column)
        conn.commit()
    except Exception as exc:
        print("تنبيه: تعذّر تصحيح تواريخ الرد القديمة:", exc)
    # توحيد تنسيق التاريخ في القاعدة كلها: YYYY-MM-DD، والقيم المش مفهومة بتتعرض
    dates_report = {"changed": 0, "problems": []}
    try:
        dates_report = db.normalize_dates_report(conn)
        conn.commit()
        # init_db ساعات بيعمل التوحيد قبلنا؛ بنجمع الرقمين بدل ما نبلّغ صفر
        earlier = getattr(db, "LAST_DATE_REPORT", None) or {}
        dates_report = {"changed": (dates_report.get("changed", 0)
                                    + earlier.get("changed", 0)),
                        "problems": (dates_report.get("problems", [])
                                     + earlier.get("problems", []))}
        unique, seen = [], set()
        for item in dates_report["problems"]:
            key = (item.get("table"), item.get("column"), item.get("value"))
            if key in seen:
                continue
            seen.add(key)
            unique.append(item)
        dates_report["problems"] = unique
    except Exception as exc:
        print("تنبيه: تعذّر توحيد تنسيق التواريخ:", exc)
    after = {}
    for (name,) in conn.execute("SELECT name FROM sqlite_master WHERE type='table'"):
        after[name] = conn.execute("SELECT COUNT(*) FROM %s" % name).fetchone()[0]
    conn.close()
    lost = {k: (v, after.get(k)) for k, v in before.items() if after.get(k, 0) < v}
    return {"existed": existed, "backup": backup_path, "before": before, "after": after,
            "lost": lost, "seeded": seeded, "adopted": adopted, "v1": v1_report,
            "answer_dates_cleared": cleaned, "dates": dates_report}


def main():
    result = upgrade()
    print("قاعدة البيانات:", "موجودة" if result["existed"] else "جديدة")
    if result["backup"]:
        print("نسخة احتياطية قبل الترقية:", result["backup"])
    for name, count in sorted(result["after"].items()):
        old = result["before"].get(name)
        if old is None:
            print("  جدول جديد: %s (%d صفًا)" % (name, count))
    if result["lost"]:
        print("تحذير: جداول نقص عدد صفوفها:", result["lost"])
    else:
        print("لم يُفقد أي صف من أي جدول.")


if __name__ == "__main__":
    main()
