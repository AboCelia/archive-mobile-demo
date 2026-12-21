"""ترحيل قاعدة النسخة الأولى (15 ديسمبر) إلى مخطط التطبيق الحالي.

النسخة الأولى كانت تستخدم أسماء جداول Access نفسها (`tpl_employ`، `tpl_entry`، `tpl_geha`،
`tpl_sarky_new`، `tpl_inter_sarky`، `tpl_alqesm`، `tpl_manatk`، `tpl_NOTS`)، ومستخدمًا بتشفير
كلمة سر مختلف. لذلك نسخ مجلد `data` وحده لا ينقل شيئًا إلى التطبيق الحالي: البيانات تبقى في
جداول لا يقرأها البرنامج الجديد، وحساب المستخدم القديم لا يصلح لتسجيل الدخول.

هذا السكربت:
1. يتعرّف على قاعدة النسخة الأولى (وجود جدول `tpl_entry` أو `tpl_employ`).
2. ينسخ صفوفها إلى جداول التطبيق الحالي (`employees`، `transactions`، `authorities`،
   `case_types`، `regions`، `note_types`، `sarky_docs`، `sarky_entries`).
3. ينقل جدول المستخدمين القديم إلى `users_v1_backup` ويُنشئ جدول مستخدمين بالمخطط الحالي
   فارغًا، حتى تعمل شاشة إنشاء حساب المدير في أول تشغيل.
4. لا يحذف أي جدول قديم ولا يعدّل صفوفه، ويضع علامة `migrated_from_v1` في الإعدادات
   فلا يُعاد الترحيل مرتين.

الاستخدام:
    python migrate_v1.py            # يرقّي data/archive.db إن كانت من النسخة الأولى
    python migrate_v1.py --dry-run  # يعرض ما سيُنقل دون كتابة
"""
import argparse
import os
import sqlite3
import sys

import db


def is_v1(conn):
    names = {row[0] for row in conn.execute("SELECT name FROM sqlite_master WHERE type='table'")}
    return "tpl_entry" in names or "tpl_employ" in names


def _columns(conn, table):
    return [row[1] for row in conn.execute("PRAGMA table_info(%s)" % table)]


def _rows(conn, table):
    if table not in {r[0] for r in conn.execute("SELECT name FROM sqlite_master WHERE type='table'")}:
        return []
    return [dict(row) for row in conn.execute("SELECT * FROM %s" % table)]


def _get(row, *names):
    for name in names:
        if name in row and row[name] not in (None, ""):
            return row[name]
    return None


def migrate(path, dry_run=False):
    conn = sqlite3.connect(path)
    conn.row_factory = sqlite3.Row
    if not is_v1(conn):
        conn.close()
        return {"v1": False}

    already = conn.execute("SELECT value FROM settings WHERE key='migrated_from_v1'").fetchone() \
        if "settings" in {r[0] for r in conn.execute("SELECT name FROM sqlite_master WHERE type='table'")} else None
    if already:
        conn.close()
        return {"v1": True, "already": True}

    report = {"v1": True, "already": False, "dry_run": dry_run, "counts": {}}

    # القوائم: تُضاف بالنص مع تجاهل الموجود
    def add_names(table, target, rows, key="name"):
        added = 0
        for row in rows:
            value = _get(row, key)
            if not value:
                continue
            if not dry_run:
                cur = conn.execute("INSERT OR IGNORE INTO %s(name) VALUES(?)" % target, (str(value).strip(),))
                added += cur.rowcount if cur.rowcount and cur.rowcount > 0 else 0
            else:
                added += 1
        return added

    report["counts"]["authorities"] = add_names("tpl_geha", "authorities", _rows(conn, "tpl_geha"))
    report["counts"]["regions"] = add_names("tpl_manatk", "regions", _rows(conn, "tpl_manatk"))

    # أنواع الحالات: tpl_alqesm (alqesm + khasm)
    added = 0
    for row in _rows(conn, "tpl_alqesm"):
        name = _get(row, "alqesm", "name")
        if not name:
            continue
        if not dry_run:
            cur = conn.execute("INSERT OR IGNORE INTO case_types(name, direction, is_deduction)"
                               " VALUES(?,?,?)",
                               (str(name).strip(), str(_get(row, "alersaal") or "").strip(),
                                1 if str(_get(row, "khasm") or "").strip() == "خصم" else 0))
            added += cur.rowcount if cur.rowcount and cur.rowcount > 0 else 0
        else:
            added += 1
    report["counts"]["case_types"] = added

    added = 0
    for row in _rows(conn, "tpl_NOTS"):
        title = _get(row, "title")
        if not title:
            continue
        if not dry_run:
            cur = conn.execute("INSERT OR IGNORE INTO note_types(title, body) VALUES(?, ?)",
                               (str(title).strip(), str(_get(row, "nots") or "")))
            added += cur.rowcount if cur.rowcount and cur.rowcount > 0 else 0
        else:
            added += 1
    report["counts"]["note_types"] = added

    # tpl_employ مش جدول موظفين: صفوفه أكواد أنواع المتغيرات/الملاحظات وأسماؤها
    # (سركي، نقاط الشحن، مذكرات ادارية…) مع المنطقة — ٦٠٦٧ صفًا وكلها مش أسماء ناس.
    # الموظفون الحقيقيون في ed_emp، فما نعملش موظفين من الجدول ده.
    added = 0
    report["counts"]["employees_skipped_tpl_employ"] = len(_rows(conn, "tpl_employ"))
    report["counts"]["employees"] = added

    # المعاملات
    added = skipped = 0
    for row in _rows(conn, "tpl_entry"):
        if _get(row, "mark_for_delete") in (1, "1", True):
            skipped += 1
            continue
        code = _get(row, "IDD")
        code = str(code).replace(".0", "").strip() if code not in (None, "") else ""
        name = str(_get(row, "nam_employ") or "").strip()
        if not code and not name:
            skipped += 1
            continue
        if not dry_run:
            conn.execute(
                "INSERT INTO transactions(direction, code, name, region, authority, department,"
                " from_date, duration, interval, end_date, subject, note, answer, decision_no,"
                " sarky, date_answer, created_at, updated_at)"
                " VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                (str(_get(row, "alersaal") or "").strip(), code, name,
                 str(_get(row, "manteka") or "").strip(), str(_get(row, "geha_alersaal") or "").strip(),
                 str(_get(row, "elqessm") or "").strip(), str(_get(row, "from_date") or "").strip()[:10],
                 _get(row, "almoda"), str(_get(row, "interval") or "").strip(),
                 str(_get(row, "end_date") or "").strip()[:10], str(_get(row, "Subject") or "").strip(),
                 str(_get(row, "note") or "").strip(), str(_get(row, "answer") or "").strip(),
                 _get(row, "rqm_krara"), str(_get(row, "sarky") or "").strip(),
                 str(_get(row, "date_answer") or "").strip()[:10],
                 str(_get(row, "date") or "").strip()[:10] or db.now(), db.now()))
        added += 1
    report["counts"]["transactions"] = added
    report["skipped_transactions"] = skipped

    # السركي: مستندات وتكليفات
    docs = 0
    doc_map = {}
    for row in _rows(conn, "tpl_sarky_new"):
        old_id = _get(row, "id_sarky", "id")
        if old_id in (None, ""):
            continue
        if not dry_run:
            cur = conn.execute("INSERT INTO sarky_docs(doc_date, address, note, created_at)"
                               " VALUES(?,?,?,?)",
                               (str(_get(row, "date_sarky") or "").strip()[:10],
                                str(_get(row, "address") or "").strip(), "من النسخة الأولى", db.now()))
            doc_map[str(old_id)] = cur.lastrowid
        else:
            doc_map[str(old_id)] = -1
        docs += 1
    report["counts"]["sarky_docs"] = docs

    entries = 0
    for row in _rows(conn, "tpl_inter_sarky"):
        doc_id = doc_map.get(str(_get(row, "id_sarky")))
        if not doc_id:
            continue
        code = str(_get(row, "id_adaa") or "").replace(".0", "").strip()
        if not code:
            continue
        if not dry_run:
            conn.execute("INSERT INTO sarky_entries(doc_id, employee_code, employee_name, note,"
                         " answer, answer_date, nom, created_at) VALUES(?,?,?,?,?,?,?,?)",
                         (doc_id, code, str(_get(row, "name_emp") or "").strip(),
                          str(_get(row, "nots") or "").strip(),
                          str(_get(row, "answr") or "").strip() or "لم يتم الرد",
                          str(_get(row, "dateanswer") or "").strip()[:10],
                          _get(row, "nom"), db.now()))
        entries += 1
    report["counts"]["sarky_entries"] = entries

    # المستخدمون: مخطط مختلف وتشفير مختلف ⇒ يُنقل الجدول جانبًا ويعمل إنشاء حساب جديد
    users_cols = _columns(conn, "users")
    report["users_v1_moved"] = "username" not in users_cols
    if not dry_run:
        if report["users_v1_moved"]:
            conn.execute("ALTER TABLE users RENAME TO users_v1_backup")
            conn.executescript(db.SCHEMA)
        conn.execute("INSERT OR REPLACE INTO settings(key, value) VALUES('migrated_from_v1', ?)",
                     (db.now(),))
        conn.commit()
    conn.close()
    return report


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--path", default=None)
    parser.add_argument("--dry-run", action="store_true")
    args = parser.parse_args()
    path = args.path or db.DB_PATH
    if not os.path.exists(path):
        print("لا توجد قاعدة بيانات على المسار:", path)
        return 1
    result = migrate(path, args.dry_run)
    if not result.get("v1"):
        print("القاعدة ليست من النسخة الأولى (لا يوجد tpl_entry/tpl_employ). لا شيء يُنقل.")
        return 0
    if result.get("already"):
        print("سبق ترحيل هذه القاعدة من النسخة الأولى.")
        return 0
    print("ترحيل من النسخة الأولى" + (" (معاينة بدون كتابة)" if args.dry_run else ""))
    for table, count in result["counts"].items():
        print("  %-16s %s" % (table, count))
    if result.get("skipped_transactions"):
        print("  صفوف معاملات متجاهَلة (محذوفة أو بلا رقم/اسم):", result["skipped_transactions"])
    if result.get("users_v1_moved"):
        print("  جدول المستخدمين القديم نُقل إلى users_v1_backup — ستظهر شاشة إنشاء حساب المدير.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
