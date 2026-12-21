# -*- coding: utf-8 -*-
"""تنظيف شاشة الملاحظات (قرار المستخدم ٢٠/١٢): نسخة احتياطية، وبعدين حذف كل
أنواع الملاحظات ما عدا اللي جاية من جدول tpl_NOTS في الأكسس (source_id موجود).

التشغيل:
    python cleanup_notes.py            # معاينة بس، مفيش أي تغيير
    python cleanup_notes.py --apply    # بينفّذ: نسخة احتياطية ثم الحذف

بيشتغل على قاعدة البرنامج (data/archive.db افتراضيًا) وبيرجّع الأرقام قبل/بعد.
"""
import argparse
import os
import shutil
import sqlite3
import sys
from datetime import datetime

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

import db  # noqa: E402


def _counts(conn):
    total = conn.execute("SELECT COUNT(*) c FROM note_types").fetchone()[0]
    kept = conn.execute("SELECT COUNT(*) c FROM note_types"
                        " WHERE TRIM(COALESCE(source_id,''))<>''").fetchone()[0]
    return total, kept


def main(argv=None):
    parser = argparse.ArgumentParser(description="تنظيف الملاحظات مع نسخة احتياطية")
    parser.add_argument("--db", default=os.path.join(HERE, "data", "archive.db"))
    parser.add_argument("--apply", action="store_true", help="تنفيذ الحذف (من غيرها معاينة)")
    args = parser.parse_args(argv)

    path = os.path.abspath(args.db)
    if not os.path.exists(path):
        print("مفيش قاعدة بيانات في: %s" % path)
        return 2
    db.init_db(path)                     # يتأكد إن الأعمدة الجديدة موجودة
    conn = db.connect(path)
    total, kept = _counts(conn)
    print("قبل: %d ملاحظة، منها %d من tpl_NOTS (source_id) و%d هتتشال"
          % (total, kept, total - kept))
    if kept == 0:
        conn.close()
        print("متوقفت: مفيش أي ملاحظة عليها source_id — الحذف كان هيشيل كل حاجة.")
        print("استورد ملف tpl_NOTS الأول (شاشة الملاحظات ← استيراد) وبعدين شغّل الأمر تاني.")
        return 3
    if not args.apply:
        conn.close()
        print("دي معاينة بس. للتنفيذ: python cleanup_notes.py --apply")
        return 0

    stamp = datetime.now().strftime("%Y-%m-%d-%H%M")
    backup = "%s-notes-backup-%s.db" % (os.path.splitext(path)[0], stamp)
    conn.close()
    shutil.copy2(path, backup)
    print("نسخة احتياطية: %s" % backup)

    conn = db.connect(path)
    cur = conn.execute("DELETE FROM note_types WHERE TRIM(COALESCE(source_id,''))=''")
    deleted = cur.rowcount
    conn.commit()
    after, kept_after = _counts(conn)
    intact = conn.execute("SELECT COUNT(*) c FROM note_types"
                          " WHERE TRIM(COALESCE(instructions,''))<>''").fetchone()[0]
    conn.execute("INSERT INTO settings(key, value) VALUES('notes_cleanup', ?)"
                 " ON CONFLICT(key) DO UPDATE SET value=excluded.value",
                 ("%s | deleted=%d | kept=%d" % (datetime.now().isoformat(" "), deleted, after),))
    conn.commit()
    conn.close()
    print("اتشال: %d" % deleted)
    print("بعد: %d ملاحظة (منهم %d فيها «التعليمات»)" % (after, intact))
    return 0


if __name__ == "__main__":
    sys.exit(main())
