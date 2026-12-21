"""أرقام السركي: التوليد التلقائي لمستند جديد.

القاعدة: الرقم الجديد = أكبر رقم موجود + 1، وبيتحسب جوه نفس المعاملة اللي بتكتب
المستند، فلو اتحفظ مستندان في نفس اللحظة ماياخدوش نفس الرقم. الأرقام اللي جاية من
ترحيل Access أو من استيراد داخلة في الحساب لأنها كلها في نفس العمود، والمقارنة
بالقيمة الرقمية مش النصية (فـ 99 قبل 100).

الرقم اللي بيكتبه المستخدم بنفسه بيفضل هو اللي بيتحفظ، والتحقق من التكرار شغال عليه.
"""
import sqlite3

# الرقم الرقمي: أرقام بس بعد التشذيب
NUMERIC = ("TRIM(COALESCE(sarky_no,'')) <> ''"
           " AND TRIM(COALESCE(sarky_no,'')) NOT GLOB '*[^0-9]*'")


def highest(conn):
    """أكبر رقم سركي رقمي موجود (0 لو مفيش)."""
    row = conn.execute("SELECT COALESCE(MAX(CAST(TRIM(sarky_no) AS INTEGER)), 0) AS top"
                       " FROM sarky_docs WHERE " + NUMERIC).fetchone()
    return int(row["top"] or 0)


def next_number(conn):
    """الرقم اللي المفروض يظهر في الفورم."""
    return str(highest(conn) + 1)


def insert_document(conn, doc_date, address, note, wanted="", created_at=None, attempts=5):
    """يكتب مستند سركي برقم مضمون إنه مش مكرر.

    wanted فاضي = توليد تلقائي. لو الرقم اتاخد في نفس اللحظة من حد تاني، بنعيد
    المحاولة برقم أعلى بدل ما نرمي خطأ للمستخدم.
    """
    import db
    created_at = created_at or db.now()
    number = (wanted or "").strip()
    if number:
        if conn.execute("SELECT 1 FROM sarky_docs WHERE TRIM(sarky_no)=?", (number,)).fetchone():
            raise ValueError("رقم السركي %s مستخدم بالفعل في مستند تاني" % number)
        cur = conn.execute("INSERT INTO sarky_docs(sarky_no, doc_date, address, note, created_at)"
                           " VALUES(?,?,?,?,?)", (number, doc_date, address, note, created_at))
        return cur.lastrowid, number

    for _attempt in range(attempts):
        try:
            conn.execute("BEGIN IMMEDIATE")
        except sqlite3.OperationalError:
            pass                      # فيه معاملة مفتوحة بالفعل من نفس الاتصال
        try:
            number = next_number(conn)
            cur = conn.execute(
                "INSERT INTO sarky_docs(sarky_no, doc_date, address, note, created_at)"
                " VALUES(?,?,?,?,?)", (number, doc_date, address, note, created_at))
            return cur.lastrowid, number
        except sqlite3.IntegrityError:
            conn.rollback()
            continue
    raise ValueError("ما قدرناش نولّد رقم سركي جديد — جرّب تاني")
