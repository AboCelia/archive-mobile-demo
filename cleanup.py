"""تنظيف قاعدة البيانات: فصل أنواع المتغيرات عن الموظفين، وإزالة تكرار الأقسام.

كل حاجة هنا **وسم أو دمج صفوف مكررة**، مش حذف بيانات:
- نوع المتغير بيتحوّل `record_kind='variable'` فيفضل بسجلاته ومعاملاته ومرفقاته،
  بس بيخرج من قايمة الموظفين وبيان الأعداد — ويرجع بزرار.
- الأقسام المكررة بتتدمج في أقل id، والمعاملات مربوطة باسم القسم (نص) فمش بتتكسر.
"""
import db

# أسماء أنواع المتغيرات زي ما هي في tpl_employ في ملف الأكسس. القايمة دي
# بتتستخدم للمطابقة بس، وأي حد يقدر يشيل أو يضيف من شاشة «أنواع المتغيرات».
VARIABLE_TYPE_NAMES = (
    "مذكرات ادارية", "سركي", "نقاط الشحن", "استمرار بعد مواعيد العمل",
    "القوي العاملة", "تسويات",
)


def norm(text):
    """توحيد الاسم للمقارنة: الهمزات والتاء المربوطة والمسافات الزيادة."""
    value = (text or "").strip()
    for src, dst in (("أ", "ا"), ("إ", "ا"), ("آ", "ا"), ("ى", "ي"), ("ة", "ه"),
                     ("ـ", "")):
        value = value.replace(src, dst)
    return " ".join(value.split())


def variable_type_names():
    return {norm(name) for name in VARIABLE_TYPE_NAMES}


def variable_candidates(conn):
    """الموظفين اللي اسمهم مطابق لاسم نوع متغير — مرشحين للتحويل.

    بيرجّع قايمة (row, transactions) عشان يبان حجم السجل قبل التحويل.
    """
    wanted = variable_type_names()
    out = []
    for row in conn.execute(
            "SELECT * FROM employees WHERE COALESCE(record_kind,'employee')<>'variable'"
            " ORDER BY id").fetchall():
        if norm(row["name"]) not in wanted:
            continue
        code = (row["code"] or "").strip()
        used = conn.execute("SELECT COUNT(*) c FROM transactions WHERE TRIM(code)=?",
                            (code,)).fetchone()["c"] if code else 0
        out.append({"row": row, "transactions": used})
    return out


def classify_variable_types(conn, names=None):
    """يحوّل المرشحين لنوع متغير. بيرجّع (عدد اللي اتحوّل، قبل، بعد)."""
    wanted = {norm(name) for name in names} if names else variable_type_names()
    before = employee_count(conn)
    changed = 0
    for row in conn.execute(
            "SELECT id, name FROM employees"
            " WHERE COALESCE(record_kind,'employee')<>'variable'").fetchall():
        if norm(row["name"]) not in wanted:
            continue
        conn.execute("UPDATE employees SET record_kind='variable' WHERE id=?", (row["id"],))
        changed += 1
    return changed, before, employee_count(conn)


def employee_count(conn):
    """عدد الموظفين الحقيقيين (من غير أنواع المتغيرات ومن غير الأسماء الوهمية)."""
    return conn.execute(
        "SELECT COUNT(*) c FROM employees WHERE COALESCE(record_kind,'employee')<>'variable'"
        " AND COALESCE(is_placeholder,0)=0").fetchone()["c"]


def department_key(text):
    """مفتاح الدمج: المسافات الزيادة وحالة الحروف بس.

    مش بنوحّد الهمزات هنا: لو دمجنا «تأمينات» مع «تامينات» باسم واحد، المعاملات
    اللي مكتوبة بالاسم التاني بقت بتشاور على قسم مش موجود. الدمج بالاسم الحرفي
    بيسيب كل اسم زي ما هو وبيشيل الصفوف المكررة بالظبط.
    """
    return " ".join((text or "").split()).casefold()


def variant_groups(conn):
    """أسماء بتختلف في الهمزات/التاء المربوطة بس — للعرض، مش للدمج."""
    groups = {}
    for row in conn.execute("SELECT id, name FROM departments ORDER BY id").fetchall():
        key = norm(row["name"])
        if not key:
            continue
        groups.setdefault(key, set()).add((row["name"] or "").strip())
    return [sorted(names) for names in groups.values() if len(names) > 1]


def department_groups(conn):
    """الأقسام المكررة: (الاسم الموحّد، الأسماء زي ما هي، عدد الصفوف)."""
    groups = {}
    for row in conn.execute("SELECT id, name FROM departments ORDER BY id").fetchall():
        key = department_key(row["name"])
        if not key:
            continue
        groups.setdefault(key, {"names": [], "ids": [], "keep": row["id"],
                                "label": (row["name"] or "").strip()})
        groups[key]["ids"].append(row["id"])
        if (row["name"] or "").strip() not in groups[key]["names"]:
            groups[key]["names"].append((row["name"] or "").strip())
    return [{"key": key, **data} for key, data in groups.items() if len(data["ids"]) > 1]


def dedupe_departments(conn):
    """يدمج الأقسام المكررة في أقل id. بيرجّع (قبل، بعد، عدد المحذوف)."""
    before = conn.execute("SELECT COUNT(*) c FROM departments").fetchone()["c"]
    removed = 0
    for group in department_groups(conn):
        keep = group["keep"]
        for dup in group["ids"]:
            if dup == keep:
                continue
            conn.execute("DELETE FROM departments WHERE id=?", (dup,))
            removed += 1
    after = conn.execute("SELECT COUNT(*) c FROM departments").fetchone()["c"]
    return before, after, removed


def preview(conn):
    """ملخص قبل التنفيذ: مرشحو أنواع المتغيرات + تكرار الأقسام."""
    candidates = variable_candidates(conn)
    groups = department_groups(conn)
    return {
        "employees": employee_count(conn),
        "variable_rows": conn.execute(
            "SELECT COUNT(*) c FROM employees WHERE COALESCE(record_kind,'employee')='variable'"
        ).fetchone()["c"],
        "candidates": candidates,
        "departments": conn.execute("SELECT COUNT(*) c FROM departments").fetchone()["c"],
        "department_groups": groups,
        "duplicate_rows": sum(len(g["ids"]) - 1 for g in groups),
        "variants": variant_groups(conn),
    }


DEPARTMENT_COLUMNS = (("employees", "department"), ("transactions", "department"),
                      ("archive_files", "department"), ("hafiz_import", "department"),
                      ("hafiz_store", "department"), ("position_boxes", "department"))


def unify_department_names(conn, source, target):
    """يوحّد اسم قسم مكتوب بطريقتين (همزة/بدون) في كل الجداول اللي فيها قسم.

    بيرجّع {"tables": [(الجدول، عدد الصفوف اللي اتغيّرت)], "departments_removed": n}.
    """
    source = (source or "").strip()
    target = (target or "").strip()
    if not source or not target or source == target:
        return {"tables": [], "departments_removed": 0}
    changed = []
    for table, column in DEPARTMENT_COLUMNS:
        try:
            cur = conn.execute("UPDATE %s SET %s=? WHERE TRIM(%s)=?" % (table, column, column),
                               (target, source))
            if cur.rowcount:
                changed.append((table, cur.rowcount))
        except Exception:               # noqa: BLE001 — جدول مش موجود في نسخة قديمة
            continue
    removed = 0
    try:
        conn.execute("UPDATE departments SET name=? WHERE TRIM(name)=?", (target, source))
        # بعد التوحيد بقى فيه صفين بنفس الاسم — بنشيل الزيادة بتاعت الاسم ده بس،
        # مش أي تكرار تاني في الجدول (ده شغل «دمج الأقسام» لوحده).
        ids = [row["id"] for row in conn.execute(
            "SELECT id FROM departments WHERE TRIM(name)=? ORDER BY id", (target,))]
        for duplicate in ids[1:]:
            conn.execute("DELETE FROM departments WHERE id=?", (duplicate,))
            removed += 1
    except Exception:                   # noqa: BLE001
        pass
    return {"tables": changed, "departments_removed": removed}
