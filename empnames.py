"""قراءة اسم الموظف من مصدر واحد.

المشكلة اللي بيحلها: بعض الجداول (البيان اليومي مثلًا) بتتخزن فيها صفوف فيها
«رقم الأداء» من غير اسم، أو الاسم فيها من ملف المستورد مش من ملف الموظفين.
هنا بنبني فهرس مرة واحدة من جدول employees، وبنطبّع رقم الأداء قبل الربط
(مسافات + علامة غير مرئية + كسر «.0» اللي بيطلع من إكسل)، وبعدين نرجّع
الاسم بالأولوية: الاسم المخزّن في الصف ← اسم ملف الموظفين ← فاضي.
"""


def normalize_code(value):
    """رقم أداء موحّد للمقارنة: من غير مسافات ولا «.0» في الآخر."""
    if value is None:
        return ""
    text = str(value).replace("\u00a0", " ").replace("\u200f", "").replace("\u200e", "")
    text = text.strip()
    if text.endswith(".0") and text[:-2].strip().isdigit():
        text = text[:-2].strip()
    return text


def name_index(conn):
    """{رقم الأداء المطبَّع: الاسم} من ملف الموظفين."""
    index = {}
    for row in conn.execute("SELECT code, name FROM employees").fetchall():
        code = normalize_code(row["code"])
        name = (row["name"] or "").strip()
        if code and name:
            index[code] = name
    return index


def resolve(index, code, stored=""):
    """الاسم المخزّن في الصف، وإلا اسم ملف الموظفين، وإلا نص فاضي."""
    name = (stored or "").strip()
    if name:
        return name
    return index.get(normalize_code(code), "")


def fill_names(conn, rows, code_key="employee_code", name_key="employee_name", index=None):
    """يكمّل الاسم الفاضي في قايمة صفوف (Row أو dict) من ملف الموظفين."""
    if index is None:
        index = name_index(conn)
    if not index:
        return rows
    filled = []
    for row in rows:
        item = dict(row)
        current = item.get(name_key)
        if not (current or "").strip():
            item[name_key] = index.get(normalize_code(item.get(code_key)), "")
        filled.append(item)
    return filled


# ---- استخدام عام في التصديرات ----
_CURRENT = {"index": {}}

CODE_LABELS = ("رقم الأداء", "رقم_اداء", "رقم اداء", "رقم_الأداء", "الكود", "كود الموظف")
NAME_LABELS = ("الاسم", "الاســــــــــم", "اسم الموظف", "الاسم_المستعار", "اسم")


def set_index(index):
    _CURRENT["index"] = index or {}


def current_index():
    return _CURRENT["index"]


def _find(headers, labels):
    for index, label in enumerate(headers):
        text = str(label or "").strip()
        if text in labels:
            return index
    return None


def fill_table(headers, rows, index=None):
    """يكمّل عمود الاسم الفاضي في جدول تصدير (قوائم صفوف) من ملف الموظفين.

    بيدوّر على عمود رقم الأداء وعمود الاسم بعناوينهم العربية، فبيشتغل مع أي تصدير
    من غير ما كل شاشة تنده حاجة.
    """
    index = current_index() if index is None else index
    if not index:
        return rows
    code_at = _find(headers, CODE_LABELS)
    name_at = _find(headers, NAME_LABELS)
    if code_at is None or name_at is None:
        return rows
    out = []
    for row in rows:
        item = list(row)
        if name_at < len(item) and not str(item[name_at] or "").strip():
            code = item[code_at] if code_at < len(item) else ""
            item[name_at] = index.get(normalize_code(code), "")
        out.append(item)
    return out
