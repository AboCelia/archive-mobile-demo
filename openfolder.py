"""فتح مكان المرفقات على جهاز المستخدم.

البرنامج شغال على جهازه (ويندوز)، فبنفتح الفولدر من السيرفر المحلي نفسه:
`explorer /select,<file>` بيحدد الملف جوه فولدره، و`os.startfile` بيفتح الفولدر.
لو النظام مش ويندوز (اختبار أو لينكس) بنرجّع المسار نصًا عشان المستخدم ينسخه،
وما بنحاولش نشغّل حاجة.
"""
import os
import subprocess
import sys


def is_windows():
    return sys.platform.startswith("win") or os.name == "nt"


def folder_of(path):
    """الفولدر اللي بيتفتح لمسار ملف (أو الفولدر نفسه لو المدخل فولدر)."""
    if not path:
        return ""
    return path if os.path.isdir(path) else os.path.dirname(path)


def open_path(path, select_file=None):
    """يفتح الفولدر (ويحدد الملف لو اتحدد). يرجّع (نجح؟، رسالة، المسار المعروض)."""
    path = (path or "").strip()
    if not path:
        return False, "مفيش مسار للمرفقات.", ""
    folder = folder_of(path)
    if not folder or not os.path.exists(folder):
        return False, "المسار مش موجود على الجهاز: %s" % folder, folder
    target = ""
    if select_file:
        candidate = select_file if os.path.isabs(select_file) else os.path.join(folder, select_file)
        if os.path.exists(candidate):
            target = candidate
    try:
        if is_windows():
            if target:
                subprocess.Popen(["explorer", "/select,", os.path.normpath(target)])
            else:
                os.startfile(os.path.normpath(folder))       # noqa: S606 — ويندوز
        elif sys.platform == "darwin":
            subprocess.Popen(["open", folder])
        else:
            return False, ("النظام ده مش ويندوز، فمش هيفتح فولدر لوحده. المسار: %s"
                           % folder), folder
    except OSError as exc:
        return False, "تعذّر فتح الفولدر (%s). المسار: %s" % (exc, folder), folder
    return True, "اتفتح الفولدر: %s" % folder, folder


def folders_for_files(rows, root):
    """فولدرات مرفقات سجل: مسار كل ملف من غير اسمه، من غير تكرار."""
    out = []
    for row in rows or []:
        rel = (row.get("rel_path") if hasattr(row, "get") else row["rel_path"]) or ""
        name = (row.get("stored_name") if hasattr(row, "get") else row["stored_name"]) or ""
        path = os.path.join(root, *(rel.split("/"))) if rel else os.path.join(root, name)
        folder = os.path.dirname(path)
        if folder and folder not in out:
            out.append(folder)
    return out
