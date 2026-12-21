"""نسخة واحدة من البرنامج على نفس قاعدة البيانات.

لو فتحت البرنامج مرتين، الاتنين بيتنافسوا على الكتابة وقاعدة البيانات بتتقفل. هنا
بنقفل ملف قفل جانب قاعدة البيانات عند البدء: أول نسخة بتاخده، والتانية بتطلع رسالة
واضحة وتقف بدل ما تدخل في مشاكل قفل.
"""
import os

MESSAGE = ("البرنامج مفتوح بالفعل في نافذة تانية. اقفل النافذة القديمة (أو التاب"
           " القديم على 127.0.0.1:5000) وجرّب تاني.")

_handle = None


def lock_path(db_path):
    folder = os.path.dirname(os.path.abspath(db_path)) or "."
    return os.path.join(folder, "app.lock")


def acquire(db_path):
    """يحاول يقفل الملف. يرجّع (نجح؟، رسالة). القفل بيفضل طول عمر العملية."""
    global _handle
    path = lock_path(db_path)
    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    try:
        handle = open(path, "a+b")
    except OSError as exc:
        return False, "تعذّر إنشاء ملف القفل (%s)." % exc
    try:
        if os.name == "nt":
            import msvcrt
            msvcrt.locking(handle.fileno(), msvcrt.LK_NBLCK, 1)
        else:
            import fcntl
            fcntl.flock(handle.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
    except OSError:
        handle.close()
        return False, MESSAGE
    _handle = handle                      # القفل بيفضل مفتوح طول عمر البرنامج
    return True, ""


def release():
    """يفك القفل (بيتستخدم في الاختبارات ولما البرنامج يقفل بالزوق)."""
    global _handle
    if _handle is None:
        return
    try:
        if os.name == "nt":
            import msvcrt
            msvcrt.locking(_handle.fileno(), msvcrt.LK_UNLCK, 1)
        else:
            import fcntl
            fcntl.flock(_handle.fileno(), fcntl.LOCK_UN)
    except OSError:
        pass
    try:
        _handle.close()
    except OSError:
        pass
    _handle = None
