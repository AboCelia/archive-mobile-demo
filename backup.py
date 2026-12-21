"""النسخ الاحتياطي الخارجي: قاعدة بيانات بتاريخ، ومرفقات متزايدة.

الشكل عند المستخدم:
    E:\\نسخة احتياطية\\بيانات\\archive_2026-12-19_1530.db
    E:\\نسخة احتياطية\\مرفقات\\<نفس ترتيب data/files>

قواعد الأمان:
- نسخة قاعدة البيانات بتتكتب باسم مؤقت ثم يتغيّر اسمها، فانقطاع في النص ما بيسيبش
  ملفًا ناقصًا مكان نسخة سليمة، والنسخ القديمة ما بتتلمسش.
- المرفقات بتتنسخ لو ناقصة أو حجمها مختلف (أو وقت تعديلها أحدث) — والزيادة بس،
  ما فيش حذف ولا استبدال لملف سليم.
- المشي في مجلد المرفقات ما بيتبعش أي لينك برّه الجذر.
"""
import hashlib
import os
import re
import shutil
import sqlite3
import time
from datetime import datetime, timedelta

import db

DB_FOLDER = "بيانات"
FILES_FOLDER = "مرفقات"

# الافتراضي: بارتشن E (زي ما المستخدم طلب) — ويتغيّر من الإعدادات
DEFAULT_DEST = "E:\\نسخة احتياطية"


def default_destination():
    """المسار الافتراضي: E:\\نسخة احتياطية على ويندوز، ومجلد backups جوه البرنامج على غيره."""
    if os.name == "nt":
        return DEFAULT_DEST
    return os.path.join(db.DATA_DIR, "backups")


def destination(conn):
    """مجلد النسخ الاحتياطي المختار في الإعدادات، ولو مفيش نرجع الافتراضي (E)."""
    try:
        value = (db.get_setting(conn, "backup_dest", "") or "").strip()
    except Exception:
        value = ""
    return value or default_destination()


def fallback_folder():
    """مجلد مؤقت جوه البرنامج لما الوجهة (E) مش موجودة — عشان النسخة ما تضيعش."""
    return os.path.join(db.DATA_DIR, "backups", "نسخة-مؤقتة")


def _verify_copy(target, expected_size):
    """يتأكد إن النسخة اتكتبت فعلًا: الحجم زي المصدر، والملف بيفتح كقاعدة بيانات."""
    try:
        size = os.path.getsize(target)
    except OSError as exc:
        return False, "مش قادر أقرأ الملف اللي اتكتب: %s" % exc
    if expected_size and size != expected_size:
        return False, "حجم النسخة (%d) مختلف عن الأصل (%d)" % (size, expected_size)
    try:
        conn = sqlite3.connect(target)
        tables = conn.execute("SELECT COUNT(*) FROM sqlite_master").fetchone()[0]
        conn.close()
    except sqlite3.Error as exc:
        return False, "الملف اللي اتكتب مش قاعدة بيانات سليمة: %s" % exc
    if not tables:
        return False, "النسخة اتكتبت فاضية (مفيش جداول)"
    return True, "النسخة مقروءة وسليمة (%d بايت، %d جدول)" % (size, tables)


def check_destination(path):
    """(سليم؟، رسالة عربية) — بيتأكد إن المجلد موجود أو ينفع يتعمل، وإن الكتابة شغالة."""
    path = (path or "").strip()
    if not path:
        return False, "اختار مجلد النسخ الاحتياطي الأول"
    drive = os.path.splitdrive(path)[0]
    if not drive and re.match(r"^[A-Za-z]:[\\/]", path):
        drive = path[:2]                     # مسار ويندوز على جهاز تاني (اختبار/سكربت)
    if drive and not os.path.exists(drive + os.sep):
        return False, "المشغل %s مش موجود على الجهاز دلوقتي" % drive
    try:
        os.makedirs(path, exist_ok=True)
        probe = os.path.join(path, ".write-test-%d" % int(time.time() * 1000))
        with open(probe, "wb") as handle:
            handle.write(b"ok")
        os.remove(probe)
    except OSError as exc:
        return False, "مش قادر أكتب في المجلد ده: %s" % exc
    return True, "المجلد جاهز للكتابة"


def _unique_name(folder, stem, ext):
    candidate = "%s%s" % (stem, ext)
    counter = 0
    while os.path.exists(os.path.join(folder, candidate)):
        counter += 1
        candidate = "%s-%d%s" % (stem, counter, ext)
    return candidate


def _copy_database(db_path, dest, now, subfolder=DB_FOLDER):
    folder = os.path.join(dest, subfolder)
    os.makedirs(folder, exist_ok=True)
    # كل نسخة ملف لوحدها باسم تاريخها ووقتها: archive_2026-12-19_2130.db
    stem = "archive_%s" % now.strftime("%Y-%m-%d_%H%M")
    name = _unique_name(folder, stem, ".db")
    target = os.path.join(folder, name)
    temp = target + ".tmp"
    shutil.copy2(db_path, temp)
    size = os.path.getsize(temp)
    os.replace(temp, target)          # التغيير دفعة واحدة: ما فيش ملف نص-نص
    return name, target, size


def _walk_files(root):
    """كل الملفات تحت الجذر بدون تتبّع أي لينك برّه."""
    for current, dirs, names in os.walk(root, followlinks=False):
        dirs[:] = [name for name in dirs
                   if not os.path.islink(os.path.join(current, name))]
        for name in names:
            full = os.path.join(current, name)
            if os.path.islink(full):
                continue
            yield full


def _hash(path):
    """بصمة محتوى الملف (MD5) — للمقارنة بالاسم والحجم والبصمة قبل إعادة النسخ."""
    digest = hashlib.md5()
    try:
        with open(path, "rb") as handle:
            for chunk in iter(lambda: handle.read(1024 * 1024), b""):
                digest.update(chunk)
    except OSError:
        return ""
    return digest.hexdigest()


def _same_file(source, target):
    """ملف موجود بالفعل وبنفس المحتوى — ما بيتنسخش تاني (مقارنة بالاسم والحجم والبصمة)."""
    if not os.path.isfile(target):
        return False
    try:
        src = os.stat(source)
        dst = os.stat(target)
    except OSError:
        return False
    if src.st_size != dst.st_size:
        return False
    if int(src.st_mtime) <= int(dst.st_mtime):
        return True                      # نفس الحجم ووقت التعديل — مش اتغيّر
    return _hash(source) == _hash(target)   # نفس الحجم وبصمة مختلفة؟ يتنسخ


def run(db_path, dest, files_root, now=None, db_folder=DB_FOLDER):
    """db_folder: مجلد نسخة القاعدة جوه الوجهة (اليومية أو نسخ العمليات)."""
    """ينفّذ نسخة احتياطية كاملة ويرجع تقريرًا بالعربي والأرقام."""
    started = time.time()
    now = now or datetime.now()
    wanted = (dest or "").strip()
    ok, message = check_destination(wanted)
    fell_back = False
    if not ok:
        # الوجهة (مثلًا E) مش موصولة: بنحفظ نسخة مؤقتة جوه البرنامج بدل ما نفشل بصمت
        fallback = fallback_folder()
        ok_fallback, message_fallback = check_destination(fallback)
        if not ok_fallback:
            return {"ok": False, "message": "%s — والمجلد المؤقت كمان مش متاح: %s"
                                            % (message, message_fallback)}
        dest = fallback
        fell_back = True

    name, target, db_size = _copy_database(db_path, dest, now, db_folder)
    verified, verify_note = _verify_copy(target, os.path.getsize(db_path) if os.path.exists(db_path)
                                         else 0)

    files_dest = os.path.join(dest, FILES_FOLDER)
    os.makedirs(files_dest, exist_ok=True)
    copied = skipped = failed = 0
    copied_bytes = 0
    failures = []
    root = os.path.realpath(files_root)
    if os.path.isdir(root):
        for source in _walk_files(root):
            relative = os.path.relpath(source, root)
            target_file = os.path.join(files_dest, relative)
            try:
                if _same_file(source, target_file):
                    skipped += 1
                    continue
                os.makedirs(os.path.dirname(target_file), exist_ok=True)
                shutil.copy2(source, target_file)
                copied += 1
                copied_bytes += os.path.getsize(target_file)
            except OSError as exc:
                failed += 1
                if len(failures) < 5:
                    failures.append("%s (%s)" % (relative, exc))

    seconds = time.time() - started
    report = {
        "ok": True,
        "message": ("تمت النسخة الاحتياطية — لكن في المكان المؤقت (%s) لأن %s"
                    % (dest, wanted or "المجلد المختار")) if fell_back
                   else "تمت النسخة الاحتياطية",
        "verified": verified, "verify_note": verify_note,
        "fell_back": fell_back, "wanted_dest": wanted,
        "db_name": name, "db_path": target, "db_size": db_size,
        "copied": copied, "skipped": skipped, "failed": failed,
        "copied_bytes": copied_bytes, "seconds": seconds,
        "dest": dest, "files_dest": files_dest, "failures": failures,
        "when": now.strftime("%Y-%m-%d %H:%M"),
    }
    return report


def human_size(size):
    size = float(size or 0)
    if size >= 1024 ** 3:
        return "%.2f جيجا" % (size / 1024 ** 3)
    if size >= 1024 ** 2:
        return "%.1f ميجا" % (size / 1024 ** 2)
    if size >= 1024:
        return "%d كيلو" % round(size / 1024)
    return "%d بايت" % int(size)


def summary_lines(report):
    """سطور قصيرة تُعرض على الشاشة وتتكتب في السجل."""
    if not report.get("ok"):
        return ["النسخة الاحتياطية ما تمتش: %s" % report.get("message", "")]
    lines = [
        "تمت النسخة الاحتياطية: %s" % report["db_name"],
        "المرفقات: اتضاف %d · موجود بالفعل %d · فشل %d"
        % (report["copied"], report["skipped"], report["failed"]),
        "حجم المضافة في هذه النسخة: %s · الزمن %.1f ثانية"
        % (human_size(report["copied_bytes"]), report["seconds"]),
    ]
    if report.get("failures"):
        lines.append("ملفات فشلت: " + "، ".join(report["failures"]))
    lines.append("المسار الكامل: %s · %s" % (report.get("db_path", ""), report.get("when", "")))
    if report.get("verified"):
        lines.append("اتأكدت إن النسخة مكتوبة وسليمة: %s" % report.get("verify_note", ""))
    else:
        lines.append("تحذير: النسخة ما اتأكدتش: %s" % report.get("verify_note", ""))
    if report.get("fell_back"):
        lines.append("المجلد المطلوب (%s) مش موجود دلوقتي — النسخة اتحفظت مؤقتًا في %s. "
                     "وصّل البارتشن واعمل نسخة تانية، أو غيّر المسار من الإعدادات."
                     % (report.get("wanted_dest") or "", report.get("dest", "")))
    return lines


def log_line(report):
    if not report.get("ok"):
        return "%s — فشل: %s" % (datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                                 report.get("message", ""))
    return ("%s — %s · مضاف %d · موجود %d · فشل %d · %s · %.1f ث"
            % (datetime.now().strftime("%Y-%m-%d %H:%M:%S"), report["db_name"],
               report["copied"], report["skipped"], report["failed"],
               human_size(report["copied_bytes"]), report["seconds"]))


def append_log(log_path, report):
    try:
        os.makedirs(os.path.dirname(log_path), exist_ok=True)
        with open(log_path, "a", encoding="utf-8") as handle:
            handle.write(log_line(report) + "\n")
    except OSError:
        pass


# ===== النسخة التلقائية: يومية في وقت محدد + قبل كل عملية خطيرة =====
# الإعدادات كلها في جدول settings فالمستخدم يغيّرها من الشاشة من غير كود:
#   backup_auto = 1/0 (مفتاح تشغيل/إيقاف) · backup_time = HH:MM · backup_keep = عدد النسخ
#   backup_last_at = آخر نسخة ناجحة · backup_last_name = اسم ملفها · backup_warn = تحذير
DEFAULT_TIME = "15:00"
DEFAULT_KEEP = 5
# قرار المستخدم (٢١/١٢): مفيش مسح تلقائي لأي نسخة. البرنامج بيحفظ وخلاص،
# والمستخدم هو اللي بيمسح القديم بإيده من مجلد النسخ.
ACTIONS_FOLDER = "بيانات-العمليات"


def _int(value, default):
    try:
        return max(int(str(value).strip()), 1)
    except (TypeError, ValueError):
        return default


def policy(conn):
    """سياسة النسخ المختارة: مفعّلة؟ الساعة كام؟ كام نسخة تتحفظ؟"""
    from db import get_setting
    enabled = (get_setting(conn, "backup_auto", "1") or "1").strip() != "0"
    when = (get_setting(conn, "backup_time", DEFAULT_TIME) or DEFAULT_TIME).strip()
    if not re.fullmatch(r"\d{1,2}:\d{2}", when):
        when = DEFAULT_TIME
    hour, minute = [int(part) for part in when.split(":")]
    hour, minute = min(hour, 23), min(minute, 59)
    return {"enabled": enabled, "time": "%02d:%02d" % (hour, minute),
            "hour": hour, "minute": minute}


def _last_run(conn):
    from db import get_setting
    raw = (get_setting(conn, "backup_last_at", "") or "").strip()
    for pattern in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M"):
        try:
            return datetime.strptime(raw, pattern)
        except ValueError:
            continue
    return None


def latest_due(now, settings):
    """آخر ميعاد كان المفروض تتعمل فيه النسخة (النهارده أو أمس لو لسه ما جاش)."""
    moment = now.replace(hour=settings["hour"], minute=settings["minute"],
                         second=0, microsecond=0)
    if moment > now:
        moment = moment - timedelta(days=1)
    return moment


def is_due(conn, now=None):
    """مستحقة؟ (يومية) — لو الجهاز كان مقفول وقت الميعاد تبقى مستحقة أول ما البرنامج يفتح."""
    now = now or datetime.now()
    settings = policy(conn)
    if not settings["enabled"]:
        return False, settings
    last = _last_run(conn)
    return (last is None or last < latest_due(now, settings)), settings


def _record(conn, kind, report, now):
    """يسجّل نتيجة النسخة. ميعاد اليومية بيتحرّك لنسخة اليومية بس —
    نسخة «قبل الحذف» ما تلغيش اليومية."""
    from db import set_setting
    moment = (now or datetime.now()).strftime("%Y-%m-%d %H:%M:%S")
    set_setting(conn, "backup_last_kind", kind)
    if kind != "daily":
        set_setting(conn, "backup_last_action_at", moment)
    if report.get("ok"):
        if kind == "daily":
            set_setting(conn, "backup_last_at", moment)
            set_setting(conn, "backup_last_name", report.get("db_name") or "")
        set_setting(conn, "backup_warn",
                    "ناقص: %s" % report.get("message") if report.get("fell_back") else "")
    else:
        set_setting(conn, "backup_warn", report.get("message") or "النسخة ما تمتش")


def list_backups(dest, subfolder=DB_FOLDER):
    """نسخ القاعدة الموجودة في مجلد جوه الوجهة — للعرض بس (مفيش أي مسح من البرنامج).

    بيرجع [{"name", "size", "when"}] الأحدث الأول.
    """
    folder = os.path.join(dest or "", subfolder)
    if not os.path.isdir(folder):
        return []
    out = []
    for name in sorted(os.listdir(folder), reverse=True):
        if not re.fullmatch(r"archive_[\d\-_]+(-\d+)?\.db", name):
            continue
        path = os.path.join(folder, name)
        try:
            stat = os.stat(path)
        except OSError:
            continue
        out.append({"name": name, "size": stat.st_size,
                    "when": datetime.fromtimestamp(stat.st_mtime).strftime("%d-%m-%Y %H:%M")})
    return out


# ---------------------------------------------------------------------------
# النسخة الخارجية: نسخة من ملف النسخة اليومية على جهاز تاني في نفس الشبكة
# (مسار UNC زي \\PC-NAME\Share أو حرف مشغل متوصل). فاضي = الميزة مقفولة.
# القاعدة: البرنامج ما بيمسحش أي حاجة في الفولدر ده — المستخدم هو اللي بيمسح.
# ---------------------------------------------------------------------------
OFFSITE_SETTING = "offsite_dest"


def offsite_dest(conn):
    try:
        return (db.get_setting(conn, OFFSITE_SETTING, "") or "").strip()
    except Exception:                              # noqa: BLE001
        return ""


def _offsite_get(conn, key):
    try:
        return (db.get_setting(conn, key, "") or "").strip()
    except Exception:                              # noqa: BLE001
        return ""


def offsite_state(conn):
    """حالة النسخة الخارجية للعرض في الإعدادات بس."""
    return {"dest": offsite_dest(conn),
            "last_at": _offsite_get(conn, "offsite_last_at"),
            "last_name": _offsite_get(conn, "offsite_last_name"),
            "pending_at": _offsite_get(conn, "offsite_pending_at"),
            "pending_name": _offsite_get(conn, "offsite_pending_name"),
            "pending_path": _offsite_get(conn, "offsite_pending_path"),
            "error": _offsite_get(conn, "offsite_error")}


def test_offsite(path):
    """تجربة كتابة في الفولدر الخارجي — بترجع نص الخطأ الحقيقي زي ما هو."""
    path = (path or "").strip()
    if not path:
        return False, "مفيش فولدر خارجي محدد — النسخة الخارجية مقفولة"
    folder = os.path.join(path, DB_FOLDER)
    try:
        os.makedirs(folder, exist_ok=True)
    except OSError as exc:
        return False, "مش قادر أوصل للفولدر: %s" % exc
    probe = os.path.join(folder, "تجربة-كتابة.txt")
    try:
        with open(probe, "w", encoding="utf-8") as handle:
            handle.write("test")
        os.remove(probe)
    except OSError as exc:
        return False, "الفولدر موجود بس الكتابة فشلت: %s" % exc
    return True, "الكتابة في الفولدر الخارجي شغالة"


def _offsite_set(conn, key, value):
    db.set_setting(conn, key, value or "")


def copy_offsite(conn, source_path, name=None, now=None):
    """ينسخ ملف النسخة للفولدر الخارجي. لو الفولدر مش موصول: يتسجل كطلب معلّق.

    ما بيرجعش استثناء أبدًا: النسخة المحلية ما تفشلش بسبب الشبكة.
    """
    now = now or datetime.now()
    dest = offsite_dest(conn)
    if not dest:
        return {"ok": True, "skipped": True, "message": "مفيش فولدر خارجي — النسخة الخارجية مقفولة"}
    name = name or os.path.basename(source_path)
    folder = os.path.join(dest, DB_FOLDER)
    target = os.path.join(folder, name)
    try:
        os.makedirs(folder, exist_ok=True)
        same = (os.path.exists(target)
                and os.path.getsize(target) == os.path.getsize(source_path))
        if not same:
            shutil.copy2(source_path, target)     # ما بيمسحش أي ملف تاني في الفولدر
    except OSError as exc:
        _offsite_set(conn, "offsite_pending_at", now.strftime("%Y-%m-%d %H:%M"))
        _offsite_set(conn, "offsite_pending_name", name)
        _offsite_set(conn, "offsite_pending_path", source_path)
        _offsite_set(conn, "offsite_error", "%s" % exc)
        conn.commit()
        return {"ok": False, "pending": True, "message": str(exc), "name": name}
    _offsite_set(conn, "offsite_last_at", now.strftime("%Y-%m-%d %H:%M"))
    _offsite_set(conn, "offsite_last_name", name)
    for key in ("offsite_pending_at", "offsite_pending_name", "offsite_pending_path",
                "offsite_error"):
        _offsite_set(conn, key, "")
    conn.commit()
    return {"ok": True, "name": name, "target": target, "message": "اتنسخت على الجهاز التاني"}


def retry_offsite(conn, now=None):
    """محاولة تانية للنسخة المعلّقة (بتتنادى من خيط خلفي ومن فتح البرنامج)."""
    state = offsite_state(conn)
    if not state["dest"] or not state["pending_path"]:
        return {"ok": True, "skipped": True}
    if not os.path.exists(state["pending_path"]):
        _offsite_set(conn, "offsite_pending_at", "")
        _offsite_set(conn, "offsite_pending_name", "")
        _offsite_set(conn, "offsite_pending_path", "")
        _offsite_set(conn, "offsite_error", "ملف النسخة المعلّقة مش موجود على الجهاز")
        conn.commit()
        return {"ok": False, "message": "ملف النسخة المعلّقة مش موجود على الجهاز"}
    return copy_offsite(conn, state["pending_path"], state["pending_name"], now)


def run_auto(conn, db_path, files_root, now=None, kind="daily"):
    """نسخة تلقائية — في مجلدها حسب نوعها، ومن غير أي مسح.

    - اليومية بتروح <الوجهة>/بيانات.
    - نسخ ما قبل العمليات بتروح <الوجهة>/بيانات-العمليات (عشان تبقى لوحدها وتسهل
      على المستخدم يمسحها بإيده من غير ما يلمس نقاط الاسترجاع اليومية).
    - لو الوجهة مش موصولة: مفيش تحويل لمجلد مؤقت جوه data — تحذير واضح بس.
    """
    now = now or datetime.now()
    dest = destination(conn)
    folder = DB_FOLDER if kind == "daily" else ACTIONS_FOLDER
    report = run(db_path, dest, files_root, now, folder)
    if report.get("fell_back"):
        report = dict(report)
        report["ok"] = False
        report["message"] = ("مجلد النسخة (%s) مش متاح — النسخة المؤقتة اللي اتحفظت جوه "
                             "data اتمسحت، وما زودناش مساحة على البرنامج"
                             % (dest or "المختار"))
        try:
            if os.path.exists(report.get("db_path") or ""):
                os.remove(report["db_path"])
            os.rmdir(fallback_folder())
            os.rmdir(os.path.dirname(fallback_folder()))
        except OSError:
            pass
    _record(conn, kind, report, now)
    conn.commit()
    report["folder"] = folder
    # النسخة الخارجية بعد ما المحلية خلصت — فشلها ما بيفشلش المحلية أبدًا
    if report.get("ok") and report.get("db_path"):
        try:
            report["offsite"] = copy_offsite(conn, report["db_path"], report.get("db_name"), now)
        except Exception as exc:                   # noqa: BLE001
            report["offsite"] = {"ok": False, "message": str(exc)}
    return report


def before_action(conn, db_path, files_root, action, now=None):
    """نسخة قبل عملية خطيرة (استيراد/حذف/اعتماد) — لو المفتاح مفعّل."""
    settings = policy(conn)
    if not settings["enabled"]:
        return None
    return run_auto(conn, db_path, files_root, now, kind=action)


def status(conn, now=None):
    """سطور الشاشة: آخر نسخة، النسخة الجاية، والتحذير لو فيه."""
    now = now or datetime.now()
    settings = policy(conn)
    last = _last_run(conn)
    from db import get_setting
    warn = (get_setting(conn, "backup_warn", "") or "").strip()
    if not settings["enabled"]:
        return {"enabled": False, "settings": settings, "last": last, "warn": warn,
                "last_text": "النسخة التلقائية مقفولة",
                "next_text": "مفيش نسخة تلقائية — النسخة اليدوية شغالة زي ما هي"}
    next_moment = latest_due(now, settings)
    if last is None or last < next_moment:
        next_moment = now                 # فائتة: هتتعمل أول ما البرنامج يفتح
    elif next_moment <= now:
        next_moment = next_moment + timedelta(days=1)
    return {"enabled": True, "settings": settings, "last": last, "warn": warn,
            "last_text": last.strftime("%d-%m-%Y %H:%M") if last else "مفيش نسخة بعد",
            "next_text": next_moment.strftime("%d-%m-%Y %H:%M"),
            "next_is_now": last is None or last < latest_due(now, settings)}
