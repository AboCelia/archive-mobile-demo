"""تنبيهات المواعيد على ويندوز — من غير أي تثبيت جديد.

الفكرة: PowerShell هو اللي بيعرض التنبيه (توست ويندوز 10/11 عن طريق WinRT)، ولو
التوست فشل بيجرّب بالونة شريط المهام (NotifyIcon) اللي موجودة في ويندوز نفسه.
لو الاتنين فشلوا (أو إحنا مش على ويندوز أصلًا)، العنصر بيتحفظ في «صندوق التنبيهات»
جوه البرنامج وبيبان كشريط في أعلى الصفحة — يعني ما فيش فشل صامت.

قواعد التنبيه (طلب المستخدم):
- اللي بيتبعت: المواعيد اللي فاتت أو قربت (نفس شرط شاشة المواعيد)، والرد لسه ناقص.
- عنصر واحد = تنبيه واحد في اليوم بالكتير (notification_log مفتاحه item_key + اليوم).
- اللي اترد عليه ما بيتنبعتش تاني لأنه أصلًا مش داخل في الشرط.
- الضغط على التنبيه أو فتح البرنامج بيوصل لشاشة المواعيد المتأخرة.
"""
import json
import os
import platform
import subprocess
import tempfile
from datetime import date, datetime, timedelta

import db

SETTING_ENABLED = "notify_enabled"          # 1 = مفعّل، 0 = مقفول
SETTING_MODE = "notify_mode"                # toast = تنبيه فوري، summary = ملخص عند الفتح
SETTING_WINDOW = "notify_window_days"       # كام يوم قبل الموعد يعتبر «قريب»
SETTING_INTERVAL = "notify_interval_minutes"

DEFAULT_WINDOW = 3
DEFAULT_INTERVAL = 30
DEFAULT_LOOKBACK = 90

PENDING_ANSWERS = ("", "لم يتم الرد")
OVERDUE_URL = "/transactions/?due=overdue"
SOON_URL = "/transactions/?due=soon"

TOAST_TITLE = "مواعيد محتاجة إجراء"


def enabled(conn):
    """مفعّلة افتراضيًا (طلب المستخدم ٢١/١٢): يشتغل من غير ما يدوّر على المفتاح."""
    return (db.get_setting(conn, SETTING_ENABLED, "1") or "1").strip() != "0"


def mode(conn):
    value = (db.get_setting(conn, SETTING_MODE, "toast") or "toast").strip()
    return value if value in ("toast", "summary") else "toast"


def _int_setting(conn, key, default, low, high):
    try:
        value = int(db.get_setting(conn, key, str(default)) or default)
    except (TypeError, ValueError):
        return default
    return value if low <= value <= high else default


def window_days(conn):
    return _int_setting(conn, SETTING_WINDOW, DEFAULT_WINDOW, 1, 365)


def interval_minutes(conn):
    return _int_setting(conn, SETTING_INTERVAL, DEFAULT_INTERVAL, 5, 1440)


# ---------------------------------------------------------------------------
# اختيار العناصر
# ---------------------------------------------------------------------------


def _day(value):
    try:
        return date.fromisoformat(str(value)[:10])
    except (TypeError, ValueError):
        return None


def collect(conn, today=None, window=None, lookback=DEFAULT_LOOKBACK):
    """العناصر اللي تستاهل تنبيه النهارده، الأهم (اللي فات) الأول."""
    today = today or date.fromisoformat(db.today_cairo())
    window = window_days(conn) if window is None else int(window)
    newest = today + timedelta(days=window)
    oldest = today - timedelta(days=lookback)
    placeholders = {str(row["code"] or "").strip()
                    for row in conn.execute("SELECT code FROM employees"
                                            " WHERE COALESCE(is_placeholder,0)=1")}
    items = []
    for row in conn.execute(
            "SELECT id, code, name, subject, department, end_date, answer"
            " FROM transactions WHERE end_date IS NOT NULL AND TRIM(end_date)<>''"
            " AND COALESCE(converted_to_decision,0)=0"):
        when = _day(row["end_date"])
        if when is None or when > newest or when < oldest:
            continue
        if str(row["code"] or "").strip() in placeholders:
            continue
        if (row["answer"] or "").strip() not in PENDING_ANSWERS:
            continue                      # اترد عليه: ما بيتنبعتش تاني
        items.append({"key": "transaction:%s" % row["id"], "kind": "معاملة",
                      "title": (row["name"] or row["code"] or "").strip() or "معاملة",
                      "subject": (row["subject"] or "").strip(),
                      "department": (row["department"] or "").strip(),
                      "date": when, "days": (when - today).days,
                      "url": OVERDUE_URL if when < today else SOON_URL})
    for row in conn.execute(
            "SELECT id, employee_code, employee_name, decision_type, to_date, answer"
            " FROM decisions WHERE COALESCE(canceled,0)=0"
            " AND to_date IS NOT NULL AND TRIM(to_date)<>''"):
        when = _day(row["to_date"])
        if when is None or when > newest or when < oldest:
            continue
        if str(row["employee_code"] or "").strip() in placeholders:
            continue
        if (row["answer"] or "").strip() not in PENDING_ANSWERS:
            continue
        items.append({"key": "decision:%s" % row["id"], "kind": "قرار",
                      "title": (row["employee_name"] or row["employee_code"] or "").strip()
                      or "قرار",
                      "subject": (row["decision_type"] or "").strip(),
                      "department": "",
                      "date": when, "days": (when - today).days,
                      "url": OVERDUE_URL if when < today else SOON_URL})
    items.sort(key=lambda item: (item["days"] >= 0, item["date"], item["key"]))
    return items


def line_for(item):
    """سطر واحد للعنصر زي ما بيظهر في التنبيه."""
    when = item["date"].strftime("%d/%m/%Y")
    if item["days"] < 0:
        timing = "فات من %d يوم" % abs(item["days"])
    elif item["days"] == 0:
        timing = "النهارده"
    else:
        timing = "بعد %d يوم" % item["days"]
    parts = [item["kind"], item["title"]]
    if item["subject"]:
        parts.append(item["subject"])
    return "%s · %s · %s" % (" — ".join(parts), when, timing)


def fresh(conn, items, today=None):
    """يشيل اللي اتبعت النهارده بالفعل (تنبيه واحد لكل عنصر في اليوم)."""
    today = (today or date.fromisoformat(db.today_cairo())).isoformat()
    if not items:
        return []
    sent = {row["item_key"] for row in conn.execute(
        "SELECT item_key FROM notification_log WHERE day=?", (today,))}
    return [item for item in items if item["key"] not in sent]


def mark_sent(conn, items, channel, today=None):
    today = (today or date.fromisoformat(db.today_cairo())).isoformat()
    for item in items:
        conn.execute("INSERT OR IGNORE INTO notification_log(item_key, day, channel, title,"
                     " created_at) VALUES(?,?,?,?,?)",
                     (item["key"], today, channel, line_for(item), db.now()))
    conn.commit()


# ---------------------------------------------------------------------------
# العرض على ويندوز
# ---------------------------------------------------------------------------


def build_payload(items, app_url=""):
    """حمولة التنبيه: عنوان + سطور + رابط الفتح."""
    lines = [line_for(item) for item in items[:4]]
    if len(items) > 4:
        lines.append("و%d عنصر تاني" % (len(items) - 4))
    body = "\n".join(lines)
    url = ""
    if items:
        overdue = [item for item in items if item["days"] < 0]
        target = (overdue or items)[0]["url"]
        url = (app_url.rstrip("/") + target) if app_url else target
    return {"title": TOAST_TITLE, "body": body, "url": url,
            "count": len(items), "overdue": sum(1 for item in items if item["days"] < 0)}


# سكربت PowerShell: توست WinRT، ولو فشل بالونة شريط المهام. البيانات بتتقرا من ملف
# JSON (مش من سطر أوامر) عشان أي نص عربي أو علامة اقتباس ما تكسرش السكربت.
POWERSHELL_SCRIPT = r"""param([string]$Payload, [string]$Result)
$ErrorActionPreference = 'Stop'
function Save($ok, $msg) {
  @{ ok = $ok; message = $msg } | ConvertTo-Json -Compress |
    Set-Content -Path $Result -Encoding UTF8
}
$data = $null
try {
  $data = Get-Content -Raw -Encoding UTF8 -Path $Payload | ConvertFrom-Json
} catch {
  Save $false ("payload: " + $_.Exception.Message); exit 0
}
try {
  [Windows.UI.Notifications.ToastNotificationManager, Windows.UI.Notifications, ContentType = WindowsRuntime] > $null
  $template = [Windows.UI.Notifications.ToastNotificationManager]::GetTemplateContent([Windows.UI.Notifications.ToastTemplateType]::ToastText02)
  $texts = $template.GetElementsByTagName('text')
  $texts.Item(0).AppendChild($template.CreateTextNode([string]$data.title)) > $null
  $texts.Item(1).AppendChild($template.CreateTextNode([string]$data.body)) > $null
  $toast = New-Object Windows.UI.Notifications.ToastNotification $template
  if ($data.url) { $toast.Launch = [string]$data.url }
  $appId = '{1AC14E77-02E7-4E5D-B744-2EB1AE5198B7}\WindowsPowerShell\v1.0\powershell.exe'
  [Windows.UI.Notifications.ToastNotificationManager]::CreateToastNotifier($appId).Show($toast)
  Save $true 'toast'
  exit 0
} catch {
  $firstError = $_.Exception.Message
}
try {
  Add-Type -AssemblyName System.Windows.Forms
  Add-Type -AssemblyName System.Drawing
  $icon = New-Object System.Windows.Forms.NotifyIcon
  $icon.Icon = [System.Drawing.SystemIcons]::Information
  $icon.BalloonTipTitle = [string]$data.title
  $icon.BalloonTipText = [string]$data.body
  $icon.Visible = $true
  $icon.ShowBalloonTip(10000)
  Start-Sleep -Seconds 8
  $icon.Dispose()
  Save $true ('balloon (toast failed: ' + $firstError + ')')
} catch {
  Save $false ('toast: ' + $firstError + ' | balloon: ' + $_.Exception.Message)
}
"""


def is_windows():
    return os.name == "nt" or platform.system().lower().startswith("win")


def send_toast(payload, runner=None, workdir=None):
    """يعرض التوست على ويندوز. بيرجع (تم؟، الرسالة، طريقة العرض)."""
    if not is_windows() and runner is None:
        return False, "مش ويندوز — مفيش تنبيه نظام", ""
    workdir = workdir or tempfile.mkdtemp(prefix="archive-notify-")
    payload_path = os.path.join(workdir, "payload.json")
    result_path = os.path.join(workdir, "result.json")
    script_path = os.path.join(workdir, "notify.ps1")
    with open(payload_path, "w", encoding="utf-8") as handle:
        json.dump(payload, handle, ensure_ascii=False)
    with open(script_path, "w", encoding="utf-8") as handle:
        handle.write(POWERSHELL_SCRIPT)
    command = ["powershell", "-NoProfile", "-NonInteractive",
               "-ExecutionPolicy", "Bypass", "-File", script_path, payload_path, result_path]
    run = runner or (lambda cmd: subprocess.run(cmd, capture_output=True, timeout=60))
    try:
        run(command)
    except Exception as exc:                      # noqa: BLE001 — أي فشل يتحول لرسالة
        return False, "PowerShell ما اشتغلش: %s" % exc, ""
    try:
        with open(result_path, encoding="utf-8") as handle:
            result = json.load(handle)
    except Exception:                             # noqa: BLE001
        return False, "مفيش نتيجة من PowerShell", ""
    return bool(result.get("ok")), result.get("message") or "", result.get("message") or ""


# ---------------------------------------------------------------------------
# الصندوق داخل البرنامج (البديل) والتشغيل
# ---------------------------------------------------------------------------


def put_in_inbox(conn, items):
    for item in items:
        conn.execute("INSERT INTO notification_inbox(item_key, kind, title, body, url,"
                     " created_at, seen) VALUES(?,?,?,?,?,?,0)",
                     (item["key"], item["kind"], TOAST_TITLE, line_for(item), item["url"],
                      db.now()))
    conn.commit()


def inbox_items(conn, limit=20):
    return [dict(row) for row in conn.execute(
        "SELECT * FROM notification_inbox WHERE seen=0 ORDER BY id DESC LIMIT ?", (limit,))]


def dismiss_inbox(conn):
    conn.execute("UPDATE notification_inbox SET seen=1 WHERE seen=0")
    conn.commit()


def run(conn, app_url="", today=None, runner=None, force=False, channel=None):
    """دورة تنبيه واحدة: اختيار → فلترة المكرر → عرض → تسجيل → بديل لو فشل."""
    if not force and not enabled(conn):
        return {"sent": 0, "skipped": "مقفول من الإعدادات", "channel": ""}
    items = fresh(conn, collect(conn, today=today), today=today)
    if not items:
        return {"sent": 0, "skipped": "مفيش جديد النهارده", "channel": ""}
    payload = build_payload(items, app_url=app_url)
    ok, message, channel = send_toast(payload, runner=runner)
    if not ok:
        put_in_inbox(conn, items)                 # ما فيش فشل صامت: بيظهر جوه البرنامج
        channel = "inbox"
    mark_sent(conn, items, channel or "toast", today=today)
    return {"sent": len(items), "channel": channel, "message": message,
            "overdue": payload["overdue"], "title": payload["title"]}


def launch_summary(conn, app_url=""):
    """ملخص عند فتح البرنامج (الوضع التاني): بيتحسب ويتحفظ في الصندوق للمرة الواحدة."""
    items = fresh(conn, collect(conn), today=None)
    if not items:
        return {"count": 0, "items": []}
    put_in_inbox(conn, items)
    mark_sent(conn, items, "summary")
    return {"count": len(items), "items": items, "payload": build_payload(items, app_url)}
