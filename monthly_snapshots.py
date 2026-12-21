"""حفظ الشهر بعد المراجعة: لقطة (snapshot) بتتخزن مرة واحدة ومبتتغيّرش بعد كده.

اللقطة بتحتوي على كل اللي اتراجع في الشهر وقت الحفظ:
- ملخص الشهر المحسوب من البيان اليومي (لو اتدفع بيان للشهر).
- كل أكواد التفريغي المخزّنة للشهر (اليوم والكود والمنطقة ومصدرها).
- إجماليات جاهزة للعرض.

التخزين: صف واحد في `monthly_snapshots` لكل حفظ، والحمولة كلها JSON في عمود
`payload` — يعني أي تغيير بعد كده في بيانات الموظفين أو الأكواد أو البيان
مبيغيّرش اللي اتخزن، وده الفرق بين اللقطة والشاشة الحية.
"""
import json

import db


def ensure_table(conn):
    conn.execute(
        "CREATE TABLE IF NOT EXISTS monthly_snapshots("
        " id INTEGER PRIMARY KEY AUTOINCREMENT,"
        " work_month TEXT NOT NULL,"
        " version INTEGER NOT NULL DEFAULT 1,"
        " title TEXT,"
        " batch_id TEXT,"
        " employees INTEGER DEFAULT 0,"
        " code_days INTEGER DEFAULT 0,"
        " saved_at TEXT, saved_by TEXT,"
        " payload TEXT NOT NULL)")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_snapshot_month"
                 " ON monthly_snapshots(work_month, version)")


def build_payload(conn, month, batch_id=None):
    """يجهّز حمولة اللقطة من الحالة الحالية."""
    summary = []
    if batch_id:
        from views_monthly import compute_summary
        summary = [dict(row) for row in compute_summary(conn, batch_id)]
    codes = [dict(row) for row in conn.execute(
        "SELECT employee_code, employee_name, region, region_source, work_date, day, code,"
        " corrected FROM tafreegh_codes WHERE work_month=? ORDER BY employee_code, day",
        (month,))]
    unknown = [row for row in codes if "?" in (row.get("code") or "")]
    payload = {
        "month": month,
        "batch_id": batch_id or "",
        "saved_at": db.now(),
        "summary": summary,
        "codes": codes,
        "totals": {
            "summary_rows": len(summary),
            "employees_with_codes": len({row["employee_code"] for row in codes}),
            "code_days": len(codes),
            "unknown_codes": len(unknown),
            "unknown_employees": len({row["employee_code"] for row in unknown}),
        },
    }
    return payload


def save(conn, month, batch_id=None, title="", saved_by=""):
    """يحفظ لقطة جديدة للشهر ويرجّع رقمها. كل حفظ إصدار جديد، مش تعديل على القديم."""
    ensure_table(conn)
    payload = build_payload(conn, month, batch_id)
    version = (conn.execute("SELECT COALESCE(MAX(version),0)+1 v FROM monthly_snapshots"
                            " WHERE work_month=?", (month,)).fetchone()["v"])
    payload["version"] = version
    totals = payload["totals"]
    cur = conn.execute(
        "INSERT INTO monthly_snapshots(work_month, version, title, batch_id, employees,"
        " code_days, saved_at, saved_by, payload) VALUES(?,?,?,?,?,?,?,?,?)",
        (month, version, title or ("شهر %s" % month), batch_id or "",
         totals["employees_with_codes"], totals["code_days"], db.now(), saved_by,
         json.dumps(payload, ensure_ascii=False)))
    return cur.lastrowid, version, payload


def saved_for(conn, month):
    """آخر لقطة محفوظة للشهر (أو None) — بتظهر في شاشة المراجعة نفسها."""
    ensure_table(conn)
    row = conn.execute("SELECT id, version, saved_at, saved_by, employees, code_days"
                       " FROM monthly_snapshots WHERE work_month=?"
                       " ORDER BY version DESC LIMIT 1", (month,)).fetchone()
    return dict(row) if row else None


def list_months(conn):
    ensure_table(conn)
    return [dict(row) for row in conn.execute(
        "SELECT id, work_month, version, title, batch_id, employees, code_days, saved_at,"
        " saved_by FROM monthly_snapshots ORDER BY work_month DESC, version DESC")]


def get(conn, snapshot_id):
    ensure_table(conn)
    row = conn.execute("SELECT * FROM monthly_snapshots WHERE id=?", (snapshot_id,)).fetchone()
    if row is None:
        return None
    item = dict(row)
    item["payload"] = json.loads(item["payload"])
    return item
