"""شاشة الاستيراد: مكان واحد لكل أنواع الاستيراد في البرنامج.

كل نوع ليه شرح سطر واحد والفورم بتاعه، والفورم بيبعت لنفس المسار القديم — فالسلوك
وتقرير كل استيراد زي ما هو، بس من مكان واحد بدل ما يكون الاستيراد متفرق في الشاشات.

استثناء بطلب المستخدم: «فروق المتغيرات» بيفضل الاستيراد جوه شاشته.
"""
from flask import Blueprint, current_app, render_template, url_for

import db
import textnorm

bp = Blueprint("import_center", __name__)

# (المفتاح، الاسم، شرح سطر واحد، المسار، طريقة الإرسال، الحقول)
IMPORT_TYPES = [
    {"key": "employees", "title": "الموظفون",
     "hint": "ملف Excel فيه أعمدة الموظفين — بيعرض معاينة (جديد / موجود / موقوف) قبل الكتابة.",
     "action": "employees.import_view", "enctype": True,
     "fields": [{"name": "file", "label": "ملف الموظفين (xlsx)", "type": "file",
                 "accept": ".xlsx", "required": True}]},
    {"key": "attendance", "title": "الحضور",
     "hint": "سجلات الحضور والانصراف من ملف Excel — معاينة ثم إضافة السليم بس.",
     "action": "imports_ui.page", "link": True,
     "link_args": {"entity": "attendance"},
     "fields": []},
    {"key": "store_moves", "title": "حافز الشهر",
     "hint": "حركات الحافز الشهرية من ملف Excel — معاينة ثم إضافة السليم بس.",
     "action": "imports_ui.page", "link": True,
     "link_args": {"entity": "store_moves"},
     "fields": []},
    {"key": "transactions", "title": "المعاملات (tpl_entry)",
     "hint": "تصدير جدول tpl_entry من الأكسس — بيحفظ رقم السجل (id) كمان عشان صور السجل تتربط بيه.",
     "action": "imports_ui.page", "link": True,
     "link_args": {"entity": "transactions"},
     "fields": []},
    {"key": "decisions", "title": "القرارات (kararat)",
     "hint": "تصدير جدول kararat من الأكسس (وقرارات kararat_add كمان) — المفتاح رقم الصف في الأكسس"
             " (source_id) عشان الصفوف المتشابهة ما تتلخبطش، وأرقام الأداء والقرارات بتتحول أرقام صحيحة.",
     "action": "imports_ui.page", "link": True,
     "link_args": {"entity": "decisions"},
     "fields": []},
    {"key": "archive_images", "title": "صور السجلات (Images)",
     "hint": "تصدير جدول Images — كل صورة بتتربط بالسجل بنفس رقم الأداء + القسم + رقم السجل (id2)."
             " عمود المسار بيتصلّح تلقائيًا لو الأكسس قراه بايت بايت.",
     "action": "imports_ui.page", "link": True,
     "link_args": {"entity": "archive_images"},
     "fields": []},
    {"key": "statement", "title": "البيان اليومي",
     "hint": "ملف البيان اليومي بأعمدته (رقم_اداء، المتغير، التصاريح، المسافة، الاضافي،"
             " دخول/خروج معتمد وبصمة…) — تاريخ الصف من «دخول_معتمد»، وبيتحفظ كدفعة"
             " فيها مراجعة الأخطاء.",
     "action": "statement.import_batch", "enctype": True,
     "fields": [{"name": "file", "label": "ملف البيان (xlsx)", "type": "file",
                 "accept": ".xlsx", "required": True},
                {"name": "title", "label": "عنوان البيان", "type": "text",
                 "placeholder": "بيان نوفمبر"},
                {"name": "period", "label": "الفترة", "type": "text",
                 "placeholder": "2026-11"}]},
    {"key": "sarky", "title": "مستندات السركي وتكليفاتها",
     "hint": "تصدير Access: ملف المستندات وملف التكليفات — المفتاح رقم السركي، والمكرر ما بيتلمسش.",
     "action": "roster.import_access_view", "enctype": True,
     "fields": [{"name": "docs", "label": "ملف المستندات (xlsx/csv)", "type": "file",
                 "accept": ".xlsx,.csv"},
                {"name": "entries", "label": "ملف التكليفات (xlsx/csv)", "type": "file",
                 "accept": ".xlsx,.csv"}]},
    {"key": "aggregate", "title": "الملف التجميعي (النظام الآخر)",
     "hint": "ملف Excel بأعمدة التجميعي (رقم اداء، اعتيادي، عارضة، مرضي، تصاريح… الإجمالي)."
             " بيدخل طرف «الملف التجميعي» في مراجعة المتغيرات الشهرية.",
     "action": "differences.import_from_center", "enctype": True,
     "fields": [{"name": "file", "label": "ملف التجميعي (xlsx)", "type": "file",
                 "accept": ".xlsx", "required": True},
                {"name": "title", "label": "عنوان الملف", "type": "text",
                 "placeholder": "التجميعي — نوفمبر ٢٠٢٦"},
                {"name": "period", "label": "الفترة", "type": "text",
                 "placeholder": "2026-11"}]},
    {"key": "tafreegh", "title": "كشف التفريغي الشهري",
     "hint": "كشف التفريغي (xlsx): لكل موظف خمس سطور — الأكواد، المأموريات، التصاريح،"
             " الاضافي، الدقائق — وأعمدة الأيام ١..٣١. البرنامج بيحوّله لصف لكل موظف"
             " في كل يوم، والدقائق والتصاريح بتدخل مراجعة البيان اليومي.",
     "action": "tafreegh_review.import_view", "enctype": True,
     "fields": [{"name": "file", "label": "ملف الكشف (xlsx)", "type": "file",
                 "accept": ".xlsx", "required": True},
                {"name": "title", "label": "عنوان الملف", "type": "text",
                 "placeholder": "التفريغي — نوفمبر ٢٠٢٦"},
                {"name": "month", "label": "الفترة (الشهر)", "type": "month"}]},
    {"key": "oracle", "title": "قرارات أوراكل",
     "hint": "قرارات أوراكل من xlsx أو csv — المفتاح: رقم الأداء + رقم القرار + تاريخ القرار، فالمكرر ما بيتضافش.",
     "action": "oracle.import_view", "enctype": True,
     "fields": [{"name": "file", "label": "ملف أوراكل (xlsx/csv)", "type": "file",
                 "accept": ".xlsx,.csv", "required": True}]},
]

LEFTOVER = [{"title": "فروق المتغيرات", "endpoint": "differences.index",
             "hint": "استيراده بيفضل جوه شاشته لأنه مرتبط بمراجعة الفروق نفسها."},
            {"title": "تكليفات مستند سركي", "endpoint": "roster.index",
             "hint": "بيتضاف من جوه المستند نفسه في شاشة السركي."}]


def _fmt(value):
    """تاريخ/وقت مقروء: 20/12 9:58م."""
    text = (value or "").strip()
    if not text:
        return ""
    try:
        import datetime
        stamp = datetime.datetime.fromisoformat(text.replace("Z", "")[:19])
    except ValueError:
        return text
    hour = stamp.hour % 12 or 12
    suffix = "ص" if stamp.hour < 12 else "م"
    return "%s %d:%02d%s" % (textnorm.display_date(text[:10]), hour, stamp.minute, suffix)


def _batches(conn):
    """دفعات كل نوع بشكل موحّد: عنوان، فترة، استيراد، اعتماد، ملف."""
    out = {"statement": [], "aggregate": [], "tafreegh": []}
    for row in conn.execute(
            "SELECT id, title, period, source_name, rows_count, created_at, created_by,"
            " approved, approved_by, approved_at FROM daily_batches"
            " ORDER BY id DESC LIMIT 50"):
        out["statement"].append({
            "title": row["title"] or "بيان", "period": row["period"] or "",
            "file": row["source_name"] or "", "rows": row["rows_count"] or 0,
            "imported_at": _fmt(row["created_at"]), "imported_by": row["created_by"] or "",
            "approved": bool(row["approved"]), "approved_by": row["approved_by"] or "",
            "approved_at": _fmt(row["approved_at"]),
            "review_url": url_for("statement.batch", batch_id=row["id"]),
            "approve_url": url_for("statement.approve", batch_id=row["id"]),
            "unapprove_url": url_for("statement.unapprove", batch_id=row["id"])})
    for row in conn.execute(
            "SELECT batch_id, name, period, file_name, rows_count, created_at, imported_by,"
            " approved, approved_by, approved_at FROM new_system_batches"
            " ORDER BY created_at DESC LIMIT 50"):
        out["aggregate"].append({
            "title": row["name"] or ("دفعة " + (row["batch_id"] or "")),
            "period": row["period"] or "", "file": row["file_name"] or "",
            "rows": row["rows_count"] or 0,
            "imported_at": _fmt(row["created_at"]), "imported_by": row["imported_by"] or "",
            "approved": bool(row["approved"]), "approved_by": row["approved_by"] or "",
            "approved_at": _fmt(row["approved_at"]),
            "review_url": url_for("differences.index", batch=row["batch_id"]),
            "approve_url": url_for("differences.approve_batch", batch_id=row["batch_id"]),
            "unapprove_url": url_for("differences.unapprove_batch", batch_id=row["batch_id"])})
    for row in conn.execute(
            "SELECT id, title, work_month, file_name, rows, imported_at, imported_by,"
            " approved, approved_by, approved_at FROM tafreegh_imports"
            " ORDER BY id DESC LIMIT 50"):
        out["tafreegh"].append({
            "title": row["title"] or ("تفريغي " + (row["work_month"] or "")),
            "period": row["work_month"] or "", "file": row["file_name"] or "",
            "rows": row["rows"] or 0,
            "imported_at": _fmt(row["imported_at"]), "imported_by": row["imported_by"] or "",
            "approved": bool(row["approved"]), "approved_by": row["approved_by"] or "",
            "approved_at": _fmt(row["approved_at"]),
            "review_url": url_for("tafreegh_review.index", month=row["work_month"] or ""),
            "approve_url": url_for("tafreegh_review.approve_import", import_id=row["id"]),
            "unapprove_url": url_for("tafreegh_review.unapprove_import", import_id=row["id"])})
    return out


@bp.route("/import")
def index():
    conn = db.connect(current_app.config["DB_PATH"])
    try:
        batches = _batches(conn)
    finally:
        conn.close()
    return render_template("import_center.html", types=IMPORT_TYPES, leftovers=LEFTOVER,
                           batches=batches)
