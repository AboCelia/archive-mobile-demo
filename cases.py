"""الحالات: عائلات الحالات كما هي معرَّفة في استعلامات Access الأصلية.

كل «حالة» في الملف الأصلي ليست جدولًا مستقلًا، بل صف في `tpl_entry` يُميَّز بعمود
`elqessm` (نوع الحالة، ويقابله في التطبيق العمود `department` في جدول المعاملات)
وعمود `answer` (الرد/النتيجة). لكل عائلة ثلاثة استعلامات:
`_main` (المتابعة خلال مدة تنبيه)، `_tam` (تم الرد)، `_NOtam` (لم يتم الرد).

التعريفات أدناه منقولة حرفيًا من نصوص الاستعلامات (docs/cases.md فيه نص كل شرط).
حيث تختلف صيغة `_main` عن صيغة `_tam/_NOtam` في الملف الأصلي، يُسجَّل التعارض
في `conflict_note` ويُعرض في الشاشة، ولا يُحسم من عندنا.
"""
from datetime import date, timedelta

CASE_FAMILIES = [
    {
        "key": "marady", "label": "مرضي",
        "main_mode": "equals", "main_pattern": "مرضى",
        "status_mode": "equals", "status_pattern": "مرضى",
        "alert_days": 3, "pending_answer": "لم يتم الرد", "done_answer": "تم الرد",
        "end_date_rule": "minus_one",
        "conflict_note": "",
        "main_query": "qur_marady_main", "tam_query": "qur_marady_tam",
        "notam_query": "qur_marady_NOtam", "sort_order": 10,
    },
    {
        "key": "corona", "label": "كورونا",
        "main_mode": "equals", "main_pattern": "كورونا",
        "status_mode": "equals", "status_pattern": "كورونا",
        "alert_days": 3, "pending_answer": "لم يتم الرد", "done_answer": "تم الرد",
        "end_date_rule": "plain",
        "conflict_note": ("استعلام المتابعة في الملف الأصلي يحسب تاريخ الانتهاء "
                          "DateAdd(...) بدون -1، وباقي الاستعلامات بـ -1."),
        "main_query": "qur_corona_main", "tam_query": "qur_corona_tam",
        "notam_query": "qur_corona_NOtam", "sort_order": 20,
    },
    {
        "key": "taklif", "label": "تكليف",
        "main_mode": "contains", "main_pattern": "تكليف",
        "status_mode": "equals", "status_pattern": "تكليف",
        "alert_days": 30, "pending_answer": "لم يتم الرد", "done_answer": "تم الرد",
        "end_date_rule": "minus_one",
        "conflict_note": ("المتابعة في الملف الأصلي تشمل كل ما يحتوي «تكليف» "
                          "(تكليف، تجديد تكليف، انتهاء تكليف، تقيد بالتكليف) مع حالات "
                          "تنفيذ/لم يتم الرد/تم الرد، بينما شاشتا تم الرد ولم يتم الرد "
                          "تستخدمان «تكليف» بالتساوي فقط. لذلك قد يظهر صف في المتابعة "
                          "ولا يظهر في تابعه."),
        "main_query": "qur_taklif_main", "tam_query": "qur_taklif_tam",
        "notam_query": "qur_taklif_NOtam", "sort_order": 30,
    },
    {
        "key": "commision", "label": "قوميسيون",
        "main_mode": "equals", "main_pattern": "قوميسيون",
        "status_mode": "equals", "status_pattern": "قوميسيون",
        "alert_days": 30, "pending_answer": "لم يتم الرد", "done_answer": "تم الرد",
        "end_date_rule": "minus_one", "conflict_note": "",
        "main_query": "qur_commision_main", "tam_query": "qur_commision_tam",
        "notam_query": "qur_commision_NOtam", "sort_order": 40,
    },
    {
        "key": "nesfwate", "label": "نصف وقت",
        "main_mode": "equals", "main_pattern": "نصف وقت",
        "status_mode": "equals", "status_pattern": "نصف وقت",
        "alert_days": 30, "pending_answer": "لم يتم الرد", "done_answer": "تم الرد",
        "end_date_rule": "minus_one", "conflict_note": "",
        "main_query": "qur_nesfwate_main", "tam_query": "qur_nesfwate_tam",
        "notam_query": "qur_nesfwate_NOtam", "sort_order": 50,
    },
    {
        "key": "sa3akhasa", "label": "ساعة خاصة",
        "main_mode": "contains", "main_pattern": "ساع",
        "status_mode": "equals", "status_pattern": "ساعه خاصه",
        "alert_days": 30, "pending_answer": "لم يتم الرد", "done_answer": "تم الرد",
        "end_date_rule": "minus_one",
        "conflict_note": ("المتابعة في الملف الأصلي تشمل كل ما يحتوي «ساع» (ساعة خاصة "
                          "وساعة رضاعة وغيرهما)، بينما شاشتا تم الرد ولم يتم الرد "
                          "تستخدمان «ساعه خاصه» بالتساوي فقط. ساعة الرضاعة لها عائلة "
                          "منفصلة أيضًا، فقد تظهر في الاثنتين."),
        "main_query": "qur_sa3akhasa_main", "tam_query": "qur_sa3akhasa_tam",
        "notam_query": "qur_sa3akhasa_NOtam", "sort_order": 60,
    },
    {
        "key": "sa3areda3a", "label": "ساعة رضاعة",
        "main_mode": "equals", "main_pattern": "ساعه رضاعه",
        "status_mode": "equals", "status_pattern": "ساعه رضاعه",
        "alert_days": 30, "pending_answer": "لم يتم الرد", "done_answer": "تم الرد",
        "end_date_rule": "minus_one", "conflict_note": "",
        "main_query": "qur_sa3areda3a_main", "tam_query": "qur_sa3areda3a_tam",
        "notam_query": "qur_sa3areda3a_NOtam", "sort_order": 70,
    },
    {
        "key": "agazareda3a", "label": "إجازة وضع",
        "main_mode": "equals", "main_pattern": "اجازة وضع",
        "status_mode": "equals", "status_pattern": "اجازة وضع",
        "alert_days": 30, "pending_answer": "لم يتم الرد", "done_answer": "تم الرد",
        "end_date_rule": "minus_one", "conflict_note": "",
        "main_query": "qur_agazareda3a_main", "tam_query": "qur_agazareda3a_tam",
        "notam_query": "qur_agazareda3a_NOtam", "sort_order": 80,
    },
    {
        "key": "agazakhasa", "label": "إجازة خاصة",
        "main_mode": "equals", "main_pattern": "اجازة خاصه",
        "status_mode": "equals", "status_pattern": "اجازة خاصه",
        "alert_days": 30, "pending_answer": "لم يتم الرد", "done_answer": "تم الرد",
        "end_date_rule": "minus_one", "conflict_note": "",
        "main_query": "qur_agazakhasa_main", "tam_query": "qur_agazakhasa_tam",
        "notam_query": "qur_agazakhasa_NOtam", "sort_order": 90,
    },
]

COLUMNS = ["key", "label", "main_mode", "main_pattern", "status_mode", "status_pattern",
           "alert_days", "pending_answer", "done_answer", "end_date_rule", "conflict_note",
           "main_query", "tam_query", "notam_query", "sort_order"]


def seed(conn):
    """تحميل تعريفات العائلات (تُحدَّث التعريفات دون المساس ببيانات المستخدم)."""
    for family in CASE_FAMILIES:
        exists = conn.execute("SELECT 1 FROM case_families WHERE key=?", (family["key"],)).fetchone()
        values = [family.get(c, "") for c in COLUMNS]
        if exists:
            sets = ", ".join("%s=?" % c for c in COLUMNS if c != "key")
            conn.execute("UPDATE case_families SET %s WHERE key=?" % sets,
                         [family.get(c, "") for c in COLUMNS if c != "key"] + [family["key"]])
        else:
            conn.execute("INSERT INTO case_families (%s) VALUES (%s)"
                         % (", ".join(COLUMNS), ", ".join("?" for _ in COLUMNS)), values)
    conn.commit()


def families(conn):
    return conn.execute("SELECT * FROM case_families ORDER BY sort_order, label").fetchall()


def family(conn, key):
    return conn.execute("SELECT * FROM case_families WHERE key=?", (key,)).fetchone()


def _pattern_clause(mode, pattern, column="t.department"):
    if mode == "contains":
        return "%s LIKE ?" % column, "%%%s%%" % pattern
    return "%s = ?" % column, pattern


def _compute_end(from_date, duration, interval, rule="minus_one"):
    """يحاكي DateAdd(interval, duration, from_date) (و-1 عند قاعدة minus_one)."""
    if not from_date or duration in (None, ""):
        return ""
    import durations
    try:
        start = date.fromisoformat(str(from_date)[:10])
        float(duration)
    except (ValueError, TypeError):
        return ""
    unit = (interval or "m").strip().lower()
    # الكسر بينزل للوحدة الأصغر: 2.5 شهر = شهرين + 15 يوم · 1.5 سنة = سنة + 6 شهور
    extra_years, extra_months, extra_days, _leftover = durations.split_duration(duration, unit)
    if unit.startswith("d"):
        n = extra_days
    elif unit.startswith("y"):
        n = extra_years
    else:
        n = extra_months
    if unit.startswith("d"):
        end = start + timedelta(days=n)
    elif unit.startswith("y"):
        try:
            end = start.replace(year=start.year + n)
        except ValueError:
            end = start.replace(year=start.year + n, day=28)
        if extra_months or extra_days:
            month = end.month - 1 + extra_months
            year = end.year + month // 12
            month = month % 12 + 1
            import calendar
            day = min(end.day, calendar.monthrange(year, month)[1])
            end = date(year, month, day) + timedelta(days=extra_days)
    else:
        month = start.month - 1 + n
        year = start.year + month // 12
        month = month % 12 + 1
        import calendar
        day = min(start.day, calendar.monthrange(year, month)[1])
        end = date(year, month, day) + timedelta(days=extra_days)
    if rule != "plain":
        end = end - timedelta(days=1)
    return end.isoformat()


def _rows(conn, fam, view, search=""):
    """يرجع صفوف عائلة واحدة حسب العرض المطلوب، بنفس شروط الاستعلام الأصلي."""
    sql = ("SELECT t.id, t.created_at, t.direction, t.code, t.name, t.region, t.authority,"
           " t.department, t.from_date, t.duration, t.interval, t.end_date, t.subject, t.note,"
           " t.answer, t.sarky, t.date_answer FROM transactions t WHERE 1=1")
    params = []
    if view in ("main", "late"):
        clause, value = _pattern_clause(fam["main_mode"], fam["main_pattern"])
        sql += " AND " + clause
        params.append(value)
    else:
        clause, value = _pattern_clause(fam["status_mode"], fam["status_pattern"])
        sql += " AND " + clause
        params.append(value)
    if view == "pending":
        sql += " AND t.answer = ?"
        params.append(fam["pending_answer"])
    elif view == "done":
        sql += " AND t.answer = ?"
        params.append(fam["done_answer"])
    if search:
        like = "%" + search + "%"
        sql += (" AND (t.direction || ' ' || t.code || ' ' || t.name || ' ' || t.authority ||"
                " ' ' || t.department || ' ' || t.subject || ' ' || t.note) LIKE ?")
        params.append(like)
    rows = [dict(r) for r in conn.execute(sql + " ORDER BY t.from_date DESC, t.id DESC LIMIT 3000",
                                          params)]
    today = date.today()
    for row in rows:
        row["end_date_calc"] = row.get("end_date") or _compute_end(
            row.get("from_date"), row.get("duration"), row.get("interval"), fam["end_date_rule"])
        row["days_left"] = ""
        if row["end_date_calc"]:
            try:
                row["days_left"] = (date.fromisoformat(row["end_date_calc"][:10]) - today).days
            except ValueError:
                row["days_left"] = ""
    if view == "main":
        days = int(fam["alert_days"] or 0)
        rows = [r for r in rows
                if isinstance(r["days_left"], int) and 0 <= r["days_left"] <= days]
    elif view == "late":
        rows = [r for r in rows
                if isinstance(r["days_left"], int) and r["days_left"] < 0
                and (r.get("answer") or "") == fam["pending_answer"]]
    return rows


def counts(conn, fam):
    return {
        "main": len(_rows(conn, fam, "main")),
        "pending": len(_rows(conn, fam, "pending")),
        "done": len(_rows(conn, fam, "done")),
        "late": len(_rows(conn, fam, "late")),
    }


def rows_for(conn, fam, view, search=""):
    return _rows(conn, fam, view, search)
