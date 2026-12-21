"""حالة المواعيد: نفس الشرط بيستخدمه العدّاد في الشاشة الرئيسية والقائمة المفلترة.

عشان الرقم اللي بيتعرض هو نفسه اللي بيوصلك للسجلات، الشرط مكتوب مرة واحدة هنا.
"""
import datetime

PENDING = ("", "لم يتم الرد")

STATES = [("soon", "مواعيد قريبة"), ("overdue", "مواعيد فاتت"),
          ("unanswered", "من غير رد (كل السجل)"), ("due", "مواعيد قريبة أو فاتت")]

LOOKBACK_DEFAULT = 90


def _pending_clause(answer_field):
    return ("(%s IS NULL OR TRIM(%s) IN ('', ?))" % (answer_field, answer_field))


# المعاملة اللي اتحوّلت لقرار: القرار هو السجل الحيّ، فالمعاملة ما تتحسبش في المواعيد
# تاني (وإلا الحالة الواحدة تطلع تنبيهين وتتعدّ مرتين).
CONVERTED_CLAUSE = "COALESCE(converted_to_decision,0)=0"


def condition(state, date_field, answer_field, today, window, lookback=LOOKBACK_DEFAULT,
              extra=None):
    """(شرط SQL، قيمه) لحالة معيّنة، أو (None, []) لو الحالة مش معروفة.

    «فات» بيقف عند حد الرجوع (lookback): الأرشيف فيه سجلات من 2003، ومن غير الحد
    ده كانت كل السجلات القديمة اللي ما اتردش عليها بتتحسب متأخرة للأبد.
    """
    if state not in [key for key, _label in STATES]:
        return None, []
    limit = (today + datetime.timedelta(days=window)).isoformat()
    start = today.isoformat()
    old = (today - datetime.timedelta(days=lookback)).isoformat()
    pending = _pending_clause(answer_field)
    clause, params = _clause(state, date_field, answer_field, today, limit, start, old, pending)
    if extra:
        clause = "(%s) AND (%s)" % (clause, extra)
    return clause, params


def _clause(state, date_field, answer_field, today, limit, start, old, pending):
    """شرط الحالة الواحدة — من غير أي إضافة."""
    if state == "soon":
        return ("%s IS NOT NULL AND TRIM(%s)<>'' AND %s >= ? AND %s <= ?"
                % (date_field, date_field, date_field, date_field)), [start, limit]
    if state == "overdue":
        return ("%s IS NOT NULL AND TRIM(%s)<>'' AND %s >= ? AND %s < ? AND %s"
                % (date_field, date_field, date_field, date_field, pending)), \
               [old, start, PENDING[1]]
    if state == "unanswered":
        return pending, [PENDING[1]]
    # due = قريب + فات في حدود حد الرجوع
    return ("%s IS NOT NULL AND TRIM(%s)<>'' AND ((%s >= ? AND %s <= ?) OR (%s >= ? AND %s < ? AND %s))"
            % (date_field, date_field, date_field, date_field,
               date_field, date_field, pending)), \
           [start, limit, old, start, PENDING[1]]


def counts(conn, table, date_field, answer_field, today, window, lookback=LOOKBACK_DEFAULT,
           extra=None):
    """أعداد الحالات الأربعة لنفس الجدول."""
    out = {}
    for state, _label in STATES:
        where, params = condition(state, date_field, answer_field, today, window, lookback,
                                  extra)
        out[state] = conn.execute(
            "SELECT COUNT(*) c FROM %s WHERE %s" % (table, where), params).fetchone()["c"]
    return out
