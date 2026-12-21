"""قاعدة الرد وتاريخه: «لم يتم الرد» = تاريخ الرد فاضي، وما بيتحطّش تاريخ في الحالة دي.

بتتطبق على السيرفر في كل مسارات الكتابة (المعاملات، القرارات، السركي، أوراكل، الاستيراد)
مش في شاشة واحدة، عشان أي مسار جديد ما يكسرهاش.
"""
PENDING = "لم يتم الرد"
PENDING_ALIASES = ("لم يتم الرد", "لم يتم الرد ", "لا", "لم يرد")


def is_pending(answer):
    return (answer or "").strip() in PENDING_ALIASES or not (answer or "").strip()


def apply(answer, date_answer):
    """يرجّع (الرد، تاريخ الرد) بعد القاعدة: الحالة المعلّقة بتمسح التاريخ."""
    answer = (answer or "").strip()
    if is_pending(answer):
        return answer, ""
    return answer, (date_answer or "").strip()


def clean_data(data, answer_key="answer", date_key="date_answer"):
    """نفس القاعدة على قاموس صف قبل الحفظ (لو فيه العمودين)."""
    if answer_key in data and date_key in data:
        answer, date = apply(data.get(answer_key), data.get(date_key))
        data[answer_key] = answer
        data[date_key] = date
    return data


def normalise_table(conn, table, answer_column="answer", date_column="date_answer"):
    """يصحّح الصفوف القديمة اللي حالتها «لم يتم الرد» وعندها تاريخ — بيرجّع العدد."""
    cursor = conn.execute(
        "UPDATE %s SET %s='' WHERE TRIM(COALESCE(%s,'')) IN (%s)"
        % (table, date_column, answer_column,
           ",".join("?" for _ in PENDING_ALIASES)),
        list(PENDING_ALIASES))
    return cursor.rowcount or 0
