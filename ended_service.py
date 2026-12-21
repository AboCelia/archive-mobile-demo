# -*- coding: utf-8 -*-
"""منتهي الخدمة: بيتحسب من معاملات الموظف بأنواع معينة (قرار المستخدم ٢٠/١٢/٢٠٢٦).

الأنواع: «انهاء الخدمة» + «انتهاء خدمه للوفاه» + «ترقيه للوفاه». «انهاء ايقاف» مش داخل.
الموظف بيتحسب مرة واحدة حتى لو له أكتر من معاملة: تاريخ الانتهاء = أول تاريخ «انهاء الخدمة»،
ولو مفيش فالأقدم من التلاتة. النقل بيتسجل في employees (end_date/end_reason/active=0) —
مفيش حذف لأي بيانات، والموظف بيفضل يفتح من تبويب «منتهية خدمتهم».
"""
import db

ENDED_TYPES = ("انهاء الخدمة", "انتهاء خدمه للوفاه", "ترقيه للوفاه")
RETURN_TYPE = "انهاء ايقاف"          # مش انهاء خدمة: الموظف رجع للخدمة
ALL_EVENTS = ENDED_TYPES + (RETURN_TYPE,)
PRIMARY_TYPE = "انهاء الخدمة"


def _norm(value):
    return " ".join(str(value or "").split())


def collect(conn):
    """يرجّع (map بالكود، الحالات الملخبطة، عدد المعاملات اللي اتجمعت)."""
    rows = conn.execute(
        "SELECT id, TRIM(COALESCE(code,'')) code, TRIM(COALESCE(department,'')) kind,"
        " TRIM(COALESCE(from_date,'')) from_date, TRIM(COALESCE(created_at,'')) created_at,"
        " TRIM(COALESCE(decision_no,'')) decision_no, TRIM(COALESCE(subject,'')) subject"
        " FROM transactions").fetchall()
    known = {str(r["code"] or "").strip(): r for r in
             conn.execute("SELECT code, name, active FROM employees").fetchall()}
    by_code, unknown_codes, used = {}, {}, 0
    for row in rows:
        kind = _norm(row["kind"])
        if kind not in ALL_EVENTS:
            continue
        code = _norm(row["code"])
        used += 1
        if not code or code not in known:
            unknown_codes[code or "(بدون كود)"] = unknown_codes.get(code or "(بدون كود)", 0) + 1
            continue
        item = by_code.setdefault(code, {"code": code, "types": [], "dates": [],
                                         "decisions": [], "rows": []})
        item["types"].append(kind)
        item["rows"].append({"id": row["id"], "kind": kind, "date": row["from_date"],
                             "decision_no": row["decision_no"], "subject": row["subject"]})
        if row["from_date"]:
            item["dates"].append(row["from_date"][:10])
        if row["decision_no"]:
            item["decisions"].append(row["decision_no"])
    ended = {}
    for code, item in by_code.items():
        # الحكم لآخر حدث بالتاريخ (قرار المستخدم ٢٠/١٢): انهاء خدمة بعد ايقاف = منتهي، والعكس = رجع
        events = sorted(item["rows"], key=lambda r: (r["date"] or "", r["id"]))
        last = events[-1]
        is_ended = last["kind"] in ENDED_TYPES
        primary = [row["date"][:10] for row in item["rows"]
                   if row["kind"] == PRIMARY_TYPE and row["date"]]
        dates = sorted(set(primary or [row["date"][:10] for row in item["rows"]
                                       if row["kind"] in ENDED_TYPES and row["date"]]))
        reason = PRIMARY_TYPE if primary else last["kind"]
        ended[code] = {"code": code, "ended": is_ended,
                       "end_date": dates[0] if (is_ended and dates) else "",
                       "end_reason": reason if is_ended else "",
                       "end_decision_no": (last["decision_no"] if is_ended else ""),
                       "last_event": last["kind"], "last_event_date": (last["date"] or "")[:10],
                       "types": sorted(set(item["types"])), "dates": dates,
                       "rows": item["rows"]}
    return ended, unknown_codes, used


def ambiguous(conn, ended):
    """الحالات الملخبطة: تواريخ مختلفة، أو معاملات بعد تاريخ الانتهاء، أو كود مش في الموظفين."""
    out = []
    for code, item in ended.items():
        if len(item["dates"]) > 1:
            out.append({"code": code, "kind": "أكتر من تاريخ انهاء",
                        "detail": "، ".join(item["dates"])})
        end_date = item["end_date"]
        if end_date and item["ended"]:
            later = conn.execute(
                "SELECT COUNT(*) c FROM transactions WHERE TRIM(code)=? AND TRIM(COALESCE(from_date,''))>?",
                (code, end_date)).fetchone()["c"]
            if later:
                out.append({"code": code, "kind": "معاملات بعد تاريخ الانتهاء",
                            "detail": "%d معاملة بعد %s" % (later, end_date)})
    return out


def sync(conn):
    """يحدّث employees: المنتهون active=0 بتاريخ وسبب، ويرجّع الأرقام."""
    before_active = conn.execute(
        "SELECT COUNT(*) c FROM employees WHERE active=1").fetchone()["c"]
    ended, unknown_codes, used_rows = collect(conn)
    updated = 0
    returned = 0
    for code, item in ended.items():
        event = item["last_event"] + ((" — " + item["last_event_date"]) if item["last_event_date"] else "")
        if item["ended"]:
            cur = conn.execute(
                "UPDATE employees SET active=0, end_date=?, end_reason=?, end_decision_no=?,"
                " service_last_event=?, service_last_event_date=?, updated_at=?"
                " WHERE TRIM(code)=?",
                (item["end_date"], item["end_reason"], item["end_decision_no"], event,
                 item["last_event_date"], db.now(), code))
        else:
            # رجوع للخدمة: فاعل، ومن غير تاريخ انتهاء
            cur = conn.execute(
                "UPDATE employees SET active=1, end_date='', end_reason='', end_decision_no='',"
                " service_last_event=?, service_last_event_date=?, updated_at=?"
                " WHERE TRIM(code)=?", (event, item["last_event_date"], db.now(), code))
            returned += 1
        updated += cur.rowcount
    after_active = conn.execute(
        "SELECT COUNT(*) c FROM employees WHERE active=1").fetchone()["c"]
    after_ended = conn.execute(
        "SELECT COUNT(*) c FROM employees WHERE active=0").fetchone()["c"]
    ended_count = sum(1 for item in ended.values() if item["ended"])
    return {"before_active": before_active, "after_active": after_active,
            "returned": returned,
            "ended_employees": ended_count, "after_ended": after_ended,
            "used_transactions": used_rows, "updated_rows": updated,
            "unknown_codes": unknown_codes, "ambiguous": ambiguous(conn, ended)}
