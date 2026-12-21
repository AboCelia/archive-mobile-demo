"""شاشة «مقارنة ملفين»: أي ملفين — تفريغي، تجميعي، أو أي حاجة تانية.

النتيجة بتتحفظ في الذاكرة بمفتاح قصير عشان التصدير (Excel/PDF) يلاقيها من غير
ما المستخدم يرفع الملفين تاني. آخر ١٠ مقارنات بس هي اللي بتتحفظ.
"""
import uuid
from collections import OrderedDict

from flask import Blueprint, abort, render_template, request, send_file

import compare_files
import imports_guard
from reports import pdf_bytes, xlsx_bytes

bp = Blueprint("compare_files", __name__)

# آخر المقارنات (الأحدث آخر واحد) — ذاكرة العملية، مش قاعدة البيانات
RESULTS = OrderedDict()
MAX_RESULTS = 10


def _remember(result, old_name, new_name):
    token = uuid.uuid4().hex[:12]
    RESULTS[token] = {"result": result, "old": old_name, "new": new_name}
    while len(RESULTS) > MAX_RESULTS:
        RESULTS.popitem(last=False)
    return token


def _rows_for_export(result):
    """جدول واحد: نوع الفرق + المفتاح + العمود + القديم + الجديد."""
    key_names = " + ".join(result.get("key") or [])
    rows = []
    for item in result.get("added", []):
        rows.append(["مضاف", " · ".join(item["key"]), "—", "—",
                     "، ".join("%s: %s" % (k, v) for k, v in list(item["row"].items())[:6])])
    for item in result.get("removed", []):
        rows.append(["محذوف", " · ".join(item["key"]), "—",
                     "، ".join("%s: %s" % (k, v) for k, v in list(item["row"].items())[:6]), "—"])
    for item in result.get("changed", []):
        for cell in item["cells"]:
            rows.append(["متغيّر", " · ".join(item["key"]), cell["column"],
                         cell["old"], cell["new"]])
    return key_names, rows


def _uploads():
    old_file = request.files.get("old_file")
    new_file = request.files.get("new_file")
    return old_file, new_file


@bp.route("/compare-files")
def index():
    return render_template("compare_files.html", result=None, error=None,
                           header=None, key_picks=None, chosen=None, unique_key=True,
                           token="")


@bp.route("/compare-files", methods=["POST"])
@imports_guard.import_guard
def run():
    old_file, new_file = _uploads()
    if not (old_file and old_file.filename and new_file and new_file.filename):
        return render_template("compare_files.html", result=None,
                               error="اختار الملفين: القديم والجديد", header=None,
                               key_picks=None, chosen=None, unique_key=True, token="")
    header, old_rows = compare_files.read_table(old_file)
    _header2, new_rows = compare_files.read_table(new_file)
    old_rows = compare_files.forward_fill(old_rows, header)
    new_rows = compare_files.forward_fill(new_rows, header)

    chosen = [column for column in request.form.getlist("key") if column in header]
    unique_key = True
    if chosen:
        key = chosen
    else:
        key, detected, unique_key = compare_files.choose_key(header, old_rows, new_rows)
    result = compare_files.compare(old_rows, new_rows, key) if key else None
    error = None
    if not key:
        error = ("مش قادر أحدد مفتاح واضح للمقارنة (رقم الموظف + تاريخ/نوع). "
                 "اختار الأعمدة اللي تميّز كل صف من القايمة تحت.")
    token = _remember(result, old_file.filename, new_file.filename) if result else ""
    return render_template("compare_files.html", result=result, error=error, header=header,
                           key_picks=header, chosen=key or [], token=token,
                           unique_key=unique_key,
                           old_name=old_file.filename, new_name=new_file.filename)


@bp.route("/compare-files/<token>/print")
def print_view(token):
    """نسخة للطباعة من نتيجة المقارنة — الفروق بس، بعنوان وجدول نضيف."""
    saved = RESULTS.get(token)
    if not saved:
        abort(404)
    key_names, rows = _rows_for_export(saved["result"])
    return render_template("compare_files_print.html", rows=rows, token=token,
                           key_names=key_names, old_name=saved["old"],
                           new_name=saved["new"],
                           headers=["النوع", "المفتاح (%s)" % key_names, "العمود",
                                    "القديم", "الجديد"])


@bp.route("/compare-files/<token>.<fmt>")
def export(token, fmt):
    """تصدير نتيجة المقارنة Excel أو PDF — نفس التنسيق المتفق عليه."""
    saved = RESULTS.get(token)
    if not saved:
        abort(404)
    result = saved["result"]
    key_names, rows = _rows_for_export(result)
    headers = ["النوع", "المفتاح (%s)" % key_names, "العمود", "القديم", "الجديد"]
    title = "مقارنة ملفين — %s مقابل %s" % (saved["old"], saved["new"])
    totals = result["totals"]
    subtitle = ("المفتاح: %s · قديم %d صف · جديد %d صف · مضاف %d · محذوف %d · متغيّر %d"
                % (key_names, totals["old"], totals["new"], totals["added"],
                   totals["removed"], totals["changed"]))
    if fmt == "pdf":
        buf = pdf_bytes(title, headers, rows, subtitle=subtitle, arabic_digits=True)
        return send_file(buf, mimetype="application/pdf", as_attachment=True,
                         download_name="compare-files.pdf")
    if fmt == "xlsx":
        buf = xlsx_bytes(title, headers, rows, sheet_name="المقارنة", subtitle=subtitle)
        return send_file(buf,
                         mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                         as_attachment=True, download_name="compare-files.xlsx")
    abort(404)
