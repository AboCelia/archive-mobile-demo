# -*- coding: utf-8 -*-
"""شاشة «المقارنات»: مدخل واحد واضح لتلات مقارنات بس (طلب المستخدم ٢٠/١٢).

- مقارنة التجميعي (قديم / جديد): ملفين تجميعي، صف لكل موظف بالفرق.
- مقارنة التفريغي (قديم / جديد): ملفين تفريغي، يوم بيوم لكل موظف.
- مقارنة أي ملفين Excel: المقارنة العامة.

«مراجعة المتغيرات الشهرية» مسار تاني (البيان اليومي مقابل الملف التجميعي) ومش جزء من هنا.
"""
import db
from flask import Blueprint, render_template

bp = Blueprint("comparisons", __name__)


@bp.route("/comparisons")
def index():
    return render_template("comparisons.html", today=db.today_cairo())
