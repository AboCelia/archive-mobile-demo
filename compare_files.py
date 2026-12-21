"""«مقارنة ملفين»: يقارن أي ملفين Excel/CSV ويرجّع المضاف والمحذوف والمتغيّر.

المفتاح بيتحدد أوتوماتيك:
1. عمود الموظف: أول عمود عنوانه فيه «اداء» أو «كود» أو «id» أو «code» أو «رقم».
2. عمود تاريخ: عنوانه فيه «تاريخ» أو «date»، أو قيمه تواريخ فعلية.
3. عمود نوع/بند: عنوانه فيه «نوع» أو «بند» أو «متغير» أو «type» أو «kind».
بنحاول (موظف + تاريخ + نوع)، وبعده (موظف + تاريخ)، وبعده (موظف + نوع)، وبعده
(موظف) — وأول مجموعة بتخلي كل صف فريد هي المفتاح. لو مفيش عمود موظف، أو كل
المحاولات فيها تكرار، بنقول للمستخدم إن المفتاح مش واضح ونسيبه هو يختار الأعمدة.

قبل المقارنة: رقم الموظف والاسم بيتنقلوا للصفوف اللي تحتهم الفاضية (زي ملف التفريغي
اللي فيه رقم الموظف في أول صف بس والبنود تحته فاضية)، وإلا الصفوف هتتقابل غلط.
"""
import csv
import io
import re

import textnorm

ID_HINTS = ("اداء", "الأداء", "كود", "id", "code")
NAME_HINTS = ("اسم", "name")
DATE_HINTS = ("تاريخ", "date")
TYPE_HINTS = ("نوع", "بند", "متغير", "type", "kind")

# الأعمدة اللي بننقل قيمتها لتحت لما تبقى فاضية (معرّفات المجموعة)
# بننقل رقم الأداء بس لتحت. الاسم لأ: في ملف التفريغي تحت الاسم صفوف النصاريح
# والدقائق والإضافي، فنزول الاسم عليهم غلط (طلب المستخدم 19 ديسمبر).
FILL_HINTS = ID_HINTS


def _cell(value):
    """قيمة الخلية للمقارنة: التواريخ بتتقارن كيوم كامل من غير وقت."""
    return textnorm.date_only(textnorm.safe_text(value))


def read_table(upload):
    """يقرأ xlsx أو csv ويرجّع (العناوين، الصفوف كقواميس)."""
    name = (getattr(upload, "filename", "") or "").lower()
    if name.endswith(".csv"):
        raw = upload.read()
        for encoding in ("utf-8-sig", "cp1256", "latin-1"):
            try:
                text = raw.decode(encoding)
                break
            except UnicodeDecodeError:
                continue
        else:
            raise ValueError("مش قادر أقرأ ترميز الملف")
        rows = list(csv.reader(io.StringIO(text)))
        if not rows:
            return [], []
        header = [_cell(cell) for cell in rows[0]]
        return header, [dict(zip(header, [_cell(c) for c in row]))
                        for row in rows[1:]]
    from openpyxl import load_workbook
    workbook = load_workbook(upload, data_only=True)
    sheet = workbook.active
    header = [_cell(cell.value) for cell in sheet[1]]
    rows = []
    for values in sheet.iter_rows(min_row=2, values_only=True):
        rows.append({key: _cell(value) for key, value in zip(header, values) if key})
    return header, rows


def forward_fill(rows, header):
    """ينقل رقم الموظف والاسم (وأي معرّف مجموعة) للصفوف اللي تحته الفاضية."""
    fill_columns = [column for column in header
                    if any(hint in column.lower() for hint in FILL_HINTS)]
    last = {}
    for row in rows:
        for column in fill_columns:
            value = _cell(row.get(column))
            if value:
                last[column] = value
            elif column in last:
                row[column] = last[column]
    return rows


def _looks_like_date(value):
    text = _cell(value)
    return bool(re.match(r"^\d{1,4}[-/]\d{1,2}[-/]\d{1,4}", text)) or \
        bool(re.match(r"^\d{4}-\d{2}-\d{2}", text))


def detect_columns(header, rows):
    """يرجّع (عمود الموظف، عمود التاريخ، عمود النوع) من العناوين والقيم."""
    def find(hints):
        for column in header:
            text = column.lower()
            if any(hint in text for hint in hints):
                return column
        return None

    id_column = find(ID_HINTS)
    date_column = find(DATE_HINTS)
    type_column = find(TYPE_HINTS)
    if date_column is None:
        for column in header:
            sample = [row.get(column) for row in rows[:40] if row.get(column)]
            if sample and sum(1 for value in sample if _looks_like_date(value)) >= max(2, len(sample) // 2):
                date_column = column
                break
    return id_column, date_column, type_column


def key_candidates(id_column, date_column, type_column):
    """المفاتيح اللي بنجربها بالترتيب."""
    options = []
    if id_column and date_column and type_column:
        options.append([id_column, date_column, type_column])
    if id_column and date_column:
        options.append([id_column, date_column])
    if id_column and type_column:
        options.append([id_column, type_column])
    if id_column:
        options.append([id_column])
    return options


def _unique(rows, key_columns):
    seen = set()
    for row in rows:
        key = tuple(_cell(row.get(column)) for column in key_columns)
        if key in seen:
            return False
        seen.add(key)
    return True


def choose_key(header, old_rows, new_rows):
    """يختار المفتاح: الأفضل مفتاح فريد في الملفين، وإلا الأوسع تغطية.

    ملف التفريغي مثلًا فيه رقم الأداء على أول صف من كل موظف، وبعد النقل لتحت بقى
    لكل موظف كذا صف — فمفيش مفتاح فريد. في الحالة دي بنرجّع أفضل مفتاح متاح
    والمقارنة بتحصل صف بصف جوه كل مفتاح (شوف compare)، بدل ما نقول مفيش مفتاح.
    """
    id_column, date_column, type_column = detect_columns(header, old_rows or new_rows)
    if not id_column:
        return None, (id_column, date_column, type_column), False
    candidates = key_candidates(id_column, date_column, type_column)
    for candidate in candidates:
        if _unique(old_rows, candidate) and _unique(new_rows, candidate):
            return candidate, (id_column, date_column, type_column), True

    def coverage(candidate):
        rows = list(old_rows) + list(new_rows)
        filled = sum(1 for row in rows
                     if any(_cell(row.get(column)) for column in candidate))
        return (filled, len(candidate))

    best = max(candidates, key=coverage)
    return best, (id_column, date_column, type_column), False


def compare(old_rows, new_rows, key_columns):
    """المضاف والمحذوف والمتغيّر — بمفتاح واضح.

    لو المفتاح مش فريد (زي رقم الأداء في ملف التفريغي: كل موظف ليه كذا صف)، بنقارن
    المجموعة كلها: صف بصف بنفس الترتيب، وأي زيادة في صفوف حد من الملفين بتظهر
    مضاف/محذوف. من غير كده كان آخر صف بيمسح اللي قبله والمقارنة تطلع فاضية.
    """
    def index(rows):
        out = {}
        for row in rows:
            key = tuple(_cell(row.get(column)) for column in key_columns)
            if any(key):
                out.setdefault(key, []).append(row)
        return out

    def without_key(rows):
        return sum(1 for row in rows
                   if not any(_cell(row.get(column)) for column in key_columns))

    old, new = index(old_rows), index(new_rows)
    columns = [column for column in (list(old_rows[0].keys()) if old_rows else [])
               or (list(new_rows[0].keys()) if new_rows else [])
               if column not in key_columns]
    added, removed, changed = [], [], []
    matched = 0
    for key in new:
        if key not in old:
            for position, row in enumerate(new[key], start=1):
                added.append({"key": key, "row": row, "position": position})
            continue
        before_rows, after_rows = old[key], new[key]
        matched += 1
        for position in range(max(len(before_rows), len(after_rows))):
            if position >= len(before_rows):
                added.append({"key": key, "row": after_rows[position], "position": position + 1})
                continue
            if position >= len(after_rows):
                removed.append({"key": key, "row": before_rows[position], "position": position + 1})
                continue
            before_row, after_row = before_rows[position], after_rows[position]
            cells = []
            for column in columns:
                before = _cell(before_row.get(column))
                after = _cell(after_row.get(column))
                if before != after:
                    cells.append({"column": column, "old": before, "new": after})
            if cells:
                changed.append({"key": key, "cells": cells, "row": after_row,
                                "position": position + 1})
    for key in old:
        if key not in new:
            for position, row in enumerate(old[key], start=1):
                removed.append({"key": key, "row": row, "position": position})
    only_old = [key for key in old if key not in new]
    only_new = [key for key in new if key not in old]
    return {"added": added, "removed": removed, "changed": changed,
            "key": list(key_columns), "columns": columns,
            "matched_keys": matched, "old_keys": len(old), "new_keys": len(new),
            "unmatched_old": len(only_old), "unmatched_new": len(only_new),
            "duplicate_keys": sum(1 for key in old if len(old[key]) > 1),
            "skipped_old": without_key(old_rows), "skipped_new": without_key(new_rows),
            "totals": {"old": len(old_rows), "new": len(new_rows), "added": len(added),
                       "removed": len(removed), "changed": len(changed)}}
