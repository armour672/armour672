# -*- coding: utf-8 -*-
"""فاحص مستقل: يحل معادلات Excel بنفسه ويقارنها بـ model.py"""
import re
import sys

from openpyxl import load_workbook
from openpyxl.utils import range_boundaries

import model as M

wb = load_workbook('../Sudan-Air-Support-Financial-Model-v2.xlsx', data_only=False)
A, R = wb['الافتراضات'], wb['النتائج']

CACHE = {}


def cell_val(ws_name, coord):
    key = (ws_name, coord)
    if key in CACHE:
        return CACHE[key]
    v = wb[ws_name][coord].value
    if isinstance(v, str) and v.startswith('='):
        v = evaluate(ws_name, v)
    CACHE[key] = v
    return v


def evaluate(ws_name, formula):
    e = formula.lstrip('=')
    # SUM(range)
    m = re.search(r'SUM\(\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)\)', e)
    if m:
        c1, r1, c2, r2 = m.groups()
        from openpyxl.utils import column_index_from_string, get_column_letter
        total = 0
        for cc in range(column_index_from_string(c1), column_index_from_string(c2) + 1):
            for rr in range(int(r1), int(r2) + 1):
                v = cell_val(ws_name, f"{get_column_letter(cc)}{rr}")
                total += float(v) if isinstance(v, (int, float)) else 0
        e = e[:m.start()] + repr(float(total)) + e[m.end():]

    # IFERROR(x, y) -> نأخذ x إن نجح
    def iferr(mm):
        return f"({mm.group(1)})"
    e = re.sub(r'IFERROR\((.+?),0\)', iferr, e)

    # مراجع الأوراق
    def rep(mm):
        sheet, ref = mm.group(1), mm.group(2)
        val = cell_val(sheet, ref)
        return repr(float(val)) if isinstance(val, (int, float)) else repr(0)
    e = re.sub(r'\$?([\u0600-\u06FF]+)\.\$?([A-Z]+)\$?(\d+)',
               lambda m: repr(float(cell_val(m.group(1), f"{m.group(2)}{m.group(3)}"))), e)

    # مراجع داخلية A1
    def inner(mm):
        val = cell_val(ws_name, f"{mm.group(1)}{mm.group(2)}")
        return repr(float(val)) if isinstance(val, (int, float)) else repr(0)
    e = re.sub(r'(?<![A-Z\u0600-\u06FF])\$?([A-Z]{1,2})\$?(\d+)(?![0-9])', inner, e)

    try:
        return eval(e, {"__builtins__": {}}, {})
    except Exception as ex:
        raise RuntimeError(f"{formula!r} -> {e!r} : {ex}")


B = M.BASE
checks = [
    ("ساعات السنة",           "C5",  M.HOURS_YEAR),
    ("إيراد الطيران",         "C6",  B.rev_flight),
    ("إيراد المسيّرات",       "C7",  M.UAV_REVENUE),
    ("إجمالي الإيراد",        "C8",  B.revenue),
    ("التكاليف الثابتة",      "C11", B.f),
    ("التكاليف المتغيرة",     "C12", B.v),
    ("تكلفة المسيّرات",       "C13", M.UAV_COST),
    ("إجمالي التكلفة",        "C14", B.total_cost),
    ("تكلفة الساعة",          "C15", B.cost_per_h),
    ("EBITDA",                "C18", B.ebitda),
    ("نسبة الهامش",           "C19", B.margin),
    ("التعادل السنوي",        "C20", M.BE),
    ("التعادل الشهري",        "C21", M.BE / 12),
]

print("=== مطابقة Excel مع model.py ===")
fail = 0
for name, coord, expected in checks:
    try:
        got = float(cell_val("النتائج", coord))
        ok = abs(got - expected) < 1
    except Exception as ex:
        got, ok = None, False
        print(f"  ✗ {name:20} خطأ: {ex}")
        fail += 1
        continue
    print(f"  {'✓' if ok else '✗'} {name:20} excel={got:>13,.2f}   model={expected:>13,.2f}")
    fail += (not ok)

# فحص صفحات أخرى
print("\n=== فحص صفحات الحساسية والمسار ===")
H = wb['الحساسية']
# ابحث عن صف 540 ساعة
target_row = None
for rr in range(6, 20):
    if H[f"B{rr}"].value == 540:
        target_row = rr
        break
try:
    v = float(cell_val("الحساسية", f"E{target_row}"))
    ok = abs(v - B.ebitda) < 1
    print(f"  {'✓' if ok else '✗'} حساسية 540 ساعة (صف {target_row}): EBITDA={v:,.0f} vs {B.ebitda:,.0f}")
    fail += (not ok)
except Exception as ex:
    print(f"  ✗ حساسية: {ex}")
    fail += 1

# خلية خسارة عند 240 ساعة يجب أن تكون سالبة
try:
    v240 = float(cell_val("الحساسية", "E6"))
    ok = v240 < 0
    print(f"  {'✓' if ok else '✗'} حساسية 240 ساعة يجب أن تكون خسارة: {v240:,.0f}")
    fail += (not ok)
except Exception as ex:
    print(f"  ✗ {ex}")
    fail += 1

print("\n" + ("النموذج متوافق بالكامل ✓" if fail == 0 else f"فشل {fail} بندًا ✗"))
sys.exit(1 if fail else 0)
