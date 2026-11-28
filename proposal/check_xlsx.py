# -*- coding: utf-8 -*-
"""فاحص مستقل: يحل معادلات Excel بنفسه ويقارنها بـ model.py"""
import re
import sys

from openpyxl import load_workbook
from openpyxl.utils import range_boundaries

import model as M

import os
HERE = os.path.dirname(os.path.abspath(__file__))
XLSX = os.path.join(os.path.dirname(HERE), 'Sudan-Air-Support-Financial-Model-v2.xlsx')
wb = load_workbook(XLSX, data_only=False)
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

    # مراجع الأوراق: 'اسم'!$C$6  أو  اسم!$C$6   (الفاصل ! حسب OOXML)
    def rep_q(mm):
        sheet, col, row = mm.group(1), mm.group(2), mm.group(3)
        val = cell_val(sheet.strip(), f"{col}{row}")
        return repr(float(val)) if isinstance(val, (int, float)) else repr(0)

    def rep_u(mm):
        sheet, col, row = mm.group(1), mm.group(2), mm.group(3)
        val = cell_val(sheet.strip(), f"{col}{row}")
        return repr(float(val)) if isinstance(val, (int, float)) else repr(0)

    e = re.sub(r"'([^']+)'!\$?([A-Z]+)\$?(\d+)", rep_q, e)
    e = re.sub(r"([\u0600-\u06FF][\u0600-\u06FF\s]*)!\$?([A-Z]+)\$?(\d+)", rep_u, e)

    # مراجع داخلية A1
    def inner(mm):
        val = cell_val(ws_name, f"{mm.group(1)}{mm.group(2)}")
        return repr(float(val)) if isinstance(val, (int, float)) else repr(0)
    e = re.sub(r'(?<![A-Z\u0600-\u06FF])\$?([A-Z]{1,2})\$?(\d+)(?![0-9])', inner, e)

    # IF(cond, a, b) -> (a if cond else b)  — بعد استبدال كل المراجع بأرقام
    for _ in range(6):
        mif = re.search(r"IF\(([^(),]+),([^(),]+),([^(),]+)\)", e)
        if not mif:
            break
        cond, a, b = (x.strip() for x in mif.groups())
        e = e[:mif.start()] + f"(({a}) if ({cond}) else ({b}))" + e[mif.end():]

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

# ======================= فحص صفحة ثلاث سنوات =======================
print("\n=== مسار ثلاث سنوات: الورقة مقابل النموذج ===")
Y = wb['ثلاث سنوات']
def find_row(ws, label_text, col="B", lo=1, hi=80):
    for rr in range(lo, hi):
        v = ws[f"{col}{rr}"].value
        if isinstance(v, str) and v.strip() == label_text:
            return rr
    raise KeyError(label_text)

r_ebitda = find_row(Y, "الهامش التشغيلي (EBITDA)")
for idx, (name, u) in enumerate(M.YEARS):
    col = ("C", "D", "E")[idx]
    try:
        v = float(cell_val("ثلاث سنوات", f"{col}{r_ebitda}"))
        ok = abs(v - u.ebitda) < 1
        print(f"  {'✓' if ok else '✗'} EBITDA {name:12} sheet={v:>12,.0f} model={u.ebitda:>12,.0f}")
        fail += (not ok)
    except Exception as ex:
        print(f"  ✗ {name}: {ex}"); fail += 1

r_margin = find_row(Y, "نسبة الهامش")
for idx, (name, u) in enumerate(M.YEARS):
    col = ("C", "D", "E")[idx]
    try:
        v = float(cell_val("ثلاث سنوات", f"{col}{r_margin}"))
        ok = abs(v - u.margin) < 0.005
        print(f"  {'✓' if ok else '✗'} هامش {name:12} sheet={v:>12.1%} model={u.margin:>12.1%}")
        fail += (not ok)
    except Exception as ex:
        print(f"  ✗ {name}: {ex}"); fail += 1

# ======================= فحص صفحة التدفق النقدي =======================
print("\n=== التدفق النقدي والاسترداد ===")
CF = wb['التدفق النقدي']
r_capex = find_row(CF, "رأس المال المدفوع مقدّمًا")
try:
    v = float(cell_val("التدفق النقدي", f"C{r_capex}"))
    ok = abs(v - M.PHASE1_CAPEX) < 1
    print(f"  {'✓' if ok else '✗'} رأس المال  sheet={v:>12,.0f} model={M.PHASE1_CAPEX:>12,.0f}")
    fail += (not ok)
except Exception as ex:
    print(f"  ✗ رأس المال: {ex}"); fail += 1

# التراكمي في الشهر 12 و 18 و 36 يجب أن يطابق monthly_cash_series
series = {r[0]: r for r in M.monthly_cash_series()}
r_month_col = None
for rr in range(1, 60):
    if CF[f"B{rr}"].value == "الشهر" and CF[f"G{rr}"].value == "التراكمي":
        r_month_col = rr
        break
assert r_month_col, "صف عناوين التدفق النقدي غير موجود"
for m in (12, 18, 24, 36):
    row = r_month_col + m
    try:
        v = float(cell_val("التدفق النقدي", f"G{row}"))
        exp = series[m][4]
        ok = abs(v - exp) < 2
        print(f"  {'✓' if ok else '✗'} تراكمي الشهر {m:2}  sheet={v:>12,.0f} model={exp:>12,.0f}")
        fail += (not ok)
    except Exception as ex:
        print(f"  ✗ الشهر {m}: {ex}"); fail += 1

print("\n" + ("النموذج متوافق بالكامل ✓" if fail == 0 else f"فشل {fail} بندًا ✗"))
sys.exit(1 if fail else 0)
