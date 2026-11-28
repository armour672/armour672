# -*- coding: utf-8 -*-
"""
تحقق آلي من الاتساق.
يقارن النموذج المالي (model.py) بمحتوى المستند (content.json)،
ثم يتحقق أن الـPDF بُني فعلًا وأن عدد صفحاته معقول.
"""
import json
import os
import sys

import pymupdf
import model as M

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
PDF = os.path.join(ROOT, "Sudan-Air-Support-Proposal-v2-AR.pdf")
DOCX = os.path.join(ROOT, "Sudan-Air-Support-Proposal-v2-AR.docx")

blocks = json.load(open(os.path.join(HERE, "content.json"), encoding="utf-8"))


def all_text():
    """يجمع كل نص المحتوى من التسجيل، لا من الـPDF."""
    parts = []
    for b in blocks:
        k = b["kind"]
        if k in ("h1", "h2"):
            parts.append(b["text"])
        elif k == "section":
            parts.append(b["title"])
        elif k == "p":
            parts.append(b["text"])
        elif k == "bullets":
            parts.extend(b["items"])
        elif k == "callout":
            parts.extend(filter(None, [b.get("title"), b.get("body")]))
        elif k == "table":
            parts.extend(b["headers"])
            for r in b["rows"]:
                parts.extend(r)
        elif k == "kpis":
            for c in b["cards"]:
                parts.extend([x for x in c if x])
        elif k == "toc":
            parts.extend(t for _, t, _ in b["items"])
    return "\n".join(parts)


TXT = all_text()
fail = 0

# ------------------------------------------------------------------ 1. الأرقام
B = M.BASE
expect = {
    "إجمالي الإيراد":   f"{B.revenue:,.0f}",
    "إيراد الطيران":    f"{B.rev_flight:,.0f}",
    "إجمالي التكلفة":   f"{B.total_cost:,.0f}",
    "EBITDA":           f"{B.ebitda:,.0f}",
    "تكلفة الساعة":     f"{B.cost_per_h:,.0f}",
    "نقطة التعادل":     f"{M.BE:.0f}",
    "التعادل الشهري":   f"{M.BE/12:.1f}",
    "ساعات السنة":      str(M.HOURS_YEAR),
    "الحد التعاقدي":    str(M.MIN_CONTRACT_HOURS),
    "هامش السنة 1":     M.pc(M.YEARS[0][1].margin),
    "هامش السنة 2":     M.pc(M.YEARS[1][1].margin),
    "هامش السنة 3":     M.pc(M.YEARS[2][1].margin),
    "رأس مال المرحلة":  f"{M.PHASE1_CAPEX:,}",
    "الاسترداد":        f"الشهر {M.PAYBACK}",
}

print("=== ١. مطابقة الأرقام مع النموذج ===")
for label, val in expect.items():
    ok = val in TXT
    print(f"  {'✓' if ok else '✗'} {label:18} {val}")
    fail += (not ok)

# ------------------------------------------------------------------ 2. أرقام ملغاة
STALE = ["1,703", "1,907", "1,449,000", "567,000", "3.85", "6.30",
         "1.72", "3.67", "20 ساعة شهريًا", "20–25 ساعة", "1.2 م$"]
print("\n=== ٢. أرقام ملغاة يجب ألا تظهر ===")
for s in STALE:
    present = s in TXT
    print(f"  {'✗' if present else '✓'} {s}")
    fail += present

# ------------------------------------------------------------------ 2ب. تسريب قوالب
LEAKS = ["MODEL.", "{", "}", "None", "nan"]
PDFTXT = ""
if os.path.exists(PDF):
    PDFTXT = "".join(_p.get_text() for _p in pymupdf.open(PDF))
print("\n=== ٢ب. تسريب نصوص القوالب في الـPDF ===")
for s_ in LEAKS:
    present = s_ in PDFTXT
    print(f"  {'✗' if present else '✓'} {s_!r}")
    fail += present

# ------------------------------------------------------------------ 3. الأقسام
print("\n=== ٣. اكتمال الأقسام ===")
nums = sorted(b["num"] for b in blocks if b["kind"] == "section")
print(f"  الأقسام المرقّمة: {len(nums)} (01..12) {'✓' if nums == [f'{i:02d}' for i in range(1, 13)] else '✗'}")
fail += (nums != [f"{i:02d}" for i in range(1, 13)])

tables = [b for b in blocks if b["kind"] == "table"]
ragged = [t for t in tables if any(len(r) != len(t["headers"]) for r in t["rows"])]
print(f"  الجداول: {len(tables)} · غير متوازنة: {len(ragged)} {'✓' if not ragged else '✗'}")
fail += len(ragged)

# ------------------------------------------------------------------ 3ب. التدفق النقدي
print("\n=== ٣ب. الاسترداد والتدفق النقدي ===")
rows = M.monthly_cash_series()
yr1 = sum(r[3] for r in rows[:12])
y2 = sum(r[3] for r in rows[12:24])
print(f"  {'✓' if abs(yr1 - 437_322) < 1 else '✗'} EBITDA السنة الأولى بسценаريو الإقلاع {yr1:,.0f}")
print(f"  {'✓' if abs(y2 - M.YEARS[1][1].ebitda) < 1 else '✗'} السنة الثانية تساوي النموذج {y2:,.0f}")
print(f"  {'✓' if M.PAYBACK == 18 else '✗'} شهر الاسترداد {M.PAYBACK}")
pk = next(r for r in rows if r[4] >= 0)
print(f"  {'✓' if pk[4] >= 0 else '✗'} التدفق التراكمي عند الاسترداد {pk[4]:,.0f}$ (الشهر {pk[0]})")
tot_cap = sum(M.PHASE1_CAPEX_ITEMS.values())
print(f"  {'✓' if tot_cap == M.PHASE1_CAPEX else '✗'} مجموع بنود رأس المال = {tot_cap:,}$")
fail += (abs(yr1 - 437_322) >= 1) + (abs(y2 - M.YEARS[1][1].ebitda) >= 1) \
        + (M.PAYBACK != 18) + (pk[4] < 0) + (tot_cap != M.PHASE1_CAPEX)

# ------------------------------------------------------------------ 4. الملفات
print("\n=== ٤. ملفات المخرجات ===")
if os.path.exists(PDF):
    d = pymupdf.open(PDF)
    print(f"  ✓ PDF · {d.page_count} صفحة · {os.path.getsize(PDF)/1024:.0f} ك.ب")
    fail += (d.page_count < 15)
    # فحص الصفحات الفارغة
    empties = [i + 1 for i in range(d.page_count)
               if len(d[i].get_text().strip()) < 60]
    print(f"  {'✓' if not empties else '✗'} صفحات فارغة: {empties or 'لا يوجد'}")
    fail += len(empties)
else:
    print("  ✗ PDF مفقود")
    fail += 1

XLSX = os.path.join(ROOT, "Sudan-Air-Support-Financial-Model-v2.xlsx")
if os.path.exists(XLSX):
    from openpyxl import load_workbook
    xb = load_workbook(XLSX)
    nform = sum(1 for ws in xb.worksheets for row in ws.iter_rows() for c in row
                if isinstance(c.value, str) and c.value.startswith('='))
    print(f"  ✓ XLSX · {len(xb.worksheets)} صفحات · {nform} معادلة حيّة")
else:
    print("  ✗ XLSX مفقود")
    fail += 1

if os.path.exists(DOCX):
    from docx import Document
    dd = Document(DOCX)
    print(f"  ✓ DOCX · {len(dd.tables)} جدولًا · {len(dd.paragraphs)} فقرة")
else:
    print("  ✗ DOCX مفقود")
    fail += 1

print("\n" + ("نجح التحقق بالكامل ✓" if fail == 0 else f"فشل {fail} بندًا ✗"))
sys.exit(1 if fail else 0)
