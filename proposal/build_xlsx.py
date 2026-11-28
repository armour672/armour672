# -*- coding: utf-8 -*-
"""
مولّد النموذج المالي التفاعلي (Excel).
كل خلية رقمية الأساس معادلة حيّة، لا رقم مكتوب — فيمكن لمجلس الإدارة
تغيير سعر الساعة أو الساعات ومشاهدة الأثر فورًا.
"""
import os

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

import model as M

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)

GREEN_DEEP = "0C3422"
GREEN = "166534"
GREEN_SOFT = "E2F2E6"
SAND = "F6F0E4"
GOLD = "B08A3A"
GREY = "68706C"
INPUT_BG = "FFF4D6"      # خلايا الإدخال (قابلة للتعديل)
CALC_BG = "EAF4EC"       # خلايا محسوبة

THIN = Side(style="thin", color="CED6D0")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

wb = Workbook()


def sheet(title, rtl=True):
    ws = wb.create_sheet(title)
    ws.sheet_view.rightToLeft = rtl
    ws.sheet_view.showGridLines = False
    return ws


def title(ws, cell, text, size=16):
    ws[cell] = text
    ws[cell].font = Font(name="Cairo", size=size, bold=True, color="FFFFFF")
    ws[cell].fill = PatternFill("solid", fgColor=GREEN_DEEP)
    ws[cell].alignment = Alignment(horizontal="right", vertical="center")
    return ws[cell]


def head(ws, row, cols, texts):
    for c, t in zip(cols, texts):
        cell = ws[f"{c}{row}"]
        cell.value = t
        cell.font = Font(name="Cairo", size=10, bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor=GREEN)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BOX


def inp(ws, cell, value, fmt=None):
    c = ws[cell]
    c.value = value
    c.fill = PatternFill("solid", fgColor=INPUT_BG)
    c.font = Font(name="Cairo", size=10, bold=True, color="7A5A10")
    c.alignment = Alignment(horizontal="center")
    c.border = BOX
    if fmt:
        c.number_format = fmt
    return c


def calc(ws, cell, formula, fmt="#,##0", bold=False, color=None):
    c = ws[cell]
    c.value = formula
    c.fill = PatternFill("solid", fgColor=CALC_BG)
    c.font = Font(name="Cairo", size=10, bold=bold,
                  color=color or GREEN_DEEP)
    c.alignment = Alignment(horizontal="center")
    c.border = BOX
    c.number_format = fmt
    return c


def label(ws, cell, text, bold=False, size=10, color=None, indent=0):
    c = ws[cell]
    c.value = text
    c.font = Font(name="Cairo", size=size, bold=bold, color=color or "1A221E")
    c.alignment = Alignment(horizontal="right", vertical="center", indent=indent)
    return c


def note(ws, cell, text):
    c = ws[cell]
    c.value = text
    c.font = Font(name="Cairo", size=9, italic=True, color=GREY)
    c.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
    return c


def widths(ws, spec):
    for col, w in spec.items():
        ws.column_dimensions[col].width = w


# =====================================================================
# 1) الافتراضات (كل خلية صفراء = إدخال)
# =====================================================================
ws = sheet("الافتراضات")
widths(ws, {"A": 3, "B": 42, "C": 16, "D": 16, "E": 30})

title(ws, "B2", "الافتراضات الأساسية — عدّل الخلايا الصفراء فقط").alignment = Alignment(
    horizontal="right", vertical="center")
ws.merge_cells("B2:E2")
ws.row_dimensions[2].height = 26

# --- السائق العام
label(ws, "B4", "السائق العام", bold=True, color=GREEN, size=11)
ws["B4"].fill = PatternFill("solid", fgColor=GREEN_SOFT)
ws.merge_cells("B4:E4")

head(ws, 5, ["B", "C", "D", "E"], ["البند", "القيمة", "الوحدة", "ملاحظة"])
rows_in = [
    ("ساعات الطيران الشهرية", 45, "ساعة/شهر", "المتغيّر الحاكم: كل شيء آخر ثابت"),
    ("سعر بيع ساعة الطيران", 3400, "$/ساعة", "متوسط السوق المستهدف"),
    ("إيراد برنامج المسيّرات", 180000, "$/سنة", "مسيّرتان — عقود مسح"),
    ("تكلفة برنامج المسيّرات", 120000, "$/سنة", "تشغيل + معالجة بيانات"),
    ("الحد الأدنى التعاقدي", 30, "ساعة/شهر", "يُفوتر حتى لو لم يُستخدم"),
    ("علاوة المخاطر", 0.15, "%", "للمواقع المصنّفة عالية الخطورة"),
    ("أيام التحصيل", 30, "يوم", "من تاريخ الفاتورة"),
]
r = 6
for name, val, unit, nt in rows_in:
    label(ws, f"B{r}", name)
    fmt = "0%" if unit == "%" else "#,##0"
    inp(ws, f"C{r}", val, fmt)
    label(ws, f"D{r}", unit, color=GREY, size=9)
    note(ws, f"E{r}", nt)
    ws.row_dimensions[r].height = 18
    r += 1

HOURS_M = "'الافتراضات'!$C$6"
PRICE   = "'الافتراضات'!$C$7"
UAV_REV = "'الافتراضات'!$C$8"
UAV_COST = "'الافتراضات'!$C$9"
MIN_H   = "'الافتراضات'!$C$10"
RISK    = "'الافتراضات'!$C$11"
DAYS    = "'الافتراضات'!$C$12"

# --- التكاليف الثابتة
r += 1
label(ws, f"B{r}", "التكاليف الثابتة (سنويًا — لا تتحرك مع الساعات)", bold=True, color=GREEN, size=11)
ws[f"B{r}"].fill = PatternFill("solid", fgColor=GREEN_SOFT)
ws.merge_cells(f"B{r}:E{r}")
r += 1
head(ws, r, ["B", "C", "D", "E"], ["البند", "$ / سنة", "الوحدة", "ملاحظة"])
FIXED_START = r + 1
fixed_rows = [
    ("إيجار الأصل (استئجار جاف)", 252000, "$/سنة", "21,000 $/شهر"),
    ("التأمين — بدن + مسؤولية + مخاطر حرب", 216000, "$/سنة", "18,000 $/شهر — سوق سودان"),
    ("الطاقم — طياران + فني", 300000, "$/سنة", "25,000 $/شهر"),
    ("الإدارة والتشغيل الأرضي والامتثال", 180000, "$/سنة", "15,000 $/شهر"),
]
r += 1
for name, val, unit, nt in fixed_rows:
    label(ws, f"B{r}", name)
    inp(ws, f"C{r}", val, "#,##0")
    label(ws, f"D{r}", unit, color=GREY, size=9)
    note(ws, f"E{r}", nt)
    r += 1
FIXED_END = r - 1
label(ws, f"B{r}", "إجمالي التكاليف الثابتة", bold=True)
calc(ws, f"C{r}", f"=SUM(C{FIXED_START}:C{FIXED_END})", "#,##0", bold=True)
FIXED_TOTAL = f"'الافتراضات'!$C${r}"
r += 2

# --- التكاليف المتغيرة
label(ws, f"B{r}", "التكاليف المتغيرة (تتبع ساعة الطيران)", bold=True, color=GREEN, size=11)
ws[f"B{r}"].fill = PatternFill("solid", fgColor=GREEN_SOFT)
ws.merge_cells(f"B{r}:E{r}")
r += 1
head(ws, r, ["B", "C", "D", "E"], ["البند", "$ / ساعة", "الوحدة", "ملاحظة"])
VAR_START = r + 1
var_rows = [
    ("الوقود", 203, "$/ساعة", "150 لترًا × 1.35 $"),
    ("الصيانة والقطع (احتياطي)", 340, "$/ساعة", "صيانة دورية + احتياطي"),
    ("مناولة ورسوم ملاحية", 130, "$/ساعة", "أرضيات ورسوم"),
]
r += 1
for name, val, unit, nt in var_rows:
    label(ws, f"B{r}", name)
    inp(ws, f"C{r}", val, "#,##0")
    label(ws, f"D{r}", unit, color=GREY, size=9)
    note(ws, f"E{r}", nt)
    r += 1
VAR_END = r - 1
label(ws, f"B{r}", "إجمالي التكلفة المتغيرة / ساعة", bold=True)
calc(ws, f"C{r}", f"=SUM(C{VAR_START}:C{VAR_END})", "#,##0", bold=True)
VAR_H = f"'الافتراضات'!$C${r}"

# --- رأس مال المرحلة الأولى (بنود الإدخال)
r += 2
label(ws, f"B{r}", "رأس المال المطلوب قبل أول دولار إيراد", bold=True, color=GREEN, size=11)
ws[f"B{r}"].fill = PatternFill("solid", fgColor=GREEN_SOFT)
ws.merge_cells(f"B{r}:E{r}")
r += 1
head(ws, r, ["B", "C", "D", "E"], ["البند", "$ / مرة واحدة", "الوحدة", "ملاحظة"])
CAPEX_START = r + 1
_cap_rows = [
    ("إيجار الأصل — سنة مقدّمة", 252_000, "$", "يُدفع قبل التسليم"),
    ("التأمين — سنة مقدّمة", 216_000, "$", "بدن + مسؤولية + حرب"),
    ("وديعة الطاقم (50%)", 150_000, "$", "قابلة للاسترداد جزئيًا"),
    ("وديعة الإدارة والتشغيل الأرضي (50%)", 90_000, "$", "قابلة للاسترداد"),
    ("برنامج المسيّرات — تأسيس", 120_000, "$", "وحدتان + مشغّلان + ترخيص"),
    ("تأسيس الشركة والتراخيص الأولية", 250_000, "$", "AOC وPart 145 والتصاريح"),
]
r += 1
for name, val, unit, nt in _cap_rows:
    label(ws, f"B{r}", name)
    inp(ws, f"C{r}", val, "#,##0")
    label(ws, f"D{r}", unit, color=GREY, size=9)
    note(ws, f"E{r}", nt)
    r += 1
CAPEX_END = r - 1
label(ws, f"B{r}", "إجمالي رأس مال المرحلة الأولى", bold=True)
calc(ws, f"C{r}", f"=SUM(C{CAPEX_START}:C{CAPEX_END})", "#,##0", bold=True)
CAPEX_TOTAL = f"'الافتراضات'!$C${r}"
r += 1
label(ws, f"B{r}", "شهور الإقلاع (ساعات أقل)", color=GREY, size=9)
inp(ws, f"C{r}", 3, "#,##0")
RAMP_M = f"'الافتراضات'!$C${r}"
r += 1
label(ws, f"B{r}", "نسبة الحمل خلال الإقلاع", color=GREY, size=9)
inp(ws, f"C{r}", 0.6, "0%")
RAMP_L = f"'الافتراضات'!$C${r}"

ws.freeze_panes = "B6"

# =====================================================================
# 2) النتائج (كلها معادلات)
# =====================================================================
ws2 = sheet("النتائج")
widths(ws2, {"A": 3, "B": 44, "C": 18, "D": 16})

title(ws2, "B2", "لوحة النتائج — تتحدّث تلقائيًا عند تغيير أي افتراض")
ws2.merge_cells("B2:D2")
ws2.row_dimensions[2].height = 26

HOURS_Y = f"({HOURS_M}*12)"

blocks2 = [
    ("الإيراد", [
        ("ساعات الطيران سنويًا", f"={HOURS_M}*12", "#,##0", "ساعة"),
        ("إيراد الطيران", f"={HOURS_M}*12*{PRICE}", "#,##0", "$"),
        ("إيراد المسيّرات", f"={UAV_REV}", "#,##0", "$"),
        ("إجمالي الإيراد", f"={HOURS_M}*12*{PRICE}+{UAV_REV}", "#,##0", "$"),
    ]),
    ("التكلفة", [
        ("التكاليف الثابتة", f"={FIXED_TOTAL}", "#,##0", "$"),
        ("التكاليف المتغيرة", f"={VAR_H}*{HOURS_M}*12", "#,##0", "$"),
        ("تكلفة المسيّرات", f"={UAV_COST}", "#,##0", "$"),
        ("إجمالي التكلفة", f"={FIXED_TOTAL}+{VAR_H}*{HOURS_M}*12+{UAV_COST}", "#,##0", "$"),
        ("تكلفة الساعة الواحدة", f"=({FIXED_TOTAL}+{VAR_H}*{HOURS_M}*12+{UAV_COST})/({HOURS_M}*12)",
         "#,##0", "$/ساعة"),
    ]),
    ("الربحية", [
        ("الهامش التشغيلي (EBITDA)",
         f"=({HOURS_M}*12*{PRICE}+{UAV_REV})-({FIXED_TOTAL}+{VAR_H}*{HOURS_M}*12+{UAV_COST})",
         "#,##0", "$"),
        ("نسبة الهامش",
         f"=(({HOURS_M}*12*{PRICE}+{UAV_REV})-({FIXED_TOTAL}+{VAR_H}*{HOURS_M}*12+{UAV_COST}))/"
         f"({HOURS_M}*12*{PRICE}+{UAV_REV})", "0%", "%"),
        ("نقطة التعادل — سنويًا",
         f"=({FIXED_TOTAL}-({UAV_REV}-{UAV_COST}))/({PRICE}-{VAR_H})", "#,##0", "ساعة"),
        ("نقطة التعادل — شهريًا",
         f"=({FIXED_TOTAL}-({UAV_REV}-{UAV_COST}))/({PRICE}-{VAR_H})/12", "#,##0.0", "ساعة/شهر"),
        ("هامش الأمان عن نقطة التعادل",
         f"=({HOURS_M}*12-({FIXED_TOTAL}-({UAV_REV}-{UAV_COST}))/({PRICE}-{VAR_H}))/({HOURS_M}*12)",
         "0%", "%"),
    ]),
]

r = 4
for grp, items in blocks2:
    label(ws2, f"B{r}", grp, bold=True, color=GREEN, size=11)
    ws2[f"B{r}"].fill = PatternFill("solid", fgColor=GREEN_SOFT)
    ws2.merge_cells(f"B{r}:D{r}")
    r += 1
    for name, formula, fmt, unit in items:
        label(ws2, f"B{r}", name)
        bold = name.startswith(("إجمالي", "الهامش التشغيلي", "نقطة التعادل"))
        calc(ws2, f"C{r}", formula, fmt, bold=bold)
        label(ws2, f"D{r}", unit, color=GREY, size=9)
        ws2.row_dimensions[r].height = 18
        r += 1
    r += 1

# بطاقات مؤشر بصرية
r += 1
label(ws2, f"B{r}", "القراءة السريعة", bold=True, color=GREEN, size=11)
r += 1
for cap, ref, fmt in [
    ("الهامش الحالي", "C15", "0%"),
    ("التعادل الشهري (ساعة)", "C18", "#,##0.0"),
    ("الحد التعاقدي (ساعة/شهر)", MIN_H, "#,##0"),
]:
    pass

# =====================================================================
# 3) الحساسية (جداول حيّة)
# =====================================================================
ws3 = sheet("الحساسية")
widths(ws3, {"A": 3, "B": 20, "C": 15, "D": 15, "E": 15, "F": 15, "G": 15})

title(ws3, "B2", "تحليل الحساسية — غيّر الخلايا الصفراء وشاهد الأثر")
ws3.merge_cells("B2:G2")
ws3.row_dimensions[2].height = 26

# --- حساسية الساعات
r = 4
label(ws3, f"B{r}", "أ) أثر الساعات على الربحية", bold=True, color=GREEN, size=11)
ws3[f"B{r}"].fill = PatternFill("solid", fgColor=GREEN_SOFT)
ws3.merge_cells(f"B{r}:G{r}")
r += 1
head(ws3, r, ["B", "C", "D", "E", "F", "G"],
     ["ساعة/سنة", "الإيراد", "التكلفة", "EBITDA", "الهامش", "الحالة"])
SH_START = r + 1
r += 1
for h in (240, 300, 360, 420, 480, 540, 600, 660, 720):
    inp(ws3, f"B{r}", h, "#,##0")
    calc(ws3, f"C{r}", f"=B{r}*{PRICE}+{UAV_REV}", "#,##0")
    calc(ws3, f"D{r}", f"={FIXED_TOTAL}+{VAR_H}*B{r}+{UAV_COST}", "#,##0")
    calc(ws3, f"E{r}", f"=C{r}-D{r}", "#,##0", bold=True)
    calc(ws3, f"F{r}", f"=IFERROR(E{r}/C{r},0)", "0%", bold=True)
    calc(ws3, f"G{r}", f'=IF(E{r}<0,"خسارة",IF(F{r}<0.15,"هامش ضيق","مقبول"))', "General")
    r += 1
SH_END = r - 1
ws3.conditional_formatting.add(
    f"F{SH_START}:F{SH_END}",
    CellIsRule(operator="lessThan", formula=["0"],
               fill=PatternFill("solid", fgColor="F8D7CE")))
ws3.conditional_formatting.add(
    f"F{SH_START}:F{SH_END}",
    CellIsRule(operator="greaterThanOrEqual", formula=["0.2"],
               fill=PatternFill("solid", fgColor="CFE9D5")))

ch = BarChart()
ch.type = "col"
ch.style = 10
ch.title = "EBITDA بحسب الساعات"
ch.y_axis.title = "$"
ch.add_data(Reference(ws3, min_col=5, min_row=SH_START - 1, max_row=SH_END), titles_from_data=True)
ch.set_categories(Reference(ws3, min_col=2, min_row=SH_START, max_row=SH_END))
ch.height, ch.width = 7.5, 16
ws3.add_chart(ch, f"B{r + 1}")

# --- رسم منحنى التعادل (الإيراد مقابل التكلفة)
CH_START = r + 2
label(ws3, f"B{CH_START}", "منحنى التعادل — نقطة تقاطع الإيراد مع التكلفة",
      bold=True, color=GREEN, size=11)
ws3[f"B{CH_START}"].fill = PatternFill("solid", fgColor=GREEN_SOFT)
ws3.merge_cells(f"B{CH_START}:G{CH_START}")
hr = CH_START + 1
head(ws3, hr, ["B", "C", "D"], ["ساعة/سنة", "الإيراد", "التكلفة"])
cr = hr + 1
for h in range(180, 781, 60):
    calc(ws3, f"B{cr}", h, "#,##0")
    calc(ws3, f"C{cr}", f"=B{cr}*{PRICE}+{UAV_REV}", "#,##0")
    calc(ws3, f"D{cr}", f"={FIXED_TOTAL}+{VAR_H}*B{cr}+{UAV_COST}", "#,##0")
    cr += 1

lc = LineChart()
lc.title = "منحنى التعادل: الإيراد مقابل التكلفة"
lc.y_axis.title = "$"
lc.x_axis.title = "ساعة طيران سنويًا"
lc.add_data(Reference(ws3, min_col=3, max_col=4, min_row=hr, max_row=cr - 1),
            titles_from_data=True)
lc.set_categories(Reference(ws3, min_col=2, min_row=hr + 1, max_row=cr - 1))
lc.height, lc.width = 8, 17
ws3.add_chart(lc, f"E{CH_START}")

# --- حساسية السعر
r = r + 18
label(ws3, f"B{r}", "ب) أثر سعر الساعة (عند الساعات الحالية)", bold=True, color=GREEN, size=11)
ws3[f"B{r}"].fill = PatternFill("solid", fgColor=GREEN_SOFT)
ws3.merge_cells(f"B{r}:G{r}")
r += 1
head(ws3, r, ["B", "C", "D", "E", "F", "G"],
     ["سعر الساعة", "الإيراد", "التكلفة", "EBITDA", "الهامش", "الحالة"])
PR_START = r + 1
r += 1
for p in (2600, 2800, 3000, 3200, 3400, 3600, 3800, 4000):
    inp(ws3, f"B{r}", p, "#,##0")
    calc(ws3, f"C{r}", f"={HOURS_Y}*B{r}+{UAV_REV}", "#,##0")
    calc(ws3, f"D{r}", f"={FIXED_TOTAL}+{VAR_H}*{HOURS_Y}+{UAV_COST}", "#,##0")
    calc(ws3, f"E{r}", f"=C{r}-D{r}", "#,##0", bold=True)
    calc(ws3, f"F{r}", f"=IFERROR(E{r}/C{r},0)", "0%", bold=True)
    calc(ws3, f"G{r}", f'=IF(E{r}<0,"خسارة",IF(F{r}<0.15,"هامش ضيق","مقبول"))', "General")
    r += 1
PR_END = r - 1
ws3.conditional_formatting.add(
    f"F{PR_START}:F{PR_END}",
    CellIsRule(operator="lessThan", formula=["0"],
               fill=PatternFill("solid", fgColor="F8D7CE")))
ws3.conditional_formatting.add(
    f"F{PR_START}:F{PR_END}",
    CellIsRule(operator="greaterThanOrEqual", formula=["0.2"],
               fill=PatternFill("solid", fgColor="CFE9D5")))

# --- مصفوفة السعر × الساعات
r = r + 2
label(ws3, f"B{r}", "ج) مصفوفة الهامش: السعر × الساعات", bold=True, color=GREEN, size=11)
ws3[f"B{r}"].fill = PatternFill("solid", fgColor=GREEN_SOFT)
ws3.merge_cells(f"B{r}:G{r}")
r += 1
head(ws3, r, ["B", "C", "D", "E", "F", "G"],
     ["سعر \\ ساعات", "360", "450", "540", "630", "720"])
MX_START = r + 1
r += 1
for p in (2800, 3100, 3400, 3700, 4000):
    label(ws3, f"B{r}", str(p), bold=True)
    for col, h in zip(("C", "D", "E", "F", "G"), (360, 450, 540, 630, 720)):
        calc(ws3, f"{col}{r}",
             f"=IFERROR(({h}*$B{r}+{UAV_REV}-({FIXED_TOTAL}+{VAR_H}*{h}+{UAV_COST}))/"
             f"({h}*$B{r}+{UAV_REV}),0)", "0%")
    r += 1
MX_END = r - 1
ws3.conditional_formatting.add(
    f"C{MX_START}:G{MX_END}",
    CellIsRule(operator="lessThan", formula=["0.1"],
               fill=PatternFill("solid", fgColor="F8D7CE")))
ws3.conditional_formatting.add(
    f"C{MX_START}:G{MX_END}",
    CellIsRule(operator="greaterThanOrEqual", formula=["0.25"],
               fill=PatternFill("solid", fgColor="CFE9D5")))

# =====================================================================
# 4) مسار ثلاث سنوات — مبني على نفس المحرّك، وكل خلية معادلة
# =====================================================================
ws4 = sheet("ثلاث سنوات")
widths(ws4, {"A": 3, "B": 40, "C": 17, "D": 17, "E": 17, "F": 22})

title(ws4, "B2", "مسار ثلاث سنوات — الإيراد والتكلفة والهامش، سنة بسنة")
ws4.merge_cells("B2:F2")
ws4.row_dimensions[2].height = 26

note(ws4, "B3", "كل قيمة هنا معادلة من محرّك هذه الورقة، ما عدا الساعات "
                "والتكاليف الثابتة لكل سنة — فهي قرار أسطول لا معادلة.")
ws4.row_dimensions[3].height = 16

r = 5
head(ws4, r, ["B", "C", "D", "E", "F"], ["البند", "السنة 1", "السنة 2", "السنة 3", "ملاحظة"])
Y0 = r + 1

# صفوف الإدخال (بنية الأسطول لكل سنة) — من model.py
_in_rows = [
    ("عدد الأصول", [1, 2, 3], "#,##0", "مروحيات"),
    ("ساعات الطيران", [u.hours_year for _n, u in M.YEARS], "#,##0", "ساعة/سنة"),
    ("التكاليف الثابتة", [u.f for _n, u in M.YEARS], "#,##0", "$/سنة"),
    ("إيراد المسيّرات", [u.uav_revenue for _n, u in M.YEARS], "#,##0", "$/سنة"),
    ("تكلفة المسيّرات", [u.uav_cost for _n, u in M.YEARS], "#,##0", "$/سنة"),
]

r = Y0
inputs = {}
for name, vals, fmt, unit in _in_rows:
    label(ws4, f"B{r}", name, bold=(name != "عدد الأصول"))
    for col, v in zip(("C", "D", "E"), vals):
        inp(ws4, f"{col}{r}", v, fmt)
    label(ws4, f"F{r}", unit, color=GREY, size=9)
    inputs[name] = r
    r += 1

H_ROW = inputs["ساعات الطيران"]
F_ROW = inputs["التكاليف الثابتة"]
UAVR_ROW = inputs["إيراد المسيّرات"]
UAVC_ROW = inputs["تكلفة المسيّرات"]

# صفوف محسوبة
calc_rows = [
    ("سعر الساعة المعتمد", "price"),
    ("إيراد الطيران", "flight"),
    ("إيراد المسيّرات", "uav"),
    ("إجمالي الإيراد", "rev"),
    ("التكاليف المتغيرة", "var"),
    ("تكلفة المسيّرات", "uavc"),
    ("إجمالي التكلفة", "cost"),
    ("الهامش التشغيلي (EBITDA)", "ebitda"),
    ("نسبة الهامش", "margin"),
    ("التدفق النقدي التراكمي", "cum"),
]
RROW = {}
for name, key in calc_rows:
    RROW[key] = r
    r += 1

UAV_SHARE = 180_000 / 2_016_000      # نسبة إيراد المسيّرات في السنة الأولى
for col in ("C", "D", "E"):
    label(ws4, f"B{RROW['price']}", "سعر الساعة المعتمد")
    calc(ws4, f"{col}{RROW['price']}", f"={PRICE}", "#,##0")
    label(ws4, "F" + str(RROW['price']), "$/ساعة", color=GREY, size=9)

    label(ws4, f"B{RROW['flight']}", "إيراد الطيران")
    calc(ws4, f"{col}{RROW['flight']}", f"={col}{H_ROW}*{col}{RROW['price']}", "#,##0")
    label(ws4, f"F{RROW['flight']}", "$", color=GREY, size=9)

    label(ws4, f"B{RROW['uav']}", "إيراد المسيّرات")
    calc(ws4, f"{col}{RROW['uav']}", f"={col}{UAVR_ROW}", "#,##0")
    label(ws4, f"F{RROW['uav']}", "خط مستقل — من صفوف الإدخال", color=GREY, size=9)

    label(ws4, f"B{RROW['rev']}", "إجمالي الإيراد", bold=True)
    calc(ws4, f"{col}{RROW['rev']}", f"={col}{RROW['flight']}+{col}{RROW['uav']}", "#,##0", bold=True)
    label(ws4, f"F{RROW['rev']}", "$", color=GREY, size=9)

    label(ws4, f"B{RROW['var']}", "التكاليف المتغيرة")
    calc(ws4, f"{col}{RROW['var']}", f"={col}{H_ROW}*{VAR_H}", "#,##0")
    label(ws4, f"F{RROW['var']}", "$", color=GREY, size=9)

    label(ws4, f"B{RROW['uavc']}", "تكلفة المسيّرات")
    calc(ws4, f"{col}{RROW['uavc']}", f"={col}{UAVC_ROW}", "#,##0")
    label(ws4, f"F{RROW['uavc']}", "خط مستقل — من صفوف الإدخال", color=GREY, size=9)

    label(ws4, f"B{RROW['cost']}", "إجمالي التكلفة", bold=True)
    calc(ws4, f"{col}{RROW['cost']}",
         f"={col}{F_ROW}+{col}{RROW['var']}+{col}{RROW['uavc']}", "#,##0", bold=True)
    label(ws4, f"F{RROW['cost']}", "$", color=GREY, size=9)

    label(ws4, f"B{RROW['ebitda']}", "الهامش التشغيلي (EBITDA)", bold=True)
    calc(ws4, f"{col}{RROW['ebitda']}",
         f"={col}{RROW['rev']}-{col}{RROW['cost']}", "#,##0", bold=True)
    label(ws4, f"F{RROW['ebitda']}", "$", color=GREY, size=9)

    label(ws4, f"B{RROW['margin']}", "نسبة الهامش", bold=True)
    calc(ws4, f"{col}{RROW['margin']}",
         f"=IFERROR({col}{RROW['ebitda']}/{col}{RROW['rev']},0)", "0%", bold=True)
    label(ws4, f"F{RROW['margin']}", "%", color=GREY, size=9)

label(ws4, f"B{RROW['cum']}", "التدفق النقدي التراكمي", bold=True)
calc(ws4, f"C{RROW['cum']}", f"=-{CAPEX_TOTAL}+C{RROW['ebitda']}", "#,##0", bold=True)
calc(ws4, f"D{RROW['cum']}", f"=C{RROW['cum']}+D{RROW['ebitda']}", "#,##0", bold=True)
calc(ws4, f"E{RROW['cum']}", f"=D{RROW['cum']}+E{RROW['ebitda']}", "#,##0", bold=True)
label(ws4, f"F{RROW['cum']}", "يبدأ برأس المال بالسالب", color=GREY, size=9)

ws4.conditional_formatting.add(
    f"C{RROW['cum']}:E{RROW['cum']}",
    CellIsRule(operator="lessThan", formula=["0"],
               fill=PatternFill("solid", fgColor="F8D7CE")))
ws4.conditional_formatting.add(
    f"C{RROW['margin']}:E{RROW['margin']}",
    CellIsRule(operator="lessThan", formula=["0"],
               fill=PatternFill("solid", fgColor="F8D7CE")))

# ---- التحقق: مسار السنة = نموذج model.py
r = RROW['cum'] + 2
label(ws4, f"B{r}", "تحقّق آلي: هذه الأرقام يجب أن تطابق النموذج", bold=True, color=GREEN, size=10)
r += 1
head(ws4, r, ["B", "C", "D", "E"], ["المؤشر", "قيمة الورقة", "قيمة النموذج", "الفرق"])
r += 1
for idx, (name, u) in enumerate(M.YEARS):
    col = ("C", "D", "E")[idx]
    label(ws4, f"B{r}", f"EBITDA {name}")
    calc(ws4, f"C{r}", f"={col}{RROW['ebitda']}", "#,##0")
    inp(ws4, f"D{r}", round(u.ebitda), "#,##0")
    calc(ws4, f"E{r}", f"=C{r}-D{r}", "#,##0")
    r += 1

note(ws4, f"B{r+1}",
     "إن ظهر فرق غير صفري أعلاه، فهذا يعني أن أحد صفوف الإدخال (الساعات أو التكاليف الثابتة) "
     "قد عُدّل يدويًا؛ أعد القيمة الأصلية ليعود المسار مطابقًا للمستند.")

ch2 = LineChart()
ch2.title = "الإيراد مقابل التكلفة — ثلاث سنوات"
ch2.y_axis.title = "$"
ch2.add_data(Reference(ws4, min_col=3, max_col=5,
                       min_row=RROW['rev'], max_row=RROW['rev']), titles_from_data=False)
ch2.add_data(Reference(ws4, min_col=3, max_col=5,
                       min_row=RROW['cost'], max_row=RROW['cost']), titles_from_data=False)
ch2.height, ch2.width = 7.5, 16
ws4.add_chart(ch2, f"B{r + 3}")

# =====================================================================
# 5) التدفق النقدي — متى يعود رأس المال؟ (36 شهرًا، مع سيناريو إقلاع)
# =====================================================================
ws6 = sheet("التدفق النقدي")
widths(ws6, {"A": 3, "B": 10, "C": 14, "D": 16, "E": 16, "F": 16, "G": 18, "H": 12})

title(ws6, "B2", "التدفق النقدي الشهري — متى يُستَرد رأس مال المرحلة الأولى؟")
ws6.merge_cells("B2:H2")
ws6.row_dimensions[2].height = 26
note(ws6, "B3", "يبدأ التراكم بسالب رأس المال (من صفحة «الافتراضات»)، ثم يُضاف إليه EBITDA كل شهر. "
                "الشهور الأولى على نسبة إقلاع أقل من الطاقة الكاملة.")
ws6.row_dimensions[3].height = 15

# --- صف مفتاحي: رأس المال والاسترداد
r = 5
label(ws6, f"B{r}", "رأس المال المدفوع مقدّمًا", bold=True)
calc(ws6, f"C{r}", f"={CAPEX_TOTAL}", "#,##0", bold=True)
r += 1
label(ws6, f"B{r}", "شهر الاسترداد", bold=True, color=GREEN)
calc(ws6, f"C{r}",
     f'=IFERROR(MATCH(TRUE,G6:G41>=0,0),"لم يُسترد")', "#,##0", bold=True)
calc(ws6, f"D{r}", f'=IFERROR("الشهر "&C{r},"خارج الأفق")', "General", bold=False)

r += 2
head(ws6, r, ["B", "C", "D", "E", "F", "G", "H"],
     ["الشهر", "الساعات", "الإيراد", "التكلفة", "EBITDA", "التراكمي", "الحالة"])
CS = r + 1

# --- 36 صفًا: 3 سنوات
for m in range(1, 37):
    row = CS + m - 1
    yr = (m - 1) // 12                 # 0,1,2
    ycol = ("C", "D", "E")[yr]
    inr = RROW['price']
    label(ws6, f"B{row}", f"{m}", bold=False)
    # ساعات الشهر من ورقة ثلاث سنوات، مع خفض الأشهر الأولى
    YR = "'ثلاث سنوات'!"
    if yr == 0:
        calc(ws6, f"C{row}",
             f"={YR}{ycol}${H_ROW}/12*IF({m}<={RAMP_M},{RAMP_L},1)", "#,##0")
    else:
        calc(ws6, f"C{row}", f"={YR}{ycol}${H_ROW}/12", "#,##0")
    calc(ws6, f"D{row}",
         f"=C{row}*{YR}{ycol}${RROW['price']}+{YR}{ycol}${RROW['uav']}/12", "#,##0")
    calc(ws6, f"E{row}",
         f"={YR}{ycol}${F_ROW}/12+{VAR_H}*C{row}+{YR}{ycol}${RROW['uavc']}/12", "#,##0")
    calc(ws6, f"F{row}", f"=D{row}-E{row}", "#,##0", bold=True)
    if m == 1:
        calc(ws6, f"G{row}", f"=-{CAPEX_TOTAL}+F{row}", "#,##0", bold=True)
    else:
        calc(ws6, f"G{row}", f"=G{row-1}+F{row}", "#,##0", bold=True)
    calc(ws6, f"H{row}", f'=IF(G{row}<0,"تحت رأس المال","مُسترد")', "General")

CE = CS + 35

ws6.conditional_formatting.add(
    f"G{CS}:G{CE}",
    CellIsRule(operator="lessThan", formula=["0"],
               fill=PatternFill("solid", fgColor="F8D7CE")))
ws6.conditional_formatting.add(
    f"G{CS}:G{CE}",
    CellIsRule(operator="greaterThanOrEqual", formula=["0"],
               fill=PatternFill("solid", fgColor="CFE9D5")))

note(ws6, f"B{CE+2}",
     "الاسترداد محسوب على EBITDA التشغيلي قبل رأس المال العامل والضرائب والاستهلاك. "
     "لتجربة سيناريو أسوأ: قلّل الساعات في «ثلاث سنوات» أو ارفع التكاليف الثابتة، فيتأخر شهر الاسترداد تلقائيًا.")
ws6.row_dimensions[CE + 2].height = 30

ws6.freeze_panes = f"B{CS}"

# =====================================================================
# 6) كيف تستخدم
# =====================================================================
ws5 = sheet("كيف تستخدم")
widths(ws5, {"A": 3, "B": 100})
title(ws5, "B2", "كيف تستخدم هذا الملف")
ws5.merge_cells("B2:B2")
ws5.row_dimensions[2].height = 26

tips = [
    ("", ""),
    ("١. الخلايا الصفراء = إدخال", "هي الوحيدة القابلة للتعديل. كل ما عداها معادلات — لا تُكتب يدويًا."),
    ("٢. ابدأ من صفحة «الافتراضات»", "غيّر سعر الساعة أو الساعات الشهرية أو أي بند تكلفة، ثم انتقل إلى «النتائج»."),
    ("٣. صفحة «الحساسية» تُظهر الأثر فورًا",
     "ثلاثة جداول: أثر الساعات، أثر السعر، ومصفوفة الهامش (السعر × الساعات). "
     "الأخضر = هامش جيد، الأحمر = خسارة أو هامش ضعيف."),
    ("٤. الأرقام الافتراضية مطابقة للمستند",
     "كل قيمة تبدأ منها هي نفس القيمة في ملف PDF. إن غيّرتها، يتغيّر النموذج لا المستند."),
    ("٤ب. صفحة «التدفق النقدي» تجيب على سؤال المستثمر الأول",
     "تبدأ برأس المال بالسالب وتضيف EBITDA كل شهر. خلية «شهر الاسترداد» تتحدّث تلقائيًا "
     "إذا غيّرت أي افتراض. في الأساس الحالي: الاسترداد في الشهر 18."),
    ("٥. ما لا يفعله هذا الملف",
     "لا يحسب رأس المال العامل ولا الضرائب ولا الاستهلاك. "
     "تكاليف التأسيس والتراخيص مشمولة في رأس المال، لكن التمويل والفوائد ليست ضمن النموذج."),
    ("٦. الأرقام استرشادية", "الأسعار والتكاليف تقديرات سوقية لم تصدّقها عروض ملزمة من مزوّدين."),
]
r = 4
for t, d in tips:
    if t:
        label(ws5, f"B{r}", t, bold=True, color=GREEN_DEEP, size=11)
        r += 1
        c = note(ws5, f"B{r}", d)
        c.alignment = Alignment(horizontal="right", vertical="top", wrap_text=True)
        ws5.row_dimensions[r].height = 30
        r += 2
    else:
        r += 1

# =====================================================================
del wb["Sheet"]
wb.active = 0
wb["الافتراضات"].freeze_panes = "B6"

wb.properties.title = "النموذج المالي التفاعلي — الإسناد الجوي في السودان"
wb.properties.creator = "شركة الطيّان — قسم التخطيط والتطوير"
wb.properties.subject = "النسخة 2.0 — مرافق لمقترح الشراكة"

out = os.path.join(ROOT, "Sudan-Air-Support-Financial-Model-v2.xlsx")
wb.save(out)
print("WROTE", out, os.path.getsize(out), "bytes")
print("sheets:", wb.sheetnames)
