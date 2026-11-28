# -*- coding: utf-8 -*-
"""
مولّد المستند: مقترح شراكة استراتيجية وتشغيلية — النسخة الاستثمارية 2.0
Arabic RTL PDF via fpdf2 + HarfBuzz shaping.
"""
import os
from fpdf import FPDF

import model as MODEL

# رأس مال المرحلة التجريبية — مصدره الوحيد النموذج
PHASE1_CAPEX = MODEL.PHASE1_CAPEX
from fpdf.enums import XPos, YPos

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
FONTS = os.path.join(HERE, "fonts")
ASSETS = os.path.join(ROOT, "assets")

# ---------- palette ----------
GREEN_DEEP = (12, 52, 34)
GREEN = (22, 101, 52)
GREEN_MID = (34, 118, 72)
GREEN_SOFT = (226, 242, 230)
SAND = (246, 240, 228)
SAND_LINE = (222, 210, 190)
GOLD = (176, 138, 58)
GOLD_LIGHT = (214, 184, 116)
INK = (26, 34, 30)
GREY = (104, 112, 108)
GREY_LINE = (206, 214, 208)
WHITE = (255, 255, 255)

PW, PH = 210.0, 297.0
M = 17.0
CW = PW - 2 * M          # 176
XR = M + CW              # right edge 193

import json
import re as _re

PAGEMAP_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "pagemap.json")
PAGEMAP = {}
if os.path.exists(PAGEMAP_FILE):
    with open(PAGEMAP_FILE) as _f:
        PAGEMAP = json.load(_f)
NEW_PAGEMAP = {}

# ---------------------------------------------------------------- recorder
BLOCKS = []          # ordered content log, mirrored into the DOCX build


def rec(kind, **kw):
    BLOCKS.append(dict(kind=kind, **kw))


def ar(t, wide=True):
    """
    Bidi safety helper.
    wide=True  -> numeric ranges become "من X إلى Y" (safe inside wide cells)
    wide=False -> keep the compact dash form, which fpdf/HarfBuzz shapes correctly
    """
    if not isinstance(t, str):
        return t
    t = t.replace("٪", "%")
    if not wide:
        return t

    def _range(m):
        return f"من {m.group(1)} إلى {m.group(2)}"

    t = _re.sub(r"(?<![\d])(\d[\d,\.]*)\s*[–—]\s*(\d[\d,\.]*)(?![\d])", _range, t)
    t = _re.sub(r"(?<![\d\w])(\d[\d,\.]{0,7})\s*-\s*(\d[\d,\.]{0,7})(?![\d\w])", _range, t)
    return t


class Doc(FPDF):
    def __init__(self):
        super().__init__(orientation="P", unit="mm", format="A4")
        self.set_auto_page_break(True, margin=19)
        self.set_margins(M, 21, M)
        self.set_text_shaping(True)
        self.alias_nb_pages()
        for name, style, f in [
            ("Cairo", "", "Cairo-Regular.ttf"),
            ("CairoB", "", "Cairo-Bold.ttf"),
            ("CairoK", "", "Cairo-Black.ttf"),
        ]:
            self.add_font(name, style, os.path.join(FONTS, f))
        self.cover_mode = False
        self.cover_pages = set()
        self._mute = False
        self.section_label = ""
        self.sec_no = 0

    def add_page(self, *a, **kw):
        if self.page > 0:
            rec("pagebreak")
        return super().add_page(*a, **kw)

    # ---------- chrome ----------
    def header(self):
        if self.cover_mode or self.page_no() in self.cover_pages:
            return
        self.set_draw_color(*GREY_LINE)
        self.set_line_width(0.25)
        y = 13.0
        self.set_font("Cairo", size=7.6)
        self.set_text_color(*GREY)
        self.set_xy(M, y - 3.4)
        self.cell(CW, 5, f"شركة الطيّان  ·  {self.section_label}", align="R")
        self.set_draw_color(*GOLD)
        self.set_line_width(0.45)
        self.line(XR - 26, y + 2.2, XR, y + 2.2)
        self.set_draw_color(*GREY_LINE)
        self.set_line_width(0.25)
        self.line(M, y + 2.2, XR - 28, y + 2.2)
        self.set_y(21)

    def footer(self):
        if self.cover_mode or self.page_no() in self.cover_pages:
            return
        self.set_y(-14)
        self.set_draw_color(*GREY_LINE)
        self.set_line_width(0.25)
        self.line(M, self.get_y(), XR, self.get_y())
        self.set_font("Cairo", size=7)
        self.set_text_color(*GREY)
        self.set_xy(M, self.get_y() + 1.6)
        self.cell(CW * 0.5, 4, "سري — للاستخدام الداخلي وأغراض التفاوض", align="R")
        self.set_xy(M, self.get_y())
        self.cell(CW * 0.5, 4, f"{self.page_no()} / {self.pages_count}", align="L")

    # ---------- primitives ----------
    def txt(self, txt, size=10.5, color=INK, font="Cairo", lh=6.4, before=0, after=0,
          align="R", w=None, x=None):
        if before:
            self.ln(before)
        if font != "CairoK" and not getattr(self, "_mute", False):
            rec("p", text=txt, size=size, bold=(font == "CairoB"),
                color=("grey" if color == GREY else "green" if color == GREEN_DEEP else "ink"),
                align=align)
        self.set_font(font, size=size)
        self.set_text_color(*color)
        ww = w if w is not None else CW
        xx = x if x is not None else M
        self.set_x(xx)
        self.multi_cell(ww, lh, ar(txt), align=align, new_x=XPos.LEFT, new_y=YPos.NEXT)
        if after:
            self.ln(after)

    def para(self, txt, size=10.2, lh=6.5, color=INK, after=2.4, font="Cairo",
             w=None, x=None, align="R"):
        self.txt(txt, size=size, color=color, font=font, lh=lh, after=after, align=align,
               w=w, x=x)

    def bullets(self, items, size=10.2, lh=6.3, gap=1.3, color=INK):
        rec("bullets", items=list(items))
        for it in items:
            y0 = self.get_y()
            self.set_fill_color(*GOLD)
            self.ellipse(XR - 2.0, y0 + 2.35, 1.55, 1.55, style="F")
            self.set_x(M)
            self.set_font("Cairo", size=size)
            self.set_text_color(*color)
            self.multi_cell(CW - 6.5, lh, ar(it), align="R", new_x=XPos.LEFT, new_y=YPos.NEXT)
            self.ln(gap)

    def section(self, title, number=None, kicker=None):
        """Big section opener."""
        if self.get_y() > 235:
            self.add_page()
        y = self.get_y()
        self.sec_no = number if number is not None else self.sec_no + 1
        NEW_PAGEMAP[str(self.sec_no)] = self.page_no()
        rec("section", num=f"{self.sec_no:02d}", title=title)
        self.set_fill_color(*GREEN_DEEP)
        self.rect(M, y, CW, 17.5, style="F")
        self.set_fill_color(*GOLD)
        self.rect(XR - 2.6, y, 2.6, 17.5, style="F")
        self.set_text_color(*WHITE)
        self.set_font("CairoK", size=17)
        self.set_xy(M + 6, y + 2.9)
        self.cell(CW - 26, 10, ar(title), align="R")
        # number badge
        self.set_fill_color(*WHITE)
        self.rect(M + 5.0, y + 4.4, 14.0, 8.7, style="F")
        self.set_text_color(*GREEN_DEEP)
        self.set_font("CairoK", size=11.5)
        self.set_xy(M + 5.0, y + 5.5)
        self.cell(14.0, 6, f"{self.sec_no:02d}", align="C")
        self.set_y(y + 21.5)
        if kicker:
            self.txt(kicker, size=9.2, color=GREY, font="Cairo", lh=5.6, after=2.6)

    def sub(self, txt, size=11.6, color=GREEN_DEEP, before=3.0, after=1.6, keep=None):
        """keep: عدد الأسطر التقريبي الذي يجب أن يبقى مع العنوان على نفس الصفحة"""
        if keep and self.get_y() + 7.0 + keep > PH - 26:
            self.add_page()
            before = 0
        rec("h2", text=txt)
        self._mute = True
        self.txt(txt, size=size, color=color, font="CairoB", lh=7.0, before=before, after=after)
        self._mute = False

    def rule(self, after=3.2, color=GREY_LINE, width=0.3):
        self.set_draw_color(*color)
        self.set_line_width(width)
        y = self.get_y()
        self.line(M, y, XR, y)
        self.ln(after)

    def callout(self, title, body, fill=GREEN_SOFT, bar=GOLD, title_color=GREEN_DEEP):
        rec("callout", title=title, body=body)
        pad = 4.6
        self.set_font("Cairo", size=9.4)
        bh = 0
        if body:
            bh = len(self.multi_cell(CW - 2 * pad - 4, 5.5, body, split_only=True)) * 5.5
        th = 0
        if title:
            self.set_font("CairoB", size=9.9)
            th = len(self.multi_cell(CW - 2 * pad - 4, 5.8, title, split_only=True)) * 5.8 + 1.4
        total = th + bh + 2 * pad
        y = self.get_y()
        if y + total > PH - 26:
            self.add_page()
            y = self.get_y()
        self.set_fill_color(*fill)
        self.rect(M + 3.5, y, CW - 3.5, total, style="F")
        self.set_fill_color(*bar)
        self.rect(XR - 1.8, y, 1.8, total, style="F")
        yy = y + pad
        if title:
            self.set_font("CairoB", size=9.9)
            self.set_text_color(*title_color)
            self.set_xy(M + pad, yy)
            self.multi_cell(CW - 2 * pad - 4, 5.8, ar(title), align="R")
            yy = self.get_y() + 1.4
        if body:
            self.set_font("Cairo", size=9.4)
            self.set_text_color(*INK)
            self.set_xy(M + pad, yy)
            self.multi_cell(CW - 2 * pad - 4, 5.5, ar(body), align="R")
        self.set_y(y + total + 4.2)

    def kpi_row(self, cards, gap=3.2, height=28.0):
        rec("kpis", cards=[list(c) for c in cards])
        n = len(cards)
        w = (CW - gap * (n - 1)) / n
        y = self.get_y()
        if y + height > PH - 28:
            self.add_page()
            y = self.get_y()
        x = XR - w
        for i, (big, label, note) in enumerate(cards):
            self.set_fill_color(*GREEN_SOFT)
            self.rect(x, y, w, height, style="F")
            self.set_fill_color(*GOLD)
            self.rect(x + 2.2, y, w - 4.4, 1.1, style="F")
            self.set_text_color(*GREEN)
            self.set_font("CairoK", size=15.5)
            self.set_xy(x, y + 4.0)
            self.cell(w, 8.2, ar(big), align="C")
            self.set_text_color(*GREEN_DEEP)
            self.set_font("CairoB", size=7.9)
            self.set_xy(x, y + 12.4)
            self.multi_cell(w, 4.3, ar(label), align="C")
            if note:
                self.set_text_color(*GREY)
                self.set_font("Cairo", size=6.8)
                ny = max(self.get_y() + 0.6, y + 19.2)
                self.set_xy(x, ny)
                self.multi_cell(w, 3.7, ar(note), align="C")
            x -= (w + gap)
        self.set_y(y + height + 4.6)

    # ---------- table ----------
    def table(self, headers, rows, widths, fs=8.6, hfs=8.6, lh=4.5, pad_x=2.0,
              head_h=8.4, zebra=True, center_cols=(), bold_first=False,
              row_fill=None):
        assert abs(sum(widths) - CW) < 0.6, (sum(widths), CW)
        rec("table", headers=list(headers), rows=[[str(c) for c in r] for r in rows],
            center=list(center_cols), bold_first=bold_first, widths=list(widths))
        x_right = XR

        def draw_head():
            y = self.get_y()
            self.set_fill_color(*GREEN_DEEP)
            self.rect(M, y, CW, head_h, style="F")
            self.set_text_color(*WHITE)
            self.set_font("CairoB", size=hfs)
            xx = x_right
            for hd, w in zip(headers, widths):
                xx -= w
                self.set_xy(xx, y + (head_h - lh) / 2 - 0.3)
                self.cell(w, lh, ar(hd), align="C")
            self.set_y(y + head_h)

        # امنع انقسام الجداول القصيرة: احسب الارتفاع الكامل مقدّمًا
        def _est_height():
            total = head_h
            for row in rows:
                hh = []
                for cell, w in zip(row, widths):
                    self.set_font("Cairo", size=fs)
                    hh.append(max(1, len(self.multi_cell(w - 2 * pad_x, lh, ar(str(cell)),
                                                         split_only=True))) * lh)
                total += max(hh) + 3.4
            return total

        if len(rows) <= 8:
            need = _est_height()
            if self.get_y() + need > PH - 24:
                self.add_page()
        elif self.get_y() + head_h + 12 > PH - 24:
            self.add_page()
        draw_head()

        for ri, row in enumerate(rows):
            # measure
            heights = []
            for ci, (cell, w) in enumerate(zip(row, widths)):
                self.set_font("CairoB" if (bold_first and ci == 0) else "Cairo", size=fs)
                inner = w - 2 * pad_x
                lines = self.multi_cell(inner, lh, ar(str(cell), wide=(w >= 34)), split_only=True)
                heights.append(max(1, len(lines)) * lh)
            rh = max(heights) + 3.4
            if self.get_y() + rh > PH - 24:
                self.add_page()
                draw_head()
            y = self.get_y()
            fill = None
            if row_fill and ri in row_fill:
                fill = row_fill[ri]
            elif zebra and ri % 2 == 1:
                fill = (247, 250, 247)
            if fill:
                self.set_fill_color(*fill)
                self.rect(M, y, CW, rh, style="F")
            self.set_draw_color(*GREY_LINE)
            self.set_line_width(0.2)
            self.line(M, y + rh, XR, y + rh)
            xx = x_right
            for ci, (cell, w) in enumerate(zip(row, widths)):
                xx -= w
                self.set_text_color(*INK)
                self.set_font("CairoB" if (bold_first and ci == 0) else "Cairo", size=fs)
                al = "C" if ci in center_cols else "R"
                if al == "C":
                    self.set_xy(xx, y + 1.7)
                    self.multi_cell(w, lh, ar(str(cell), wide=(w >= 34)), align="C")
                else:
                    self.set_xy(xx + pad_x, y + 1.7)
                    self.multi_cell(w - 2 * pad_x, lh, ar(str(cell), wide=(w >= 34)), align="R")
            self.set_y(y + rh)
        self.set_draw_color(*GREEN_DEEP)
        self.set_line_width(0.4)
        yy = self.get_y()
        self.line(M, yy, XR, yy)
        self.ln(4.6)


# =====================================================================
def _body_needed(space_needed):
    """If the caller already started a fresh page, skip the auto page break."""
    if d.get_y() > 21 + (space_needed or 0) * 0.30:
        d.add_page()


def pagebreak():
    rec("pagebreak")


def part(txt, size=8.0, kicker=""):
    """Sub-document divider (used for annexes) — not a numbered section."""
    if d.get_y() > 40:
        d.add_page()
    y = d.get_y()
    d.set_fill_color(*GREEN)
    d.rect(M, y, CW, 13.0, style="F")
    d.set_fill_color(*GOLD)
    d.rect(XR - 2.2, y, 2.2, 13.0, style="F")
    d.set_text_color(*WHITE)
    d.set_font("CairoB", size=13.5)
    d.set_xy(M + 6, y + 3.1)
    d.cell(CW - 24, 7, ar(txt), align="R")
    d.set_y(y + 17.0)
    if kicker:
        d.para(kicker, size=8.4, lh=5.2, color=GREY, after=2.2)


d = Doc()

# ---------------------------------------------------------------------
# 1. COVER
# ---------------------------------------------------------------------
d.cover_mode = True
d.set_auto_page_break(False)
d.add_page()
d.cover_pages.add(d.page_no())
rec("cover",
    org="شركة الطيّان  ·  قسم التخطيط والتطوير",
    kicker="مقترح شراكة استراتيجية وتشغيلية",
    title="الإسناد الجوي لقطاعي المعادن والطاقة والنفط في السودان",
    tagline="منظومة إسناد واحدة تخدم الأصول الممتدة خارج شبكة الطرق المعبّدة.",
    meta=[("النسخة", "2.0 — للمناقشة"), ("التاريخ", "نوفمبر 2026"),
          ("الحالة", "استثمارية · داخلية"), ("مُقدَّم إلى", "مجلس الإدارة")])
d.image(os.path.join(ASSETS, "cover_bg.jpg"), x=0, y=0, w=PW, h=PH)

d.set_draw_color(*GOLD)
d.set_line_width(0.9)
d.line(M, 34, M + 26, 34)

d.set_text_color(*GOLD_LIGHT)
d.set_font("CairoB", size=10)
d.set_xy(M, 38)
d.cell(CW, 6, "شركة الطيّان  ·  قسم التخطيط والتطوير", align="R")

d.set_text_color(*WHITE)
d.set_font("CairoB", size=12)
d.set_xy(M, 52)
d.cell(CW, 8, "مقترح شراكة استراتيجية وتشغيلية", align="R")

d.set_font("CairoK", size=31)
d.set_xy(M, 62)
d.multi_cell(CW, 15.5, "الإسناد الجوي لقطاعي المعادن والطاقة والنفط في السودان", align="R")

d.set_fill_color(*GOLD)
d.rect(XR - 60, 96, 60, 1.6, style="F")

d.set_text_color(*WHITE)
d.set_font("Cairo", size=11.2)
d.set_xy(M, 103)
d.multi_cell(CW - 30, 7.2,
             "منظومة إسناد واحدة تخدم الأصول الممتدة خارج شبكة الطرق المعبّدة.",
             align="R")

# bottom block
by = PH - 86

d.set_draw_color(*GOLD)
d.set_line_width(0.7)
d.line(M, by + 10, XR, by + 10)

d.set_text_color(*WHITE)
d.set_font("CairoB", size=9.6)
cols = [
    ("النسخة", "2.0 — للمناقشة"),
    ("التاريخ", "نوفمبر 2026"),
    ("الحالة", "استثمارية · داخلية"),
    ("مُقدَّم إلى", "مجلس الإدارة"),
]
cw4 = CW / 4
x = XR
for lab, val in cols:
    x -= cw4
    d.set_font("Cairo", size=7.6)
    d.set_text_color(*GOLD_LIGHT)
    d.set_xy(x, by + 17)
    d.cell(cw4, 5, lab, align="R")
    d.set_font("CairoB", size=9.4)
    d.set_text_color(*WHITE)
    d.set_xy(x, by + 22.4)
    d.cell(cw4, 5.5, val, align="R")

d.set_draw_color(*GOLD)
d.set_line_width(0.4)
d.line(M, PH - 19, XR, PH - 19)
d.set_font("Cairo", size=7.2)
d.set_text_color(198, 210, 200)
d.set_xy(M, PH - 15.5)
d.cell(CW, 5, "سري · النسخة 2.0 · نوفمبر 2026", align="C")
d.cover_mode = False
d.set_auto_page_break(True, margin=19)

# ---------------------------------------------------------------------
# 2. DOCUMENT CONTROL + CONTENTS
# ---------------------------------------------------------------------
d.section_label = "بيانات المستند"
d.add_page()
d.set_y(21)
rec("h1", text="بيانات المستند والمحتويات")
d.txt("بيانات المستند والمحتويات", size=19, color=GREEN_DEEP, font="CairoK", lh=10, after=1.0)
d.rule(after=4.0)

d.table(
    ["البند", "التفصيل"],
    [
        ["عنوان الوثيقة", "مقترح شراكة استراتيجية وتشغيلية للإسناد الجوي لقطاعي المعادن والطاقة والنفط"],
        ["النسخة", "2.0 — النسخة الاستثمارية (تُلغي وتعوّض النسخة 1.0)"],
        ["التاريخ", "نوفمبر 2026"],
        ["أُعدّت بواسطة", "قسم التخطيط والتطوير — شركة الطيّان"],
        ["الجهة المستهدفة", "مجلس الإدارة / الإدارة العامة / لجنة الاستثمار"],
        ["الغرض", "طلب تفويض لتنفيذ المرحلة التجريبية والتفاوض التعاقدي"],
        ["التصنيف", "سري — للاستخدام الداخلي وأغراض التفاوض"],
    ],
    [46, 130], fs=9.0, bold_first=True,
)

d.sub("ملاحظة جوهرية على هذه النسخة", before=2.0, after=1.2)
d.para(
    "النسخة الأولى من هذا المقترح قدّمت فكرة سليمة، لكنها جاءت بلا أرقام اقتصادية ولا خارطة تراخيص ولا سجل مخاطر. "
    "هذه النسخة تحتفظ بالفكرة وتضيف ما تحتاجه لجنة الاستثمار لتقرر: من يدفع، وكم، ومن يتحمّل المسؤولية، وما الذي قد يُفشل المشروع.",
    size=9.6, lh=6.0, color=INK, after=3.6)

d.callout(
    "حدود هذه الوثيقة — تُقرأ قبل أي رقم",
    "جميع الأرقام الاقتصادية الواردة هنا استرشادية، بُنيت على متوسطات سوقية وأسعار ساعة طيران معلنة، ولم تُثبَّت بعد بعروض أسعار ملزمة. "
    "لا توجد عقود موقّعة أو خطابات نيّة حتى تاريخ هذه الوثيقة. الهدف من هذه النسخة هو إثبات جدوى النموذج وترتيب أولويات التنفيذ، لا اعتماد ميزانية نهائية.",
    fill=SAND, bar=GOLD)

d.sub("محتويات الوثيقة", before=1.0, after=1.6)
toc = [
    ("01", "الملخص التنفيذي", PAGEMAP.get("1", "")),
    ("02", "لماذا الآن — السياق ونافذة الفرصة", PAGEMAP.get("2", "")),
    ("03", "السوق المستهدف وشرائح العملاء", PAGEMAP.get("3", "")),
    ("04", "الأسطول — من المتطلب إلى المنصة", PAGEMAP.get("4", "")),
    ("05", "حزم الخدمات والتسعير الاسترشادي", PAGEMAP.get("5", "")),
    ("06", "النموذج الاقتصادي ونقطة التعادل", PAGEMAP.get("6", "")),
    ("07", "خارطة التراخيص والامتثال", PAGEMAP.get("7", "")),
    ("08", "النموذج التشغيلي وهيكل التعاقد", PAGEMAP.get("8", "")),
    ("09", "سجل المخاطر وتدابير التخفيف", PAGEMAP.get("9", "")),
    ("10", "خطة التنفيذ والجدول الزمني", PAGEMAP.get("10", "")),
    ("11", "مؤشرات الأداء والحوكمة", PAGEMAP.get("11", "")),
    ("12", "المطلوب من الإدارة", PAGEMAP.get("12", "")),
    ("", "الملاحق", PAGEMAP.get("annex", "")),
]
rec("toc", title="محتويات الوثيقة",
    items=[(n, t, (str(PAGEMAP.get(str(int(n)), "")) if n else str(PAGEMAP.get("annex", ""))))
           for n, t, _ in toc])

_ty = d.get_y()
cw2 = CW / 2 - 4
for i, (no, title, pg) in enumerate(toc):
    col = i % 2
    if col == 0 and i:
        _ty += 8.6
    x = XR - cw2 if col == 0 else M
    yy = _ty
    d.set_font("CairoB", size=9.0)
    d.set_text_color(*GREEN)
    d.set_xy(x + cw2 - 9, yy)
    d.cell(9, 6, no, align="R")
    d.set_font("Cairo", size=9.0)
    d.set_text_color(*INK)
    d.set_xy(x, yy)
    d.cell(cw2 - 10, 6, title, align="R")
    d.set_draw_color(*GREY_LINE)
    d.set_line_width(0.2)
    d.line(x + 12, yy + 5.4, x + cw2 - 12, yy + 5.4)
    if str(pg).strip():
        d.set_font("Cairo", size=8.4)
        d.set_text_color(*GREY)
        d.set_xy(x + 2, yy)
        d.cell(9, 6, str(pg), align="C")

# كتلة الفهرس يجب ألّا تُقطع: منع التمدد إلى أسفل الصفحة بعد العمود الأخير
d.set_y(max(_ty + 8.6, d.get_y()))

# ---- صفحة الشرح: ما الذي تغيّر، وكيف تُقرأ هذه النسخة
d.add_page()
d.set_y(21)
d.sub("ما الذي تغيّر فعليًا بين النسخة الأولى وهذه النسخة", before=0.0, after=1.2)
d.table(
    ["البعد", "النسخة 1.0", "النسخة 2.0"],
    [
        ["النموذج الاقتصادي", "غير موجود", "تكلفة ساعة كاملة + تعادل + حساسية سعر وحجم"],
        ["رأس المال والاسترداد", "غير محدد", f"{MODEL.mn(MODEL.PHASE1_CAPEX)} م$ ببنودها، واسترداد في الشهر {MODEL.PAYBACK}"],
        ["المخاطر", "غير مذكورة", "8 مخاطر بإجراء تخفيف ومؤشر إنذار مبكر"],
        ["التراخيص", "إشارة عابرة", "8 بوابات + مسار تشغيل بديل قبل الـAOC"],
        ["الهيكل التعاقدي", "غير محدد", "ساعات دنيا وسقوف تعرض و8 بنود حماية"],
        ["الحوكمة والتقارير", "غير مذكورة", "مستويات قرار + 7 مؤشرات + تقارير دورية"],
        ["قابلية الاستخدام", "PDF ثابت", "PDF + Word + نموذج مالي تفاعلي"],
    ],
    [40, 44, 92], fs=8.3, hfs=8.2, lh=4.3, bold_first=True)
d.sub("لماذا بدأنا من التأمين تحديدًا — البيانات التي غيّرت الترتيب", before=1.6, after=1.1)
d.para(
    "في النسخة الأولى كان التأمين بندًا هامشيًا. بعد مراجعة سوق التأمين الإقليمي أصبح البند الأول في ترتيب المخاطر، "
    "لأن تغطية «مخاطر الحرب» على الأصول الجوية في السودان لم تُعَد تسعيرها على أساس إقليمي، بل أصبحت تُكتب "
    "على أساس رحلة برحلة، وبأقساط تختلف بأضعاف بين وسيط وآخر. هذا يعني أن أول ما يجب تثبيته ليس الأصل، بل السعر والتغطية.",
    size=9.8, lh=6.2, after=2.4)

d.table(
    ["المتغيّر الذي تغيّر", "الأثر على القرار", "ما فعلناه في هذه النسخة"],
    [
        ["تسعير مخاطر الحرب", "قسط سنوي متغيّر قد يبتلع الهامش إذا لم يُثبَّت قبل الالتزام بالأصل",
         "التأمين بند مستقل في التكلفة الثابتة، وتسعير ملزم من ثلاثة وسطاء قبل أي التزام"],
        ["إعادة فتح المجال الجوي", "بيئة تشغيل ممكنة قانونيًا بعد ثلاث سنوات إغلاق",
         "المسار البديل تحت شهادة مشغّل قائم أصبح قابلًا للتنفيذ الآن لا لاحقًا"],
        ["هبوط إنتاج النفط", "حقول تعمل بجزء من طاقتها، وطلب على فرق متنقلة سريعة",
         "الأولوية لخدمات الإخلاء والاستجابة الطارئة والمسح، لا للنقل الثقيل"],
    ],
    [46, 64, 66], fs=7.9, hfs=7.9, lh=4.2, bold_first=True)

d.sub("كيف تُقرأ هذه الوثيقة في عشر دقائق", before=1.8, after=1.2)
d.table(
    ["الوقت", "ما تقرأه", "السؤال الذي يجيب عنه"],
    [
        ["3 دقائق", "الملخص التنفيذي (01) وبطاقة القرار (12)", "هل المشروع يستحق المتابعة، وما المطلوب مني اليوم؟"],
        ["3 دقائق", "النموذج الاقتصادي (06) ورأس المال والاسترداد", "كم يكسب، وكم يستهلك من نقد، ومتى يعود؟"],
        ["2 دقيقتان", "سجل المخاطر (09) وخارطة التراخيص (07)", "ما الذي قد يُفشله، وما الذي قد يوقفه إداريًا؟"],
        ["دقيقتان", "الملحق ج — أسئلة لجنة الاستثمار", "ما سأسأل عنه، وهل توجد إجابة جاهزة؟"],
    ],
    [24, 68, 84], fs=8.3, hfs=8.2, lh=4.3, bold_first=True)

d.callout(
    "قاعدة التعامل مع الأرقام في هذه الوثيقة",
    "كل رقم اقتصادي يُشتق من محرّك واحد، ولا يُنسخ يدويًا من جدول إلى آخر. لذلك لا يوجد جدولان "
    "يتناقضان في هذه النسخة؛ وإن تغيّر افتراض واحد، تتغيّر كل الجداول معًا. النموذج المالي التفاعلي "
    "المرافق يسمح باختبار ذلك أمام اللجنة مباشرة، لا بتصديقنا.",
    fill=GREEN_SOFT, bar=GREEN)

# ---------------------------------------------------------------------
# 3. EXECUTIVE SUMMARY
# ---------------------------------------------------------------------
d.section_label = "الملخص التنفيذي"
d.add_page()
d.set_y(21)
d.section("الملخص التنفيذي", 1)

d.para(
    "هذا المقترح لا يبيع طائرة. يبيع وقتًا تشغيليًا موثوقًا في بيئة لا يوجد فيها بديل بري مضمون، "
    "لعملاء يخسرون مالًا حقيقيًا كل يوم يتوقف فيه أصل من أصولهم أو يتأخر فيه فريق إصلاح.",
    size=10.6, lh=6.8, after=3.4)

d.sub("الفكرة في أربعة أسطر", before=1.0)
d.bullets([
    "منظومة إسناد جوي واحدة تجمع ثلاث منصات بأدوار اقتصادية مختلفة: مسيّرة للمسح المتكرر رخيص التكلفة، مروحية خفيفة للاستجابة السريعة، ومروحية متوسطة للحمولة والإخلاء.",
    "العميل ليس «السوق»، بل جهات محددة قابلة للتسمية: شركات امتياز منتجة، مشغلو شبكات وخطوط أنابيب، ووكالات إنسانية ودولية تشتري بالدولار.",
    "البدء بأصل مستأجر واحد ومرحلة تجريبية محدودة، لا بشراء أسطول. لا التزام رأسمالي كبير قبل إثبات الطلب.",
    "الإيراد تعاقدي متكرر بساعات دنيا مضمونة، لا رحلات متفرقة تُسوَّق رحلة برحلة.",
])

d.kpi_row([
    (MODEL.mn(PHASE1_CAPEX) + " م$", "رأس مال المرحلة الأولى", "تشمل وديعة الإيجار والطاقم والمسيّرات"),
    ("540", "ساعة طيران سنويًا", "طائرة واحدة عند النضج"),
    (MODEL.pc(MODEL.BASE.margin), "هامش تشغيلي عند 45 ساعة", f"نقطة التعادل {MODEL.BE/12:.0f} ساعة/شهر"),
    ("6–9", "أشهر للانطلاق", "بمسار التشغيل البديل"),
])

d.sub("ما نطلبه من الإدارة", before=1.4)
d.table(
    ["#", "الطلب", "المخرَج", "التوقيت"],
    [
        ["1", "تفويض إعداد دراسة جدوى تفصيلية وتسعير ملزم", "نموذج مالي مكتمل + عروض أسعار موردين", "30 يومًا"],
        ["2", "تفويض التواصل الرسمي مع عميلين مستهدفين", "خطابا نيّة غير ملزمين", "60 يومًا"],
        ["3", "تفويض بدء إجراءات ما قبل الترخيص مع هيئة الطيران المدني", "ملف AOC مفتوح + مسار زمني مؤكد", "45 يومًا"],
        ["4", "تشكيل فريق مشروع مشترك مع مجموعة صافات", "مذكرة تفاهم فنية", "30 يومًا"],
        ["5", "اعتماد سقف إنفاق استكشافي", "2% من رأس مال المرحلة الأولى", "فوري"],
    ],
    [10, 74, 60, 32], fs=8.5, hfs=8.3, center_cols=(0, 3), bold_first=False)

d.callout(
    "الحكم بلغة واحدة",
    "الفكرة تستحق المتابعة، والمستند السابق لم يكن كافيًا لعرضها. هذه النسخة تُغلق الفجوة في الأرقام والمخاطر والتراخيص، "
    "لكنها لا تُغلق الفجوة الأهم: غياب عميل واحد موقّع. الطلب رقم 2 أعلاه هو البند الذي يستحق الأولوية على كل ما سواه.",
    fill=GREEN_SOFT, bar=GREEN)

# ---------------------------------------------------------------------
# 4. WHY NOW
# ---------------------------------------------------------------------
d.section_label = "لماذا الآن"
d.add_page()
d.set_y(21)
d.section("لماذا الآن — السياق ونافذة الفرصة", 2)

d.para(
    "كل مقترح استثماري يُقاس بسؤال واحد: لماذا الآن، وليس قبل ثلاث سنوات أو بعد ثلاث؟ في السودان، الجواب مبني على "
    "إعادة تشكيل حقيقية في قطاع الطيران وإنتاج الطاقة، لا على تقديرات تفاؤلية.",
    size=10.2, lh=6.5, after=3.0)

d.kpi_row([
    ("70.15 طن", "إنتاج الذهب في 2025", "113% من المستهدف"),
    ("162", "شركة استكشاف", "على 164 ألف كم²"),
    ("1.8 م$", "عائدات قطاع الذهب", "حصيلة 2025"),
    ("نحو 21 ألف", "برميل نفط يوميًا", "مقابل 71 ألفًا في 2023"),
])

d.sub("ثلاث قوى تخلق الطلب في وقت واحد", before=1.0)
d.table(
    ["القوة", "الأثر على الطلب", "الدليل"],
    [
        ["عودة الحركة الجوية", "إعادة فتح المجال الجوي والخرطوم أمام الحركة الدولية بعد إغلاق استمر نحو ثلاث سنوات، "
                              "وعودة ناقلات دولية إلى بورتسودان والخرطوم. البيئة التشغيلية أصبحت ممكنة قانونيًا وتأمينيًا.",
         "إعادة الفتح 2026، وخسائر تجاوزت مليار دولار من رسوم العبور"],
        ["انهيار إنتاج النفط", "هبوط الإنتاج إلى نحو 21 ألف برميل يوميًا في 2026 مقابل 71 ألفًا في 2023 يعني أن الحقول "
                              "تعمل بجزء صغير من طاقتها. الاستعادة تحتاج فرقًا متنقلة وسريعة، لا قوافل برية.",
         "بيانات 2026 — أدنى مستوى في سنوات"],
        ["رقم قياسي في التعدين", "70.15 طنًا من الذهب و162 شركة استكشاف تعمل على مساحة شاسعة تعني طلبًا دائمًا على المسح "
                                 "الجوي والنقل والإخلاء الطبي في مواقع لا تصلها الطرق.",
         "تقرير الشركة السودانية للموارد المعدنية 2025"],
    ],
    [34, 86, 56], fs=8.4, hfs=8.3, bold_first=True)

d.sub("نافذة الفرصة: 12 إلى 24 شهرًا", before=1.0)
d.para(
    "المشغلون المحليون خرجوا من الحرب بأساطيل منهكة أو مدمرة، وقدرة صيانة محدودة، ورأس مال شحيح. المشغلون الإقليميون "
    "لم يعودوا بعد. هذه الفجوة ليست دائمة: من يبني القدرة والتراخيص والعلاقة التعاقدية الآن، يجد نفسه في موقع المزوّد "
    "المعتمد حين يعود السوق إلى طبيعته. ومن ينتظر «استقرار الأوضاع» يدخل السوق بعد أن يكون قد تم تقسيمه.",
    size=10.0, lh=6.4, after=3.2)

d.callout(
    "المخاطرة الحقيقية ليست الدخول، بل الدخول متأخرًا أو الدخول بلا عميل",
    "التوقيت يخدمنا اليوم لأن المنافسة في أدنى مستوياتها والقدرة على حجز الساعات في أعلى مستوياتها. "
    "لكن التوقيت وحده لا يكفي: الدخول بلا عقد مبدئي هو تحويل نافذة فرصة إلى التزام تشغيلي بلا إيراد.",
    fill=SAND, bar=GOLD)

d.set_font("Cairo", size=7.4)
d.set_text_color(*GREY)
d.multi_cell(CW, 4.6,
             "المصادر: الشركة السودانية للموارد المعدنية (بيانات 2025) · تقارير إنتاج النفط 2026 · تقارير إعادة فتح المجال الجوي السوداني 2026.",
             align="R")

# ---------------------------------------------------------------------
# 5. MARKET SEGMENTS
# ---------------------------------------------------------------------
d.section_label = "السوق المستهدف"
d.add_page()
d.set_y(21)
d.section("السوق المستهدف وشرائح العملاء", 3)

d.para(
    "أكبر خطأ يمكن أن يقع فيه هذا المشروع هو اعتبار «قطاع الطاقة والتعدين» عميلًا واحدًا. القطاع أربع شرائح مختلفة "
    "في القدرة على الدفع، وفي دورة الشراء، وفي الحساسية الأمنية. كل شريحة تحتاج عرضًا وسعرًا ولغة مختلفة.",
    size=10.2, lh=6.5, after=3.0)

d.table(
    ["الشريحة", "الحجم التقديري", "القدرة على الدفع", "دورة الشراء", "الأولوية"],
    [
        ["شركات الامتياز المنتجة", "30 شركة منتجة", "عالية — دولارية", "3–6 أشهر", "1"],
        ["مشغلو النفط والأنابيب", "عدد محدود، عقود طويلة", "عالية — دولارية", "6–12 شهرًا", "1"],
        ["شركات الاستكشاف", "162 شركة", "متوسطة ومتفاوتة", "1–3 أشهر", "2"],
        ["الوكالات الإنسانية والدولية", "أكبر مشترٍ منفرد", "الأعلى انتظامًا", "3–9 أشهر + تدقيق", "2"],
        ["الجهات الحكومية والوزارات", "وزارة الطاقة، الكهرباء", "منخفضة — محلية وبطيئة", "طويلة وغير منتظمة", "3"],
    ],
    [44, 36, 38, 34, 24], fs=8.3, hfs=8.2, center_cols=(4,), bold_first=True)

d.sub("لماذا الأولوية ليست للسوق الأكبر، بل للسوق الذي يدفع", before=1.6)
d.para(
    "أكثر ما يُفشل مشاريع الخدمات في السودان ليس غياب الطلب، بل التحصيل. الوزارات تدفع بالجنيه وببطء، والشركات المحلية "
    "تؤجل السداد. المشترون القادرون على الدفع بالدولار وفي مواعيد هم: شركات الامتياز الأجنبية، ومشغلو النفط، والوكالات الدولية. "
    "لذلك تُبنى قائمة العملاء المستهدفين من الأعلى إلى الأسفل، لا العكس.",
    size=9.9, lh=6.2, after=3.0)

d.sub("تقدير حجم الطلب القابل للخدمة", before=0.6)
d.table(
    ["البند", "الافتراض", "الساعات السنوية"],
    [
        ["شركات امتياز منتجة", "30 شركة × 120 ساعة (متوسط متحفظ)", "3,600"],
        ["مشغلو شبكات وأنابيب", "20 مشغلًا × 60 ساعة", "1,200"],
        ["استكشاف ومسح", "30 حملة مسح سنويًا × 40 ساعة", "1,200"],
        ["إنساني وإخلاء طبي", "عقود إطار — حصة متحفظة", "2,000"],
        ["الإجمالي القابل للخدمة (SAM)", "—", "8,000 ساعة"],
        ["هدف السنة الأولى", "مروحية واحدة · 540 ساعة", "≈ 7% حصة"],
    ],
    [56, 84, 36], fs=8.7, hfs=8.4, center_cols=(2,),
    row_fill={4: (234, 245, 236), 5: (246, 240, 228)})

d.callout(
    "قراءة الرقم",
    "السوق القابل للخدمة يقدَّر بنحو 8,000 ساعة سنويًا. مشروعنا يستهدف 540 ساعة في سنته الأولى — أي أقل من 7% من السوق. "
    "هذا يعني أن نجاح المشروع لا يتطلب السيطرة على السوق، بل يتطلب عميلين أو ثلاثة فقط. هذا هو الفرق بين مقترح طموح ومقترح قابل للتنفيذ.",
    fill=GREEN_SOFT, bar=GREEN)

# ---------------------------------------------------------------------
# 6. FLEET
# ---------------------------------------------------------------------
d.section_label = "الأسطول"
d.add_page()
d.set_y(21)
d.section("الأسطول — من المتطلب إلى المنصة", 4)

d.para(
    "الطريقة الصحيحة لاختيار المنصة تبدأ من المهمة، لا من الطائرة. المهام هنا أربع، ولكل مهمة متطلب مختلف في المدى "
    "والحمولة والحرارة والارتفاع. اختيار منصة قبل تعريف المهمة هو قرار عاطفي مكلف.",
    size=10.2, lh=6.5, after=3.0)

d.table(
    ["المهمة", "المسافة النموذجية", "الحمولة", "المنصة المناسبة"],
    [
        ["مسح وتفتيش دوري", "خطوط أنابيب وشبكات", "حتى 15 كغ", "مسيّرة"],
        ["نقل فنيين وقطع غيار", "150–400 كم", "حتى 800 كغ", "مروحية خفيفة / ثابتة الجنحان"],
        ["إخلاء طبي طارئ", "حتى 250 كم", "مريض + طاقم", "مروحية"],
        ["إسناد ثقيل ومواد", "حتى 500 كم", "حتى 3 أطنان", "مروحية متوسطة"],
        ["نقل وفود وتفتيش", "400–900 كم", "6–9 مقاعد", "ثابتة الجنحان (ناقصة في المقترح الأصلي)"],
    ],
    [38, 40, 34, 64], fs=8.4, hfs=8.3, bold_first=True)

d.sub("المراجعة الفنية للمنصات الثلاث في المقترح الأصلي", before=1.4, after=1.2)
d.table(
    ["المنصة", "التقييم", "التوصية"],
    [
        ["مروحية خفيفة (بدل بو-105)", "بو-105 خارج الإنتاج منذ أكثر من عقدين. ندرة قطع الغيار، وقِلة الطيارين المؤهلين، "
                                       "وأداء محدود في حرارة تتجاوز 45°م. البديل العملي: H125/AS350 أو Bell 407.",
         "استبدال إلزامي — لا تُدرج بو-105 في أي خطة شراء."],
        ["مروحية متوسطة (مي-17)", "مناسبة للحمولة والحرارة، لكن التمويل والتأمين وسلاسل قطع الغيار حساسة للقيود المصرفية، "
                                  "وكثير من ورش الصيانة ترفض التعامل معها.",
         "تأجيلها للمرحلة الثالثة، وبعد تثبيت عقد سنوي."],
        ["مسيّرات", "الخيار الأعلى عائدًا على الجنيه المستثمر: تكلفة ساعة منخفضة، تكرار يومي، ومخرجات قابلة للتدقيق. "
                     "لكن تراخيصها وتصاريحها مسار مستقل تمامًا.",
         "إدراجها من اليوم الأول — هي نقطة الدخول الأرخص للسوق."],
        ["طائرة ثابتة الجنحان", "غائبة كليًا عن المقترح الأصلي، وهي الأنسب اقتصاديًا لنقل الوفود والفنيين والإخلاء على "
                                "مسافات 400–900 كم.",
         "إضافتها في المرحلة الثانية — تكلفة الساعة أقل بثلاثة أضعاف من المروحية."],
    ],
    [34, 92, 50], fs=7.6, hfs=7.6, lh=4.0, bold_first=True)

d.callout(
    "قرار الأسطول الموصى به",
    "المرحلة الأولى: مروحية خفيفة واحدة (H125 أو ما يعادلها) + وحدتا مسيّرات. المرحلة الثانية: طائرة ثابتة الجنحان. "
    "المرحلة الثالثة: مروحية متوسطة عند وجود عقد سنوي بساعات دنيا مضمونة. هذا التسلسل يخفض رأس المال المطلوب بنسبة "
    "تزيد على 60% مقارنة بالبدء بأسطول مختلط، ويحفظ القدرة على التصحيح بعد التجربة.",
    fill=SAND, bar=GOLD)

# ---------------------------------------------------------------------
# 7. SERVICE PACKAGES + PRICING
# ---------------------------------------------------------------------
d.section_label = "الخدمات والتسعير"
d.add_page()
d.set_y(21)
d.section("حزم الخدمات والتسعير الاسترشادي", 5)

d.para(
    "الخدمة تُباع كحزمة ذات مخرَج محدد، لا كـ«ساعة طيران». العميل لا يشتري ساعة، بل يشتري تقريرًا، أو إصلاحًا أسرع، "
    "أو مريضًا وصل إلى المستشفى. التسعير أدناه استرشادي ويُثبَّت بعروض ملزمة.",
    size=10.2, lh=6.5, after=3.0)

d.table(
    ["الحزمة", "المخرَج", "وحدة القياس", "السعر الاسترشادي"],
    [
        ["مراقبة الأصول", "مسح بصري وحراري + تقرير قابل للتدقيق", "يوم مسح / كم خط", "1,800 – 2,600 $"],
        ["إسناد الإصلاح", "نقل فريق وقطع غيار إلى الموقع", "ساعة طيران", "3,200 – 3,800 $"],
        ["الخدمات اللوجستية", "رحلات مخططة للفرق والوفود", "ساعة طيران / رحلة", "2,900 – 3,500 $"],
        ["الاستجابة للطوارئ", "بحث وإنقاذ + إخلاء طبي", "ساعة طيران + رسم جاهزية", "4,200 – 5,000 $"],
        ["الجاهزية (Standby)", "طائرة وطاقم على أهبة الاستعداد", "يوم جاهزية", "1,600 – 2,100 $"],
    ],
    [34, 62, 40, 40], fs=8.5, hfs=8.3, center_cols=(3,), bold_first=True)

d.sub("ما يشمله السعر وما لا يشمله", before=1.4, after=1.2)
d.table(
    ["مشمول في سعر الساعة", "غير مشمول (يُسعَّر منفصلًا)"],
    [
        ["الطائرة والوقود والطاقم والتأمين الأساسي", "تجهيز موقع الهبوط أو المدرج الترابي"],
        ["الصيانة الدورية والقطع الاستهلاكية", "الإقامة والتغذية والانتقالات البرية"],
        ["تنسيق التصاريح الروتينية", "التصاريح الأمنية الاستثنائية خارج النطاق المعتمد"],
        ["تقرير الرحلة والتوثيق المصوّر", "علاوة المخاطر للمواقع المصنّفة عالية الخطورة"],
        ["المناولة الأرضية في القواعد المعتمدة", "الانتظار خارج الساعات المحجوزة (يُحسب برسم اليوم)"],
    ],
    [88, 88], fs=8.5, hfs=8.4)

d.sub("سياسة الحد الأدنى والفواتير", before=1.0)
d.bullets([
    "حد أدنى للرحلة: 1.5 ساعة طيران محسوبة، حتى لو كانت المهمة أقصر — لأن تكلفة الإقلاع لا تتناسب مع المسافة.",
    f"ساعات دنيا شهرية في العقود الإطارية: {MODEL.MIN_CONTRACT_HOURS} ساعة، تُفوتر حتى لو لم تُستخدم بالكامل — "
    "وهي فوق نقطة التعادل مباشرة.",
    "رسم إلغاء: 100% خلال 48 ساعة، و50% بين 48 ساعة و7 أيام.",
    "الدفع: 30% مقدم عند توقيع أمر العمل، والباقي خلال 15 يومًا من الفاتورة. العملة: الدولار الأمريكي.",
])

d.callout(
    "لماذا لا نُسعّر بالساعة فقط",
    "السعر بالساعة يجعل العميل يقارننا بمنافس يطير بطائرة أرخص وأقدم وأقل تأمينًا. التسعير بالحزمة والمخرَج يسمح "
    "بالمقارنة بما يعنيه التأخير فعلًا للعميل: يوم توقف خط أنابيب أو توقف حفارة يُكلّف أضعاف فرق السعر بيننا وبين أي منافس.",
    fill=GREEN_SOFT, bar=GREEN)

# ---------------------------------------------------------------------
# 8. ECONOMICS
# ---------------------------------------------------------------------
d.section_label = "النموذج الاقتصادي"
d.add_page()
d.set_y(21)
d.section("النموذج الاقتصادي ونقطة التعادل", 6)

d.para(
    "هذا هو القسم الذي كان غائبًا كليًا في النسخة الأولى. الأرقام أدناه مبنية على متوسطات سوقية لمروحية خفيفة مستأجرة "
    "تعمل 45 ساعة شهريًا (540 ساعة سنويًا). أي انخفاض في الساعات يضغط الهامش بسرعة، وهذا ما يوضحه تحليل الحساسية لاحقًا.",
    size=10.0, lh=6.4, after=2.8)

d.sub("التكلفة لكل ساعة طيران (تقديرية، دولار أمريكي)", before=0.6, after=1.2)

_B = MODEL.BASE
_fh = MODEL.HOURS_YEAR
_rows = []
for _k, _v in MODEL.FIXED_HELI.items():
    _rows.append([_k, "ثابت سنوي", MODEL.d0(_v), MODEL.d0(_v / _fh)])
for _k, _v in MODEL.VARIABLE_HELI.items():
    _rows.append([_k, "متغير / ساعة", MODEL.d0(_v * _fh), MODEL.d0(_v)])
_rows.append(["إجمالي التكلفة", "—", MODEL.d0(_B.total_cost), MODEL.d0(_B.cost_per_h)])
d.table(
    ["بند التكلفة", "النوع", "سنويًا ($)", "لكل ساعة ($)"],
    _rows,
    [66, 34, 38, 38], fs=8.4, hfs=8.2, lh=4.2, center_cols=(1, 2, 3),
    row_fill={len(_rows) - 1: (222, 238, 226)})

d.sub("هيكل التكلفة — أين يذهب كل دولار؟", before=0.4, after=1.4)

_vals = [(_k, _v / _fh) for _k, _v in MODEL.FIXED_HELI.items()] + \
        [(_k.split(" (")[0], _v) for _k, _v in MODEL.VARIABLE_HELI.items()]
_vals.sort(key=lambda t: -t[1])
_dmax = _vals[0][1]
_cy = d.get_y()
_bh = 4.2
_bgap = 1.9
_max_w = CW - 52
_lx = XR - 45
_vx = M + 6
for _name, _v in _vals:
    d.set_font("Cairo", size=7.7)
    d.set_text_color(*INK)
    d.set_xy(_lx, _cy - 0.2)
    d.cell(45, _bh, ar(_name, wide=False), align="R")
    d.set_fill_color(238, 242, 238)
    d.rect(_vx, _cy, _max_w, _bh, style="F")
    d.set_fill_color(*(GREEN if _v > 450 else GREEN_MID if _v > 250 else GOLD))
    _w = _max_w * (_v / _dmax)
    d.rect(_vx + _max_w - _w, _cy, _w, _bh, style="F")
    d.set_font("CairoB", size=6.8)
    d.set_text_color(*WHITE)
    d.set_xy(_vx + _max_w - _w, _cy - 0.15)
    d.cell(_w - 1.5, _bh, MODEL.d0(_v), align="R")
    _cy += _bh + _bgap
d.set_y(_cy + 2.4)

d.callout(
    "ثابت أم متغير؟ هذا هو الفرق كله",
    f"من أصل تكلفة {MODEL.d0(_B.cost_per_h)} $ للساعة، نحو {MODEL.d0(_B.f / _fh)} $ ثابتة لا تتحرك مع عدد الرحلات. "
    "أي أن الساعات هي وحدها المتغيّر الحاكم: كل ساعة إضافية تُسهم بصافي "
    f"{MODEL.d0(MODEL.PRICE_HOUR - _B.vph)} $ بعد تغطية الوقود والصيانة والمناولة.",
    fill=SAND, bar=GOLD)

d.add_page()
d.set_y(21)
d.sub("الاقتصاد السنوي — أصل واحد، 540 ساعة", before=0.0, after=1.1)
d.table(
    ["البند", "الحساب", "القيمة"],
    [
        ["إيراد الطيران", f"540 × {MODEL.d0(MODEL.PRICE_HOUR)}", MODEL.d0(_B.rev_flight) + " $"],
        ["إيراد برنامج المسيّرات", "مسيّرتان — سنوي", MODEL.d0(MODEL.UAV_REVENUE) + " $"],
        ["إجمالي الإيراد", "—", MODEL.d0(_B.revenue) + " $"],
        ["التكاليف الثابتة", "إيجار + تأمين + طاقم + إدارة", MODEL.d0(_B.f) + " $"],
        ["التكاليف المتغيرة", f"540 × {MODEL.d0(_B.vph)}", MODEL.d0(_B.v) + " $"],
        ["تكلفة برنامج المسيّرات", "تشغيل ومعالجة بيانات", MODEL.d0(MODEL.UAV_COST) + " $"],
        ["إجمالي التكلفة", "—", MODEL.d0(_B.total_cost) + " $"],
        ["الهامش التشغيلي (EBITDA)", "—", MODEL.d0(_B.ebitda) + " $"],
        ["نسبة الهامش", "—", MODEL.pc(_B.margin)],
    ],
    [56, 68, 52], fs=8.4, hfs=8.2, lh=4.3, center_cols=(2,),
    row_fill={2: (232, 243, 234), 7: (222, 238, 226), 8: (222, 238, 226)})

d.sub("ما يعنيه ذلك في العقد الواحد", before=1.2, after=1.0)
_c_rows = []
for _ch in (25, 30, 35, 45, 60):
    _u = MODEL.Unit(_ch * 12)
    _c_rows.append([f"{_ch} ساعة", MODEL.m2(_u.rev_flight + MODEL.UAV_REVENUE),
                    MODEL.m2(_u.total_cost), MODEL.m2(_u.ebitda), MODEL.pc(_u.margin)])
d.table(
    ["ساعات العقد شهريًا", "الإيراد السنوي", "التكلفة", "EBITDA", "الهامش"],
    _c_rows,
    [38, 36, 34, 34, 34], fs=8.3, hfs=8.1, lh=4.2, center_cols=(0, 1, 2, 3, 4),
    row_fill={1: (232, 243, 234)})

d.para(
    "القراءة التجارية: عقد واحد بساعات دنيا 30 ساعة شهريًا يغطي التكاليف ويترك هامشًا ضيقًا لكنه موجب. "
    "العقد الثاني — بالسعر نفسه — يحوّل المشروع إلى رابح بفارق كبير، لأن الثوابت مُحمَّلة مرّة واحدة فقط.",
    size=9.3, lh=5.7, after=1.4)

d.sub("تحليل الحساسية — ماذا يحدث إذا لم تتحقق الساعات؟", before=1.1, after=1.1)
_h_rows = []
for _h in (720, 540, 360, 300):
    _u = MODEL.Unit(_h)
    _state = "أعلى من المخطط" if _h == 720 else "الخطة الأساسية" if _h == 540 \
        else "أدنى من التعادل" if _h < MODEL.BE else "فوق التعادل بهامش ضيق"
    _h_rows.append([f"{_h} ساعة", MODEL.m2(_u.revenue), MODEL.m2(_u.total_cost),
                    MODEL.pc(_u.margin), _state])
_h_rows.append([f"{MODEL.BE:.0f} ساعة", MODEL.m2(MODEL.Unit(int(MODEL.BE)).revenue),
                MODEL.m2(MODEL.Unit(int(MODEL.BE)).total_cost), "0%", "نقطة التعادل"])
d.table(
    ["الساعات/سنة", "الإيراد", "التكلفة", "الهامش", "الحالة"],
    _h_rows,
    [30, 34, 34, 26, 52], fs=8.4, hfs=8.2, lh=4.3, center_cols=(0, 1, 2, 3),
    row_fill={1: (232, 243, 234), 4: (248, 236, 226)})

d.callout(
    "نقطة التعادل — والرقم الذي يجب أن يُدار",
    f"نقطة التعادل تقع عند {MODEL.BE:.0f} ساعة سنويًا، أي {MODEL.BE/12:.1f} ساعة شهريًا. "
    f"الحد التعاقدي الأدنى المقترح ({MODEL.MIN_CONTRACT_HOURS} ساعة شهريًا) يقع فوقها مباشرة، "
    f"ويحقق هامشًا موجبًا عند {MODEL.pc(MODEL.Unit(MODEL.MIN_CONTRACT_HOURS*12).margin)}. "
    "هذا هو سبب إصرارنا على الساعات الدنيا المضمونة: هي الفاصل بين مشروع تجاري ومجازفة.",
    fill=SAND, bar=GOLD)

# ---- رسم: الإيراد مقابل التكلفة ومنطقة التعادل
_sv = d.get_y()
_ch_h = 46.0
if _sv + _ch_h > PH - 30:
    d.add_page()
    _sv = d.get_y()
_pts = [180, 240, 300, 360, 420, 480, 540, 600, 660, 720]
_vmax = max(MODEL.Unit(h).revenue for h in _pts)
_plot_x0, _plot_x1 = M + 26, XR - 8
_plot_y0, _plot_y1 = _sv + 6, _sv + _ch_h - 9

def _x(h):  return _plot_x0 + (_plot_x1 - _plot_x0) * ((h - _pts[0]) / (_pts[-1] - _pts[0]))
def _y(v):  return _plot_y1 - (_plot_y1 - _plot_y0) * (v / _vmax)

d.set_fill_color(250, 251, 250)
d.rect(M, _sv, CW, _ch_h, style="F")

# شبكة أفقية
d.set_draw_color(228, 234, 230)
d.set_line_width(0.2)
for _g in range(0, 5):
    _gy = _plot_y0 + (_plot_y1 - _plot_y0) * _g / 4
    d.line(_plot_x0, _gy, _plot_x1, _gy)

# منطقة الربح بعد التعادل
_be_x = _x(MODEL.BE)
d.set_fill_color(226, 242, 230)
d.rect(_be_x, _plot_y0, _plot_x1 - _be_x, _plot_y1 - _plot_y0, style="F")

# منحنى الإيراد
_rev = [(h, MODEL.Unit(h).revenue) for h in _pts]
_cst = [(h, MODEL.Unit(h).total_cost) for h in _pts]
d.set_draw_color(*GREEN)
d.set_line_width(1.1)
for i in range(len(_pts) - 1):
    d.line(_x(_rev[i][0]), _y(_rev[i][1]), _x(_rev[i+1][0]), _y(_rev[i+1][1]))
d.set_draw_color(176, 138, 58)
for i in range(len(_pts) - 1):
    d.line(_x(_cst[i][0]), _y(_cst[i][1]), _x(_cst[i+1][0]), _y(_cst[i+1][1]))

# خط عمودي عند 540
d.set_draw_color(*GREEN_DEEP)
d.set_line_width(0.5)
d.line(_x(540), _plot_y0, _x(540), _plot_y1)
d.set_font("CairoB", size=6.8)
d.set_text_color(*GREEN_DEEP)
d.set_xy(_x(540) - 12, _plot_y0 - 4.4)
d.cell(24, 3.6, "45 س/شهر", align="C")

# خط التعادل
d.set_draw_color(200, 60, 40)
d.set_line_width(0.6)
d.line(_be_x, _plot_y0, _be_x, _plot_y1)
d.set_font("CairoB", size=6.8)
d.set_text_color(200, 60, 40)
d.set_xy(_be_x - 20, _plot_y1 + 1.2)
d.cell(40, 3.6, f"التعادل {MODEL.BE:.0f}", align="C")

# محاور
d.set_font("Cairo", size=6.4)
d.set_text_color(*GREY)
for h in (180, 360, 540, 720):
    d.set_xy(_x(h) - 9, _plot_y1 + 1.2)
    d.cell(18, 3.4, str(h), align="C")
d.set_font("Cairo", size=6.2)
d.set_xy(M + 2, _sv + 2)
d.cell(60, 3.6, "ساعة طيران سنويًا", align="R")

# مفتاح
_ly = _sv + 3.0
d.set_draw_color(*GREEN); d.set_line_width(1.1)
d.line(XR - 34, _ly + 2.0, XR - 24, _ly + 2.0)
d.set_font("Cairo", size=6.2); d.set_text_color(*INK)
d.set_xy(XR - 62, _ly)
d.cell(27, 4.0, "الإيراد", align="R")
d.set_draw_color(176, 138, 58)
d.line(XR - 34, _ly + 6.2, XR - 24, _ly + 6.2)
d.set_xy(XR - 62, _ly + 4.2)
d.cell(27, 4.0, "التكلفة", align="R")
d.set_y(_sv + _ch_h + 3.4)

d.sub("حساسية السعر — عند 540 ساعة", before=0.4, after=1.0)
_p_rows = []
for _p in (3_000, 3_200, 3_400, 3_600, 3_800):
    _u = MODEL.Unit(MODEL.HOURS_YEAR, price=_p)
    _p_rows.append([f"{MODEL.d0(_p)} $", MODEL.m2(_u.ebitda), MODEL.pc(_u.margin)])
d.table(
    ["سعر الساعة", "EBITDA", "الهامش"],
    _p_rows,
    [60, 58, 58], fs=8.4, hfs=8.2, lh=4.2, center_cols=(0, 1, 2),
    row_fill={2: (232, 243, 234)})

if d.get_y() > PH - 105:
    d.add_page()
    d.set_y(21)
d.sub("مسار الربحية على ثلاث سنوات (تقديري)", before=1.2, after=1.0)
_y_rows = [
    ["الأسطول العامل", "مروحية خفيفة + مسيّرتان", "+ طائرة ثابتة الجنحان", "+ مروحية متوسطة"],
    ["ساعات الطيران"] + [MODEL.d0(_u.hours_year) for _n, _u in MODEL.YEARS],
    ["إجمالي الإيراد"] + [MODEL.m2(_u.revenue) for _n, _u in MODEL.YEARS],
    ["إجمالي التكلفة"] + [MODEL.m2(_u.total_cost) for _n, _u in MODEL.YEARS],
    ["الهامش التشغيلي (EBITDA)"] + [MODEL.m2(_u.ebitda) for _n, _u in MODEL.YEARS],
    ["نسبة الهامش"] + [MODEL.pc(_u.margin) for _n, _u in MODEL.YEARS],
]
_cum = 0
_cum_row = ["التدفق النقدي التراكمي"]
for _n, _u in MODEL.YEARS:
    _cum += _u.ebitda
    _cum_row.append(MODEL.m2(_cum))
_y_rows.append(_cum_row)
d.table(
    ["البند", "السنة الأولى", "السنة الثانية", "السنة الثالثة"],
    _y_rows,
    [50, 42, 42, 42], fs=8.3, hfs=8.1, lh=4.2, center_cols=(1, 2, 3),
    row_fill={4: (232, 243, 234), 6: (222, 238, 226)})

d.txt("ملاحظة: الأرقام استرشادية ومشتقة من نماذج تكلفة سوقية، ولا تشمل رأس المال العامل ولا تكاليف التأسيس والتراخيص. "
      "الفرق بين الإيراد والتكلفة في كل سنة محسوب بنفس محرّك النموذج، لا بضرب متوسطات.",
      size=7.4, color=GREY, lh=4.6, after=3.0)

# ---- رأس المال والاسترداد: من أين يُصرف المال ومتى يعود
d.sub("رأس المال المطلوب قبل أول دولار إيراد", before=1.0, after=1.1, keep=62)
_cap_rows = [[_k, MODEL.d0(_v) + " $"] for _k, _v in MODEL.PHASE1_CAPEX_ITEMS.items()]
_cap_rows.append(["إجمالي رأس مال المرحلة الأولى", MODEL.d0(MODEL.PHASE1_CAPEX) + " $"])
d.table(
    ["بند رأس المال", "المبلغ"],
    _cap_rows,
    [126, 50], fs=8.5, hfs=8.3, lh=4.3, center_cols=(1,),
    row_fill={len(_cap_rows) - 1: (222, 238, 226)})

d.callout(
    "السؤال الذي يُسأل دائمًا: متى يعود المال؟",
    f"على مسار السنة الأولى — بسيناريو إقلاع متحفظ ({int(MODEL.RAMP_LOAD*100)}% من الساعات في الأشهر الثلاثة الأولى) — "
    f"يسترد المشروع رأس مال المرحلة الأولى ({MODEL.m2(MODEL.PHASE1_CAPEX)}) في الشهر {MODEL.PAYBACK}. "
    "قبل ذلك يكون التدفق سالبًا، وأقصى احتياج نقدي إضافي لا يتجاوز 4% من رأس المال، "
    "لأن المصروف الأساسي (إيجار وتأمين وطاقم) مدفوع مقدّمًا أصلًا.",
    fill=SAND, bar=GOLD)

_ts = []
_marks = (1, 3, 6, 9, 12, 15, 18, 21, 24)
for _m, _rev, _cost, _e, _cum in MODEL.monthly_cash_series():
    if _m in _marks:
        _ts.append([f"الشهر {_m}", MODEL.d0(_rev), MODEL.d0(_cost),
                    MODEL.d0(_e), MODEL.d0(_cum)])
d.table(
    ["الشهر", "الإيراد", "التكلفة", "EBITDA الشهري", "التدفق التراكمي"],
    _ts,
    [30, 38, 38, 36, 34], fs=8.2, hfs=8.1, lh=4.2, center_cols=(0, 1, 2, 3, 4),
    row_fill={4: (232, 243, 234)})

# ---- رسم: التدفق النقدي التراكمي ونقطة الاسترداد
_series = MODEL.monthly_cash_series()[:24]
_vals = [r[4] for r in _series]
_vmin, _vmax = min(_vals), max(_vals)
_sv = d.get_y()
_ch_h = 44.0
if _sv + _ch_h > PH - 26:
    d.add_page()
    _sv = d.get_y()

d.set_fill_color(250, 251, 250)
d.rect(M, _sv, CW, _ch_h, style="F")

_x0, _x1 = M + 14, XR - 12
_y0, _y1 = _sv + 5.5, _sv + _ch_h - 7.0
_n = len(_series)

def _px(i):  return _x0 + (_x1 - _x0) * (i / (_n - 1))
def _py(v):  return _y0 + (_y1 - _y0) * ((_vmax - v) / (_vmax - _vmin))

_zero = _py(0)

# شبكة أفقية
d.set_draw_color(228, 234, 230)
d.set_line_width(0.2)
for _g in range(0, 5):
    _gy = _y0 + (_y1 - _y0) * _g / 4
    d.line(_x0, _gy, _x1, _gy)

# منطقة سلبية / موجبة
d.set_fill_color(248, 231, 226)
d.rect(_x0, _zero, _x1 - _x0, _y1 - _zero, style="F")
d.set_fill_color(226, 242, 230)
d.rect(_x0, _y0, _x1 - _x0, _zero - _y0, style="F")

# خط الصفر
d.set_draw_color(*GREY)
d.set_line_width(0.35)
d.line(_x0, _zero, _x1, _zero)

# المنحنى: أحمر تحت الصفر، أخضر فوقه
for _i in range(_n - 1):
    _a, _b = _vals[_i], _vals[_i + 1]
    d.set_draw_color(*(190, 70, 55) if max(_a, _b) <= 0 else GREEN)
    d.set_line_width(1.3)
    d.line(_px(_i), _py(_a), _px(_i + 1), _py(_b))

# خط الاسترداد
if MODEL.PAYBACK and MODEL.PAYBACK <= 24:
    _pk = MODEL.PAYBACK - 1
    d.set_draw_color(*GREEN_DEEP)
    d.set_line_width(0.5)
    d.line(_px(_pk), _y0, _px(_pk), _y1)
    d.set_font("CairoB", size=6.8)
    d.set_text_color(*GREEN_DEEP)
    d.set_xy(M + 14, _y0 + 0.6)
    d.cell(52.0, 3.8, f"نقطة الاسترداد: الشهر {MODEL.PAYBACK}", align="R")

# محاور
d.set_font("Cairo", size=6.3)
d.set_text_color(*GREY)
for _m in (0, 6, 12, 18, 24):
    _ix = min(_m, _n - 1)
    d.set_xy(_px(_ix) - 8, _y1 + 1.4)
    d.cell(16, 3.4, "0" if _m == 0 else str(_m), align="C")
d.set_xy(M + 2, _sv + 2.0)
d.cell(60, 3.6, "شهر من بدء التشغيل", align="R")

# مفتاح
_ly = _sv + 3.0
d.set_draw_color(190, 70, 55)
d.set_line_width(1.3)
d.line(XR - 34, _ly + 2.0, XR - 24, _ly + 2.0)
d.set_font("Cairo", size=6.2)
d.set_text_color(*INK)
d.set_xy(XR - 70, _ly)
d.cell(31, 4.0, "تحت الصفر", align="R")
d.set_draw_color(*GREEN)
d.line(XR - 34, _ly + 6.2, XR - 24, _ly + 6.2)
d.set_xy(XR - 70, _ly + 4.2)
d.cell(31, 4.0, "فوق الصفر", align="R")

d.set_y(_sv + _ch_h + 2.4)

d.txt(f"الاسترداد محسوب على EBITDA التشغيلي قبل رأس المال العامل والضرائب والاستهلاك. "
      f"نقطة التحول تقع في الشهر {MODEL.PAYBACK} عند الأرقام أعلاه؛ وكل شهر تأخير في أول عقد "
      f"يؤجلها شهرًا مقابلًا.",
      size=7.4, color=GREY, lh=4.6, after=3.0)

# ---------------------------------------------------------------------
# 9. LICENSING
# ---------------------------------------------------------------------
d.section_label = "التراخيص والامتثال"
d.add_page()
d.set_y(21)
d.section("خارطة التراخيص والامتثال", 7)

d.para(
    "هذا القسم هو الفارق الحقيقي بين مقترح يُنفَّذ ومقترح يبقى على الورق. أي عمل جوي في السودان يمر عبر أربع بوابات "
    "مستقلة: الطيران المدني، الصيانة، الطواقم، والتصاريح الأمنية. تعطُّل بوابة واحدة يوقف المشروع كله، لا يؤخره فقط.",
    size=10.0, lh=6.4, after=2.8)

d.table(
    ["البوابة", "الجهة", "المتطلب", "المدة التقديرية", "المسؤول"],
    [
        ["1. الترخيص الأساسي", "هيئة الطيران المدني السودانية", "شهادة المشغّل الجوي (AOC) للنشاط غير المنتظم", "6–12 شهرًا", "الإدارة العامة"],
        ["2. الصيانة", "هيئة الطيران المدني / منظمة معتمدة", "منظمة صيانة معتمدة (Part 145) أو عقد مع منظمة قائمة", "2–6 أشهر", "إدارة العمليات الفنية"],
        ["3. الطواقم", "هيئة الطيران المدني", "التحقق من الرخص الأجنبية + ترخيص الطيارين المحليين", "1–3 أشهر", "إدارة العمليات الجوية"],
        ["4. تسجيل الأسطول", "هيئة الطيران المدني", "شهادة صلاحية الطيران لكل أصل + إقرار الاستيراد", "1–2 شهر لكل أصل", "الشؤون الفنية"],
        ["5. المسيّرات", "هيئة الطيران + جهات أمنية", "ترخيص تشغيل + تصريح طيف ترددي + تصريح تصوير", "3–6 أشهر", "وحدة المسيّرات"],
        ["6. التصاريح الأمنية", "جهات أمنية مختصة", "تصريح مسبق لكل رحلة فوق أو قرب مواقع حساسة", "لكل طلب: أيام", "إدارة العمليات"],
        ["7. التأمين", "سوق التأمين / وسيط دولي", "بدن + مسؤولية + مخاطر حرب + طاقم", "1–3 أشهر", "المالية"],
        ["8. الامتثال المصرفي", "بنوك مراسلة", "فحص قوائم العقوبات لكل مورد وكل تحويل", "مستمر", "الالتزام"],
    ],
    [30, 36, 62, 26, 22], fs=7.9, hfs=7.9, bold_first=True)

d.sub("المسار البديل: كيف نبدأ قبل إصدار الـAOC؟", before=1.2, after=1.2)
d.para(
    "انتظار 12 شهرًا للحصول على شهادة المشغّل الجوي يعني الانتظار أثناء أفضل نافذة سوقية. لذلك نقترح مسارًا موازيًا: "
    "التشغيل المبكر عبر أصل مستأجر رطبًا (Wet Lease) من مشغّل يحمل شهادة سارية، مع تقديم الخدمة تحت شهادته وبإشرافنا التجاري. "
    "هذا يسمح ببدء الإيراد في الشهر الثالث أو الرابع بدل الشهر الثاني عشر، ويبني سجل التشغيل الذي تحتاجه الهيئة عند التفتيش.",
    size=9.8, lh=6.3, after=2.8)

d.table(
    ["المسار", "الميزة", "القيد", "الاستخدام"],
    [
        ["AOC مستقل", "استقلالية كاملة وهامش أعلى", "12 شهرًا ورأس مال وبنية تحتية", "الهدف النهائي"],
        ["تشغيل تحت شهادة مشغّل قائم", "بدء سريع، تكلفة تأسيس منخفضة", "هامش أقل، وتحكم تشغيلي محدود", "المرحلة الأولى"],
        ["شراكة مع مشغّل إقليمي", "خبرة وسمعة وتغطية تأمينية", "تقسيم الإيراد، وحساسية سياسية", "خيار احتياطي"],
    ],
    [40, 52, 48, 36], fs=8.3, hfs=8.2, bold_first=True)

d.callout(
    "تحذير تنفيذي",
    "لا تُشترى أي طائرة، ولا تُوقَّع أي التزامات مالية على أصل، قبل الحصول على رأي مكتوب من هيئة الطيران المدني حول مسار "
    "الترخيص المتاح وزمنه. أي التزام بأصل قبل هذا الرأي هو مخاطرة غير محسوبة.",
    fill=SAND, bar=GOLD)

# ---------------------------------------------------------------------
# 10. CONTRACT STRUCTURE
# ---------------------------------------------------------------------
d.section_label = "النموذج التشغيلي"
d.add_page()
d.set_y(21)
d.section("النموذج التشغيلي وهيكل التعاقد", 8)

d.para(
    "النسخة الأولى استخدمت «شراكة» في العنوان ثم وصفت عرض خدمة في المتن. الفرق ليس لفظيًا: توصيتنا عرض خدمة بإطار تعاقدي واضح.",
    size=9.4, lh=5.8, after=1.2)

d.sub("توزيع الأدوار", before=0.0, after=0.7)
d.table(
    ["الطرف", "الدور", "المسؤولية القانونية"],
    [
        ["شركة الطيّان", "المشغّل الرئيسي وحامل العقد وشهادة التشغيل", "المسؤول الأول أمام العميل والجهات التنظيمية"],
        ["مجموعة صافات", "مورّد فني: تأجير أصول + صيانة ودعم بموجب عقد مستقل", "مسؤولية تعاقدية محددة بالنطاق، لا أمام العميل النهائي"],
        ["الجهة المستفيدة", "تحديد المواقع والأولويات والتصاريح الميدانية والاعتماد والسداد", "مسؤولية توفير المعلومات والتصاريح وسلامة الموقع"],
    ],
    [34, 78, 64], fs=7.8, hfs=7.8, lh=4.0, bold_first=True)

d.sub("الشروط التي تحمي المشغّل — يجب أن تكون في كل عقد", before=0.7, after=0.7)
d.table(
    ["البند", "الصياغة الموصى بها", "لماذا"],
    [
        ["الساعات الدنيا", f"{MODEL.MIN_CONTRACT_HOURS} ساعة شهريًا مضمونة، تُفوتر حتى لو لم تُستخدم", "تغطي التكلفة الثابتة وتفوق نقطة التعادل"],
        ["رسم الجاهزية", "يوم جاهزية بسعر 1,600–2,100 $", "تعويض عن الوقت المحجوز غير المستغل"],
        ["الإلغاء المتأخر", "100% خلال 48 ساعة · 50% خلال 7 أيام", "تكلفة التحضير لا تُسترد"],
        ["علاوة المخاطر", "زيادة 15–25% للمواقع المصنّفة عالية الخطورة", "تغطية تأمين الحرب والاحتياطي"],
        ["الدفع", "30% مقدم · 70% خلال 15 يومًا · بالدولار", "حماية السيولة"],
        ["الالتزام بالتصاريح", "العميل يضمن استخراج تصاريح الموقع قبل 72 ساعة", "لا رحلة بلا تصريح"],
        ["سقف المسؤولية", "لا يتجاوز قيمة العقد السنوي", "قابلية التأمين"],
        ["تسوية النزاع", "تحكيم، مع قانون حاكم محدد بوضوح", "تجنّب التقاضي المحلي المطوّل"],
    ],
    [34, 92, 50], fs=7.9, hfs=7.9, lh=4.2, bold_first=True)

d.callout(
    "قاعدة الحماية الأساسية",
    "عقد الإيجار مع صافات يجب أن يحدد صراحة: من يحمل شهادة الصلاحية الجوية، ومن يوفّر الطاقم، ومن يتحمّل المسؤولية عند الحادث، "
    "ومن يدفع التأمين. غياب هذه العناصر الأربعة يحوّل «تعاونًا فنيًا» إلى ثغرة قانونية مفتوحة.",
    fill=GREEN_SOFT, bar=GREEN)

d.sub("خيار الشراكة التشغيلية — إن أرادت الإدارة مستوى أعمق", before=0.2, after=0.7)
d.table(
    ["الخيار", "المزايا", "المخاطر", "التوصية"],
    [
        ["عرض خدمة (MSA + أوامر عمل)", "بسيط وسريع ومحدود المخاطر", "هامش أقل، وارتباط بسعر الساعة", "البداية الموصى بها"],
        ["مشروع مشترك (JV)", "تقاسم الأصول والأرباح مع صافات", "تعقيد حوكمة ومسؤولية مشتركة عن الحوادث", "بعد إثبات الطلب"],
        ["استئجار أصل بلا شراكة", "تحكم كامل بالأصل والتشغيل", "التزام مالي مرتفع قبل إثبات السوق", "غير موصى به الآن"],
    ],
    [44, 52, 50, 30], fs=7.6, hfs=7.6, lh=4.0, bold_first=True)

# ---------------------------------------------------------------------
# 11. RISK REGISTER
# ---------------------------------------------------------------------
d.section_label = "سجل المخاطر"
d.add_page()
d.set_y(21)
d.section("سجل المخاطر وتدابير التخفيف", 9)

d.para(
    "النسخة السابقة باعت المخاطرة كفرصة، ولم تُدِر المخاطرة نفسها. الجدول التالي يعرض المخاطر التي قد تُفشل المشروع، "
    "مرتبة حسب الأثر، مع إجراء تخفيف واحد قابل للتنفيذ لكل بند. هذا الجدول هو ما يُطلب من أي مدير عمليات قبل التوقيع.",
    size=10.0, lh=6.4, after=2.8)

d.table(
    ["#", "الخطر", "الاحتمال", "الأثر", "إجراء التخفيف", "المؤشر المبكر"],
    [
        ["1", "عدم توافر تأمين مخاطر حرب بسعر معقول", "مرتفع", "مرتفع",
         "وسيط متخصص في سوق لندن · تأمين على أساس رحلة برحلة · استثناء المواقع المصنّفة حمراء", "رفض تغطية أو قفزة في القسط"],
        ["2", "تعثّر التحصيل بالعملة الصعبة", "مرتفع", "مرتفع",
         "الدفع المقدم · تركيز على المشترين الدوليين · حسابات ضمان", "تأخر فاتورة أكثر من 30 يومًا"],
        ["3", "تأخر ترخيص التشغيل أو التصاريح الأمنية", "متوسط", "مرتفع",
         "رأي مكتوب مسبق من الهيئة · مسار التشغيل تحت شهادة قائمة · علاقة مؤسسية مبكرة", "طلب مستندات إضافية متكرر"],
        ["4", "انعدام الأمن في مواقع الهبوط", "مرتفع", "مرتفع",
         "تقييم أمني لكل موقع قبل الرحلة · مهابط معتمدة · تتبع لحظي · خطة إخلاء طاقم", "تغيّر في تصنيف الموقع"],
        ["5", "قيود مصرفية على الموردين أو قطع الغيار", "متوسط", "متوسط",
         "تنويع سلاسل التوريد · منصات بعيدة عن قوائم القيود · استشارة امتثال", "تأخر تحويل أو رفض بنك مراسل"],
        ["6", "نقص الطيارين والفنيين المؤهلين", "مرتفع", "متوسط",
         "برنامج تدريب · تعاقد مع كوادر إقليمية · اتفاقية مع مدرسة طيران", "ارتفاع معدل دوران الطواقم"],
        ["7", "منافسة سعرية من مشغلين قدامى", "متوسط", "متوسط",
         "التخصص في المسح والتقارير · جودة أعلى لا سعر أدنى · عقود إطار طويلة", "عروض منافسة بأقل من التكلفة"],
        ["8", "فقدان أصل أو حادث", "منخفض", "كارثي",
         "تأمين بدن وشامل · إجراءات سلامة · خطة استمرارية وتوافر أصل بديل", "حادث أو حادث وشيك (Near Miss)"],
    ],
    [8, 42, 20, 18, 60, 28], fs=7.6, hfs=7.6, center_cols=(0, 2, 3),
    row_fill={0: (249, 236, 232), 1: (249, 236, 232), 7: (249, 232, 228)})

d.sub("مخاطر لا يمكن تخفيفها — تُدار بالقرار لا بالإجراء", before=1.0)
d.para(
    "هناك مخاطر لا يوجد لها إجراء تخفيف، فقط قرار: قبولها أو رفض الدخول. مثالها تغيّر الوضع الأمني على مستوى البلاد، "
    "أو فرض قيود دولية جديدة. إدارة هذه المخاطر تكون بتحديد سقف التعرض: لا أصل واحد يُمثّل أكثر من نسبة محددة من أصول الشركة، "
    "ولا عقد واحد يُمثّل أكثر من نسبة محددة من إيرادها.",
    size=9.7, lh=6.2, after=2.4)

d.callout(
    "شرط الاستمرار",
    "المشروع يستمر فقط إذا بقي ضمن ثلاثة سقوف: سقف تعرض مالي لكل أصل، سقف تركيز العملاء، وسقف خسارة شهرية مقبولة. "
    "أي تجاوز لأحدها يُوقف التوسع فورًا ويعيد المشروع إلى مجلس الإدارة.",
    fill=SAND, bar=GOLD)

# ---------------------------------------------------------------------
# 12. ROADMAP
# ---------------------------------------------------------------------
d.section_label = "خطة التنفيذ"
d.add_page()
d.set_y(21)
d.section("خطة التنفيذ والجدول الزمني", 10)

d.para(
    "الخطة ثلاث مراحل، ولكل مرحلة باب خروج (Exit Gate) واضح. لا الانتقال إلى المرحلة التالية قرار إداري مزاجي، بل نتيجة "
    "استيفاء معايير محددة مسبقًا. هذا ما يفصل مشروعًا مضبوطًا عن مشروع ينمو بلا رقابة.",
    size=10.0, lh=6.4, after=2.8)

d.sub("المراحل الثلاث", before=0.4, after=1.4)
d.table(
    ["المرحلة", "المدة", "النطاق", "الاستثمار التقديري", "باب الخروج"],
    [
        ["الأولى — التجربة", "6–9 أشهر", "مروحية خفيفة مستأجرة + مسيّرتان + قاعدة تشغيل واحدة",
         f"{PHASE1_CAPEX/1_000_000:.1f} مليون $", f"تحقيق {MODEL.MIN_CONTRACT_HOURS*9} ساعة إيراد وتعاقد واحد متكرر"],
        ["الثانية — التوسع", "12–18 شهرًا", "إضافة طائرة ثابتة الجنحان + فريق مسح دائم + عميل ثانٍ",
         "0.6 – 1.0 مليون $", "هامش تشغيلي موجب لأربعة أرباع متتالية"],
        ["الثالثة — الترسيخ", "18–24 شهرًا", "إضافة مروحية متوسطة + عقود إطار سنوية + تغطية إقليمية",
         "2.5 – 4.0 مليون $", "ثلاثة عقود سنوية موقّعة وAOC مستقل"],
    ],
    [30, 22, 62, 32, 30], fs=7.9, hfs=7.9, bold_first=True)

d.sub("الجدول الزمني للمرحلة الأولى", before=1.2, after=1.4)

# timeline graphic — RTL: month 0 at the right, progress grows leftwards
tl_h = 33
y = d.get_y()
if y + tl_h > PH - 34:
    d.add_page()
    y = d.get_y()
d.set_fill_color(250, 250, 248)
d.set_draw_color(*GREY_LINE)
d.set_line_width(0.3)
d.rect(M, y, CW, tl_h, style="F")

x_r = XR - 20.0
x_l = M + 20.0
line_y = y + 13.4
span = x_r - x_l

d.set_draw_color(216, 224, 218)
d.set_line_width(1.5)
d.line(x_l, line_y, x_r, line_y)
d.set_draw_color(*GREEN)
d.set_line_width(1.5)
d.line(x_r - span * 0.40, line_y, x_r, line_y)

stages = [
    ("الشهر 0", "تفويض الفريق"),
    ("الشهر 2", "ملف الهيئة"),
    ("الشهر 4", "تشغيل تجريبي"),
]
n = len(stages)
for i, (when, what) in enumerate(stages):
    cx = x_r - span * (i / (n - 1))
    d.set_fill_color(250, 250, 248)
    d.set_draw_color(*GREEN)
    d.set_line_width(0.9)
    d.ellipse(cx - 3.0, line_y - 3.0, 6.0, 6.0, style="DF")
    d.set_fill_color(*(GREEN_DEEP if i == 0 else WHITE))
    d.ellipse(cx - 1.5, line_y - 1.5, 3.0, 3.0, style="F")
    d.set_font("CairoB", size=7.8)
    d.set_text_color(*GREEN_DEEP)
    lx = min(max(cx - 16, M + 1.0), XR - 33.0)
    d.set_xy(lx, line_y - 9.4)
    d.cell(32, 4.2, ar(when), align="C")
    d.set_font("Cairo", size=7.2)
    d.set_text_color(*GREY)
    lx2 = min(max(cx - 17, M + 1.0), XR - 35.0)
    d.set_xy(lx2, line_y + 4.6)
    d.cell(34, 4.2, ar(what), align="C")
d.set_font("Cairo", size=7.2)
d.set_text_color(*GREY)
d.set_xy(M + 6, y + tl_h - 6.2)
d.cell(CW - 12, 4.0, "باب الخروج: تقييم في الشهر السادس قبل أي توسع", align="R")

d.set_y(y + tl_h + 4.4)

d.sub("ما يجب أن يحدث في الستين يومًا الأولى", before=0.4, after=1.2)
d.table(
    ["العمل", "المسؤول", "المخرَج الملموس"],
    [
        ["زيارة هيئة الطيران المدني والحصول على رأي مكتوب عن مسار الترخيص", "الإدارة العامة + الشؤون القانونية", "خطاب موقّع بزمن ومتطلبات"],
        ["اجتماعان مع عميلين مستهدفين وتقديم عرض مبدئي", "التطوير التجاري", "خطابا نيّة أو ملاحظات مكتوبة"],
        ["مذكرة تفاهم فنية مع صافات تحدد مسؤوليات التأمين والصيانة", "العمليات + المالية", "مذكرة موقّعة من الطرفين"],
        ["تسعير ملزم من ثلاثة وسطاء تأمين", "المالية", "ثلاثة عروض قابلة للمقارنة"],
        ["تحديث النموذج المالي بالأرقام الفعلية", "التخطيط والتطوير", "نموذج مالي نهائي"],
    ],
    [82, 46, 48], fs=8.4, hfs=8.3)

# ---------------------------------------------------------------------
# 13. KPIs & GOVERNANCE
# ---------------------------------------------------------------------
d.section_label = "الأداء والحوكمة"
d.add_page()
d.set_y(21)
d.section("مؤشرات الأداء والحوكمة", 11)

d.para(
    "لا يُقاس المشروع بالمشاعر، بل بأرقام متفق عليها قبل بدايته. المؤشرات التالية تُدرج في العقد مع العميل، وتُراقب شهريًا "
    "داخليًا، وتُعرض على مجلس الإدارة ربع سنويًا.",
    size=10.0, lh=6.4, after=2.8)

d.table(
    ["المؤشر", "التعريف", "المستهدف", "الحد الأدنى المقبول"],
    [
        ["جاهزية الأسطول", "نسبة الوقت المتاح للطيران من إجمالي الوقت المخطط", "95% أو أفضل", "90%"],
        ["الالتزام بالجدولة", "الرحلات المنفذة في موعدها من إجمالي الرحلات", "92% أو أفضل", "85%"],
        ["زمن الاستجابة للطوارئ", "من الإشعار إلى الإقلاع (نهارًا)", "4 ساعات أو أقل", "6 ساعات"],
        ["دقة التقارير الجوية", "نسبة التقارير المقبولة من أول تسليم", "98% أو أفضل", "95%"],
        ["سلامة التشغيل", "معدل الحوادث لكل 100 ألف ساعة طيران", "صفر", "صفر"],
        ["رضا المستفيد", "تقييم ربع سنوي موثّق", "4.2 من 5 أو أعلى", "3.8 / 5"],
        ["التحصيل", "متوسط أيام التحصيل", "30 يومًا أو أقل", "45 يومًا"],
    ],
    [34, 78, 34, 30], fs=8.5, hfs=8.3, center_cols=(2, 3), bold_first=True)

d.sub("الحوكمة — من يقرر ماذا", before=1.4, after=1.2)
d.table(
    ["المستوى", "الاجتماعات", "الصلاحيات", "الحدود"],
    [
        ["مجلس الإدارة", "ربع سنوي", "اعتماد المراحل، الميزانية، إيقاف المشروع", "—"],
        ["لجنة المشروع", "شهري", "متابعة المؤشرات، الموافقة على العقود ضمن سقف", "سقف مالي محدد مسبقًا"],
        ["إدارة التشغيل", "أسبوعي", "جدولة الرحلات، إدارة المخاطر اليومية", "لا التزام مالي جديد"],
    ],
    [34, 34, 66, 42], fs=8.4, hfs=8.3, bold_first=True)

d.sub("آلية التقارير", before=1.0)
d.bullets([
    "تقرير شهري من صفحتين: المؤشرات، الساعات المنفذة، الإيراد، الأحداث، والمخاطر المستجدة.",
    "تقرير ربع سنوي مفصّل: النموذج المالي الفعلي مقابل المخطط، وتحليل الانحراف، وتوصية بالاستمرار أو التعديل.",
    "سجل حوادث ووشيكات (Near Miss) مسجّل ومتاح للاطلاع في أي وقت.",
    "أي تجاوز لأحد سقوف التعرض يُرفع للمجلس خلال 72 ساعة، بغض النظر عن موعد الاجتماع الدوري.",
])

d.callout(
    "لماذا هذا القسم مهم في المقترح، لا في الإدارة فقط",
    "المستثمر لا يسأل فقط «كم سأربح؟»، بل «كيف أعرف أنني أربح أو أخسر؟ وكيف أوقف الأمر قبل أن يكبر؟». "
    "وجود هذه المؤشرات في المقترح نفسه هو ما يحوّله من فكرة إلى مشروع قابل للتمويل.",
    fill=GREEN_SOFT, bar=GREEN)

# ---------------------------------------------------------------------
# 14. THE ASK
# ---------------------------------------------------------------------
d.section_label = "المطلوب"
d.add_page()
d.set_y(21)
d.section("المطلوب من الإدارة", 12)

d.para(
    "المقترح الذي لا ينتهي بطلب محدد ينتهي في درج. هذا الطلب مصمم ليكون تدريجيًا: لا نطلب موافقة على رأس مال كامل، "
    "بل نطلب تفويضًا لخطوات محدودة قابلة للإيقاف في أي مرحلة.",
    size=10.2, lh=6.5, after=3.0)

d.table(
    ["#", "الطلب", "التكلفة التقديرية", "الجدول", "المسؤول"],
    [
        ["1", "تفويض إعداد دراسة الجدوى التفصيلية والنموذج المالي النهائي", "35 – 50 ألف $", "30 يومًا", "التخطيط والتطوير"],
        ["2", "تفويض التواصل الرسمي مع عميلين مستهدفين والحصول على خطابي نيّة", "داخل العمل", "60 يومًا", "التطوير التجاري"],
        ["3", "بدء إجراءات ما قبل الترخيص مع هيئة الطيران المدني", "10 – 20 ألف $", "45 يومًا", "الشؤون القانونية"],
        ["4", "توقيع مذكرة تفاهم فنية مع مجموعة صافات تحدد التأمين والصيانة", "داخل العمل", "30 يومًا", "العمليات"],
        ["5", "تسعير ملزم من وسطاء التأمين (بدن، مسؤولية، مخاطر حرب)", "خارج العمل", "45 يومًا", "المالية"],
        ["6", "اعتماد سقف إنفاق استكشافي لا يتجاوز 2% من رأس مال المرحلة الأولى", "—", "فوري", "مجلس الإدارة"],
    ],
    [8, 82, 30, 22, 34], fs=8.3, hfs=8.2, center_cols=(0, 2, 3))

d.sub("ما لا نطلبه الآن — بقصد", before=1.2, after=1.2)
d.para(
    f"لا نطلب اعتماد {MODEL.mn(PHASE1_CAPEX)} مليون دولار ({MODEL.d0(PHASE1_CAPEX)} $) في هذا الاجتماع. اعتماد رأس مال مرحلي قبل وجود خطاب نيّة واحد وبعد تسعير ملزم للتأمين "
    "سيكون قرارًا غير مسؤول. نطلب فقط تفويض التحقق: إثبات الطلب، وإثبات المسار التنظيمي، وإثبات قابلية التأمين. "
    "بعد هذه الثلاثة، يعود المشروع إلى المجلس برقم نهائي لا تقديري.",
    size=9.8, lh=6.3, after=3.2)

d.callout(
    "الخطوة التالية الملموسة",
    "اجتماع تقني مدته 90 دقيقة، خلال 15 يومًا من اعتماد هذا المستند، بحضور: مدير العمليات، المدير المالي، مدير الالتزام، "
    "وممثل عن مجموعة صافات. جدول الأعمال: مسار الترخيص، حدود التأمين، وهيكل العقد. مخرَج الاجتماع: قرار مكتوب بالانتقال "
    "إلى المرحلة الثانية من التحقق أو بإيقاف المشروع.",
    fill=SAND, bar=GOLD)

# ---- بطاقة القرار: ما المطلوب من المجلس أن يفعله في هذا الاجتماع تحديدًا
d.ln(3.0)
d.sub("القرار المطلوب في هذا الاجتماع — أربعة خيارات لا خامس لها", before=0.6, after=1.4)
_yc = d.get_y()
_ch = 39.0
if _yc + _ch > PH - 30:
    d.add_page()
    _yc = d.get_y()
_opts = [
    ("اعتماد", f"تفويض البنود 1، 2، 3 من جدول الطلب بميزانية لا تتجاوز 85 ألف $", GREEN_SOFT, GREEN),
    ("اعتماد جزئي", "تفويض البنود 1 و2 فقط، وتأجيل البند 3 إلى اجتماع لاحق", SAND, GOLD),
    ("تأجيل", "إرجاع المستند بملاحظات مكتوبة وموعد نهائي للنسخة التالية", (240, 244, 241), GREY),
    ("رفض", "إغلاق المشروع وتحرير الفريق إلى أولويات أخرى", (250, 232, 228), (170, 60, 45)),
]
_ow = (CW - 3 * 2.4) / 4
_ox = XR - _ow
for _i, (_t, _d, _fill, _bar) in enumerate(_opts):
    d.set_fill_color(*_fill)
    d.rect(_ox, _yc, _ow, _ch, style="F")
    d.set_fill_color(*_bar)
    d.rect(_ox, _yc, _ow, 1.4, style="F")
    d.set_text_color(*GREEN_DEEP if _i < 2 else GREY)
    d.set_font("CairoB", size=9.4)
    d.set_xy(_ox + 2, _yc + 4.4)
    d.cell(_ow - 4, 5.0, ar(_t), align="C")
    d.set_font("Cairo", size=7.5)
    d.set_text_color(*INK)
    d.set_xy(_ox + 2.6, _yc + 11.0)
    d.multi_cell(_ow - 5.2, 4.1, ar(_d, wide=False), align="C")
    d.set_draw_color(*GREY_LINE)
    d.set_line_width(0.2)
    if _i:
        d.line(_ox + _ow + 1.2, _yc + 4.0, _ox + _ow + 1.2, _yc + _ch - 4.0)
    _ox -= (_ow + 2.4)
d.set_y(_yc + _ch + 4.8)

d.set_font("Cairo", size=9.6)
d.set_text_color(*GREEN_DEEP)
d.multi_cell(CW, 6.4,
             "﴿وَقُلِ اعْمَلُوا فَسَيَرَى اللَّهُ عَمَلَكُمْ وَرَسُولُهُ وَالْمُؤْمِنُونَ﴾",
             align="C")
d.ln(1.0)
d.set_font("Cairo", size=8.0)
d.set_text_color(*GREY)
d.multi_cell(CW, 5.0, "والله ولي التوفيق", align="C")

# ---------------------------------------------------------------------
# 15. ANNEXES
# ---------------------------------------------------------------------
d.section_label = "الملاحق"
d.add_page()          # ملحق يبدأ بصفحة نظيفة
d.set_auto_page_break(False)
d.set_y(21)
NEW_PAGEMAP["annex"] = d.page_no()
rec("h1", text="الملاحق")
d.sub("الملحق أ — المستندات التي يجب إرفاقها قبل العرض على أي عميل", before=0.6, after=1.2)
d.table(
    ["المستند", "الحالة", "الملاحظة"],
    [
        ["نبذة الشركة وبيان القدرات", "مطلوب", "صفحتان كحد أقصى"],
        ["شهادة المشغّل الجوي (AOC) أو خطاب نيّة من مشغّل حامل", "حرج", "بدونه لا يُعرض المقترح"],
        ["شهادة منظمة الصيانة (Part 145) أو عقد صيانة ساري", "حرج", "شرط أساسي للتأمين"],
        ["شهادات التأمين (بدن، مسؤولية، مخاطر حرب)", "حرج", "يُطلب قبل أي رحلة"],
        ["سير ذاتية للطيارين والفنيين الأساسيين", "مطلوب", "مع أرقام ساعات الطيران"],
        ["سياسة الصحة والسلامة والبيئة (HSE)", "مطلوب", "وثيقة معتمدة"],
        ["نماذج العقود (MSA + أمر عمل)", "مطلوب", "مراجعة قانونية"],
        ["قائمة المراجع أو سابقة الأعمال", "مستحسن", "أو بيان شراكة تشغيلية"],
    ],
    [82, 22, 72], fs=8.2, hfs=8.0, lh=4.2, center_cols=(1,), bold_first=True)

d.sub("الملحق ب — المصادر الرئيسية المستخدمة في هذه الوثيقة", before=1.0, after=0.9)
d.table(
    ["البيان", "القيمة", "المصدر"],
    [
        ["إنتاج الذهب 2025", "70.15 طنًا · 1.81 مليار دولار", "الشركة السودانية للموارد المعدنية"],
        ["عدد شركات الاستكشاف والمساحة", "162 شركة · 164 ألف كم²", "تقرير الأداء السنوي 2025"],
        ["إنتاج النفط الخام", "~21 ألف برميل/يوم (2026)، 71 ألفًا (2023)", "تقارير قطاع الطاقة الدولية"],
        ["خسائر إغلاق المجال الجوي", "أكثر من مليار دولار", "تصريحات مسؤولين وتقارير صحفية 2026"],
        ["إعادة فتح الخرطوم للحركة الدولية", "2026 · عودة ناقلات دولية", "تقارير الطيران المدني"],
    ],
    [60, 62, 54], fs=7.9, hfs=7.9, lh=4.2, bold_first=True)

d.sub("الملحق ج — الأسئلة التي ستُطرح في لجنة الاستثمار، وأجوبتها", before=1.1, after=0.9)
_m6 = MODEL.monthly_cash_series()[5][4]
d.table(
    ["السؤال", "الجواب المختصر"],
    [
        ["لماذا الاستئجار بدل الشراء؟",
         f"رأس المال المطلوب ينخفض إلى نحو {MODEL.mn(MODEL.PHASE1_CAPEX)} مليون دولار بدل عدة ملايين، "
         "ويبقى قرار الخروج ممكنًا قبل إثبات الطلب. الشراء يُطرح في المرحلة الثالثة فقط."],
        ["ما يضمن أن العميل يدفع، وبالدولار؟",
         "العملاء المستهدفون شركات امتياز دولية ووكالات إنسانية تتعاقد بالدولار، والدفع 30% مقدّمًا "
         "والباقي خلال 15 يومًا، مع بند إيقاف الخدمة عند تأخر السداد."],
        ["ماذا لو رُفض طلب الـAOC أو تأخر؟",
         "المسار البديل في القسم 07: التشغيل تحت شهادة مشغّل قائم، فيبدأ الإيراد في الشهر الثالث أو الرابع "
         "بدل انتظار 12 شهرًا، ويُبنى سجل التشغيل المطلوب للترخيص المستقل."],
        ["كم نخسر إذا قررنا التوقف في الشهر السادس؟",
         f"الخسارة التراكمية عند الشهر السادس تبلغ نحو {MODEL.d0(abs(_m6))} $ — أي أقل من رأس المال المطروح، "
         "لأن الإيجار والتأمين مدفوعان سنة مقدّمة ويمكن استرداد جزء من الودائع."],
        ["كيف نحمي الهامش من تقلّب الوقود؟",
         "سعر الساعة ثابت تعاقديًا، مع بند تعديل سنوي مرتبط بمؤشر الوقود؛ والوقود لا يمثّل أكثر من 8% من تكلفة الساعة."],
        ["ما الفرق بيننا وبين مشغّل قائم؟",
         "المشغل القائم يبيع الرحلة؛ نحن نبيع العقد المتكرر مع ساعات دنيا، ونضيف طبقة المسح بالمسيّرات "
         "التي لا يقدّمها معظم المشغلين المحليين."],
    ],
    [56, 120], fs=8.2, hfs=8.2, lh=4.3, bold_first=True)

d.add_page()          # الملاحق د–هـ + إخلاء المسؤولية في صفحة مستقلة
d.sub("الملحق د — كيف تُقرأ أرقام هذا المستند", before=0.0, after=0.9)
d.para(
    "كل رقم اقتصادي في هذه الوثيقة يخرج من محرّك واحد (model.py)، لا من حساب يدوي. "
    "المحرّك يبني التكلفة من بندين: ثابت سنوي لا يتحرك مع الساعات، ومتغير يتبع ساعة الطيران. "
    "ثم يضيف خط المسيّرات كخط مساهمة مستقل، ويقارن الناتج بنقطة التعادل. "
    "أي تغيير في سعر الساعة أو الساعات أو أي بند تكلفة يُعاد حساب كل جدول في المستند عليه، "
    "وهذا ما يمنع التناقض بين جدولين يصفان الحالة نفسها.",
    size=8.2, lh=5.2, after=2.2)

d.table(
    ["المصطلح", "المعنى الدقيق في هذا المستند"],
    [
        ["الهامش التشغيلي (EBITDA)", "الإيراد ناقص التكاليف التشغيلية قبل الاستهلاك والفواصل والضرائب. لا يشمل تمويلًا."],
        ["نقطة التعادل", "عدد ساعات الطيران التي يصبح عندها EBITDA صفرًا، مع احتساب صافي مساهمة المسيّرات."],
        ["رأس مال المرحلة الأولى", "ما يُصرف قبل أول دولار إيراد: إيجار وتأمين مقدّمان، وديعة طاقم، مسيّرات، وتأسيس."],
        ["التدفق التراكمي", "رأس المال بالسالب، ثم يُضاف إليه EBITDA كل شهر حتى يصبح موجبًا (الاسترداد)."],
        ["الحد التعاقدي الأدنى", "ساعات تُفوتر حتى لو لم تُنفَّذ — تحمي التكلفة الثابتة من تقلّب التشغيل."],
    ],
    [52, 124], fs=7.9, hfs=7.9, lh=4.2, bold_first=True)

d.sub("الملحق هـ — المنهجية وحدود الدقة", before=0.9, after=0.9)
d.para(
    "الأسعار المستخدمة متوسطات سوقية معلنة لساعة الطيران والاستئجار الجاف في المنطقة، وليست عروضًا ملزمة. "
    "بيانات السوق (الذهب والنفط والحركة الجوية) مأخوذة من مصادر منشورة خلال 2025–2026، ومذكورة في الملحق ب. "
    "التكاليف المقدّرة تفترض تشغيلًا كامل الطاقم من اليوم الأول؛ أي تأخير في التعاقد يزيد التكلفة الثابتة لكل ساعة "
    "من دون أن يزيد الإيراد. النموذج المالي التفاعلي المرافق يسمح باختبار كل هذه المتغيّرات في دقائق.",
    size=8.2, lh=5.2, after=2.0)

d.sub("الملحق و — إخلاء المسؤولية", before=0.9, after=1.0)
d.para(
    "جميع الأرقام والأسعار والمدد الزمنية في هذه الوثيقة تقديرية، وتُبنى على معلومات متاحة للعامة ومتوسطات سوقية، "
    "ولا تُعدّ عرضًا ملزمًا أو تعهدًا تعاقديًا. تبقى أي التزامات مالية أو تشغيلية رهنًا لموافقة مجلس الإدارة، "
    "وللحصول على التراخيص اللازمة من الجهات المختصة، وللتسعير النهائي من مزوّدي التأمين والأصول. "
    "هذه الوثيقة سرية، ولا يجوز نسخها أو توزيعها خارج الشركة دون إذن كتابي مسبق.",
    size=8.0, lh=5.0, color=GREY, after=3.0)

d.rule(after=3.2, color=GOLD, width=0.5)
d.set_font("CairoB", size=9.0)
d.set_text_color(*GREEN_DEEP)
d.multi_cell(CW, 5.6, "شركة الطيّان — قسم التخطيط والتطوير", align="C")
d.set_font("Cairo", size=8.0)
d.set_text_color(*GREY)
d.multi_cell(CW, 5.2, "نوفمبر 2026 · النسخة 2.0 · سري", align="C")

# ---- خاتمة بصرية: ملخص الأرقام الأربعة الحاكمة
d.ln(6)
_y0 = d.get_y()
d.set_fill_color(*GREEN_DEEP)
d.rect(M, _y0, CW, 34, style="F")
d.set_fill_color(*GOLD)
d.rect(XR - 3, _y0, 3, 34, style="F")

d.set_font("CairoB", size=8.4)
d.set_text_color(*GOLD_LIGHT)
d.set_xy(M + 6, _y0 + 3.4)
d.cell(CW - 20, 4.4, "الوثيقة في أربعة أرقام", align="R")

_cards = [
    (MODEL.pc(MODEL.BASE.margin), "هامش عند 45 ساعة/شهر"),
    (f"{MODEL.BE/12:.0f}", "ساعة/شهر — نقطة التعادل"),
    (f"{MODEL.MIN_CONTRACT_HOURS}", "ساعة/شهر — الحد التعاقدي"),
    (f"{PHASE1_CAPEX/1_000_000:.1f} م$", "رأس مال المرحلة الأولى"),
]
_cw = (CW - 12) / 4
_cx = XR - 6 - _cw
for _big, _lab in _cards:
    d.set_font("CairoK", size=13)
    d.set_text_color(*WHITE)
    d.set_xy(_cx, _y0 + 10.0)
    d.cell(_cw, 7, _big, align="C")
    d.set_font("Cairo", size=6.5)
    d.set_text_color(198, 214, 202)
    d.set_xy(_cx, _y0 + 17.6)
    d.multi_cell(_cw, 3.4, ar(_lab, wide=False), align="C")
    _cx -= _cw

d.set_y(_y0 + 38)

d.set_draw_color(*GOLD)
d.set_line_width(0.5)
d.line(M + 60, d.get_y(), XR - 60, d.get_y())
d.ln(3.2)
d.set_font("Cairo", size=7.4)
d.set_text_color(*GREY)
d.multi_cell(CW, 4.6, "نهاية الوثيقة · للاستفسار: قسم التخطيط والتطوير", align="C")

with open(PAGEMAP_FILE, "w") as _f:
    json.dump(NEW_PAGEMAP, _f)

BLOCKS_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "content.json")
with open(BLOCKS_FILE, "w", encoding="utf-8") as _f:
    json.dump(BLOCKS, _f, ensure_ascii=False, indent=1)

out = os.path.join(ROOT, "Sudan-Air-Support-Proposal-v2-AR.pdf")
if os.environ.get("PASS2") != "1" and NEW_PAGEMAP != PAGEMAP:
    # pass 2: rebuild with the freshly discovered page numbers
    import subprocess, sys
    env = dict(os.environ, PASS2="1")
    subprocess.run([sys.executable, os.path.abspath(__file__)], env=env, check=True)
    raise SystemExit(0)
d.output(out)
print("WROTE", out, os.path.getsize(out), "bytes,", d.pages_count, "pages")
