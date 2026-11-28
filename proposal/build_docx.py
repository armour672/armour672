# -*- coding: utf-8 -*-
"""
مولّد نسخة Word (DOCX) من نفس محتوى الـPDF.
يقرأ content.json الذي يُنتجه build.py، فلا يوجد محتوى مكتوب مرتين.
"""
import json
import os

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)

GREEN_DEEP = "0C3422"
GREEN = "166534"
GREEN_SOFT = "E2F2E6"
SAND = "F6F0E4"
GOLD = "B08A3A"
INK = "1A221E"
GREY = "68706C"
LINE = "CED6D0"

AR_FONT = "Cairo"
LATIN_FONT = "Cairo"


# --------------------------------------------------------------- helpers
def set_rtl(par):
    pPr = par._p.get_or_add_pPr()
    bidi = OxmlElement("w:bidi")
    pPr.append(bidi)


def style_run(run, size=11, bold=False, color=INK, font=AR_FONT):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.name = font
    run.font.color.rgb = RGBColor.from_string(color)
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rFonts.set(qn(attr), font)
    # complex-script size/bold so Arabic honours the same values
    szCs = OxmlElement("w:szCs")
    szCs.set(qn("w:val"), str(int(size * 2)))
    rPr.append(szCs)
    if bold:
        bCs = OxmlElement("w:bCs")
        rPr.append(bCs)
    rtl = OxmlElement("w:rtl")
    rPr.append(rtl)


def shade(cell, hex_fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_fill)
    tcPr.append(shd)


def cell_borders(cell, color=LINE, size=4):
    tcPr = cell._tc.get_or_add_tcPr()
    borders = OxmlElement("w:tcBorders")
    for edge in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), str(size))
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color)
        borders.append(el)
    tcPr.append(borders)


def par_border_bottom(par, color=GOLD, size=8):
    pPr = par._p.get_or_add_pPr()
    pbdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(size))
    bottom.set(qn("w:space"), "4")
    bottom.set(qn("w:color"), color)
    pbdr.append(bottom)
    pPr.append(pbdr)


def par_shade(par, hex_fill):
    pPr = par._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_fill)
    pPr.append(shd)


def add_par(doc, text, size=11, bold=False, color=INK, align=WD_ALIGN_PARAGRAPH.RIGHT,
            space_before=0, space_after=4, line=1.5, indent_right=0, style=None):
    p = doc.add_paragraph(style=style) if style else doc.add_paragraph()
    set_rtl(p)
    p.alignment = align
    pf = p.paragraph_format
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    pf.line_spacing = line
    if indent_right:
        pf.right_indent = Cm(indent_right)
    # bidi runs: keep numbers LTR inside RTL paragraph
    run = p.add_run(text)
    style_run(run, size=size, bold=bold, color=color)
    return p


def add_field(par, instr):
    run = par.add_run()
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr_el = OxmlElement("w:instrText")
    instr_el.set(qn("xml:space"), "preserve")
    instr_el.text = instr
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    txt = OxmlElement("w:t")
    txt.text = "1"
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    for el in (fld_begin, instr_el, fld_sep, txt, fld_end):
        run._r.append(el)
    style_run(run, size=8, color=GREY)


def _tbl_set(tblPr, tag, **attrs):
    """Set a single tblPr child, replacing any existing one (keeps schema order)."""
    for old in tblPr.findall(qn(f"w:{tag}")):
        tblPr.remove(old)
    el = OxmlElement(f"w:{tag}")
    for k, v in attrs.items():
        el.set(qn(f"w:{k}"), str(v))
    return el


def set_col_widths(table, widths_cm, rtl=True):
    table.autofit = False
    tblPr = table._tbl.tblPr

    # RTL table so the first column renders on the right
    tblPr.remove(tblPr.find(qn("w:bidiVisual"))) if tblPr.find(qn("w:bidiVisual")) is not None else None
    if rtl:
        bv = _tbl_set(tblPr, "bidiVisual")
        tblPr.insert(0, bv)

    tblW = _tbl_set(tblPr, "tblW", w=int(sum(widths_cm) * 567), type="dxa")
    layout = _tbl_set(tblPr, "tblLayout", type="fixed")

    # ordered insert: tblW before jc/borders, tblLayout after shd, before look
    jc = tblPr.find(qn("w:jc"))
    look = tblPr.find(qn("w:tblLook"))
    if look is not None:
        look.addprevious(layout)
    else:
        tblPr.append(layout)
    if jc is not None:
        jc.addprevious(tblW)
    else:
        tblPr.insert(0, tblW)

    grid = table._tbl.find(qn("w:tblGrid"))
    if grid is not None:
        for gc, w in zip(grid.findall(qn("w:gridCol")), widths_cm):
            gc.set(qn("w:w"), str(int(w * 567)))
    for row in table.rows:
        for cell, w in zip(row.cells, widths_cm):
            cell.width = Cm(w)


def add_toc_field(doc):
    """Word-native TOC that the user can refresh with F9."""
    p = doc.add_paragraph()
    set_rtl(p)
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run = p.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = r'TOC \o "1-2" \h \z \u'
    sep = OxmlElement("w:fldChar")
    sep.set(qn("w:fldCharType"), "separate")
    hint = OxmlElement("w:t")
    hint.text = "اضغط F9 لتحديث الفهرس"
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    for el in (begin, instr, sep, hint, end):
        run._r.append(el)
    style_run(run, size=10, color=GREY)


# --------------------------------------------------------------- build
blocks = json.load(open(os.path.join(HERE, "content.json"), encoding="utf-8"))

doc = Document()

# page setup: A4, RTL section
sec = doc.sections[0]
sec.page_width = Cm(21.0)
sec.page_height = Cm(29.7)
sec.top_margin = Cm(2.0)
sec.bottom_margin = Cm(1.8)
sec.left_margin = Cm(1.7)
sec.right_margin = Cm(1.7)
sectPr = sec._sectPr
bidi = OxmlElement("w:bidi")
sectPr.append(bidi)

# default paragraph style
normal = doc.styles["Normal"]
normal.font.name = AR_FONT
normal.font.size = Pt(11)
rPr = normal.element.get_or_add_rPr()
rFonts = OxmlElement("w:rFonts")
for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
    rFonts.set(qn(attr), AR_FONT)
rPr.append(rFonts)

# cover page: no header/footer
sec.different_first_page_header_footer = True

# header / footer
hdr = sec.header.paragraphs[0]
set_rtl(hdr)
hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
hr = hdr.add_run("شركة الطيّان  ·  قسم التخطيط والتطوير")
style_run(hr, size=8, color=GREY)

ftr = sec.footer.paragraphs[0]
set_rtl(ftr)
ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
fr = ftr.add_run("سري — للاستخدام الداخلي وأغراض التفاوض   ·   صفحة ")
style_run(fr, size=8, color=GREY)
add_field(ftr, "PAGE")

# ------------------------------------------------------------- cover
cover = next(b for b in blocks if b["kind"] == "cover")
for _ in range(3):
    add_par(doc, "", size=11)

p = add_par(doc, cover["org"], size=10, bold=True, color=GOLD, align=WD_ALIGN_PARAGRAPH.RIGHT)
add_par(doc, cover["kicker"], size=13, bold=True, color=GREEN_DEEP, space_before=6, space_after=2)
add_par(doc, cover["title"], size=27, bold=True, color=GREEN_DEEP, space_after=10, line=1.35)
rule = add_par(doc, "", space_after=10)
par_border_bottom(rule, color=GOLD, size=12)
add_par(doc, cover["tagline"], size=12, color=GREY, space_after=24, line=1.5)

meta = cover["meta"]
tbl = doc.add_table(rows=2, cols=len(meta))
tbl.alignment = WD_TABLE_ALIGNMENT.RIGHT
for i, (label, value) in enumerate(meta):
    c1 = tbl.cell(0, i)
    c2 = tbl.cell(1, i)
    for c in (c1, c2):
        shade(c, SAND)
        cell_borders(c, color=SAND)
    p1 = c1.paragraphs[0]
    set_rtl(p1)
    p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    style_run(p1.add_run(label), size=8.5, color=GOLD)
    p2 = c2.paragraphs[0]
    set_rtl(p2)
    p2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    style_run(p2.add_run(value), size=10.5, bold=True, color=GREEN_DEEP)

add_par(doc, "", size=11)
add_par(doc, "سري · النسخة 2.0 · نوفمبر 2026", size=9, color=GREY,
        align=WD_ALIGN_PARAGRAPH.CENTER, space_before=18)
add_par(doc, "ملاحظة طباعية: إن لم يكن خط Cairo مثبّتًا على جهازك، سيعرض Word بديلًا عربيًا تلقائيًا. "
             "الخطوط الثلاثة مرفقة في مجلد fonts/ بجانب هذا الملف.",
        size=8, color=GREY, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=6)

doc.add_page_break()

# ------------------------------------------------------------- body
skip_first_break = True
for b in blocks:
    k = b["kind"]

    if k == "cover":
        continue

    if k == "pagebreak":
        if skip_first_break:
            skip_first_break = False
            continue
        doc.add_page_break()
        continue

    skip_first_break = False

    if k == "h1":
        p = add_par(doc, b["text"], size=20, bold=True, color=GREEN_DEEP,
                    space_after=10, style="Heading 1")
        p.paragraph_format.keep_with_next = True

    elif k == "section":
        p = add_par(doc, f'{b["num"]}   ·   {b["title"]}', size=17, bold=True,
                    color="FFFFFF", space_before=8, space_after=10, style="Heading 1")
        par_shade(p, GREEN_DEEP)
        p.paragraph_format.line_spacing = 1.9
        p.paragraph_format.keep_with_next = True

    elif k == "h2":
        p = add_par(doc, b["text"], size=13, bold=True, color=GREEN_DEEP,
                    space_before=12, space_after=4, style="Heading 2")
        p.paragraph_format.keep_with_next = True

    elif k == "p":
        color = {"grey": GREY, "green": GREEN_DEEP, "ink": INK}[b.get("color", "ink")]
        add_par(doc, b["text"], size=11, bold=b.get("bold", False), color=color,
                space_after=6, line=1.6)

    elif k == "bullets":
        for item in b["items"]:
            p = doc.add_paragraph(style="List Bullet")
            set_rtl(p)
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            pf = p.paragraph_format
            pf.right_indent = Cm(0.4)
            pf.space_after = Pt(3)
            pf.line_spacing = 1.55
            style_run(p.add_run(item), size=11, color=INK)

    elif k == "callout":
        if b.get("title"):
            p = add_par(doc, b["title"], size=11.5, bold=True, color=GREEN_DEEP,
                        space_before=10, space_after=2)
            par_shade(p, GREEN_SOFT)
            par_border_bottom(p, color=GOLD, size=6)
        if b.get("body"):
            p = add_par(doc, b["body"], size=10.5, color=INK, space_after=10, line=1.55)
            par_shade(p, GREEN_SOFT)

    elif k == "kpis":
        cards = b["cards"]
        t = doc.add_table(rows=3, cols=len(cards))
        t.alignment = WD_TABLE_ALIGNMENT.RIGHT
        for i, (big, label, *rest) in enumerate(cards):
            note = rest[0] if rest else ""
            for r in range(3):
                c = t.cell(r, i)
                shade(c, GREEN_SOFT)
                cell_borders(c, color="FFFFFF", size=8)
            c0 = t.cell(0, i).paragraphs[0]
            set_rtl(c0)
            c0.alignment = WD_ALIGN_PARAGRAPH.CENTER
            style_run(c0.add_run(big), size=16, bold=True, color=GREEN)
            c1 = t.cell(1, i).paragraphs[0]
            set_rtl(c1)
            c1.alignment = WD_ALIGN_PARAGRAPH.CENTER
            style_run(c1.add_run(label), size=9.5, bold=True, color=GREEN_DEEP)
            c2 = t.cell(2, i).paragraphs[0]
            set_rtl(c2)
            c2.alignment = WD_ALIGN_PARAGRAPH.CENTER
            style_run(c2.add_run(note), size=8.5, color=GREY)
        add_par(doc, "", size=6, space_after=0)

    elif k == "toc":
        for num, title, page in b["items"]:
            p = doc.add_paragraph()
            set_rtl(p)
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            pf = p.paragraph_format
            pf.space_after = Pt(3)
            pf.line_spacing = 1.4
            label = f'{num}   ' if num else "      "
            style_run(p.add_run(label), size=10, bold=True, color=GREEN)
            style_run(p.add_run(title), size=10.5, color=INK)
            style_run(p.add_run(f"   ({page})" if page else ""), size=9, color=GREY)
        add_par(doc, "فهرس تلقائي — اضغط Ctrl+A ثم F9 لتحديثه في Word", size=9,
                color=GREY, space_before=8, space_after=2)
        add_toc_field(doc)

    elif k == "table":
        headers = b["headers"]
        rows = b["rows"]
        center = set(b.get("center", []))
        bold_first = b.get("bold_first", False)
        n = len(headers)
        t = doc.add_table(rows=1, cols=n)
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        t.autofit = True
        widths = b.get("widths")
        # header row
        for i, h in enumerate(headers):
            c = t.rows[0].cells[i]
            shade(c, GREEN_DEEP)
            cell_borders(c, color="FFFFFF", size=6)
            p = c.paragraphs[0]
            set_rtl(p)
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            style_run(p.add_run(h), size=9, bold=True, color="FFFFFF")
        for ri, row in enumerate(rows):
            cells = t.add_row().cells
            for ci, val in enumerate(row):
                c = cells[ci]
                if ri % 2 == 1:
                    shade(c, "F7FAF7")
                cell_borders(c)
                p = c.paragraphs[0]
                set_rtl(p)
                p.alignment = (WD_ALIGN_PARAGRAPH.CENTER if ci in center
                               else WD_ALIGN_PARAGRAPH.RIGHT)
                style_run(p.add_run(val), size=8.5,
                          bold=(bold_first and ci == 0), color=INK)
        if widths:
            total = sum(widths)
            usable = 17.6  # cm, inside margins
            set_col_widths(t, [usable * (w / total) for w in widths])
        add_par(doc, "", size=6, space_after=2)

cp = doc.core_properties
cp.title = "مقترح شراكة استراتيجية وتشغيلية — الإسناد الجوي لقطاعي المعادن والطاقة والنفط في السودان"
cp.subject = "النسخة الاستثمارية 2.0"
cp.author = "شركة الطيّان — قسم التخطيط والتطوير"
cp.category = "سري — للاستخدام الداخلي"
cp.comments = "أرقام استرشادية؛ لا تُعدّ عرضًا ملزمًا."
cp.language = "ar-SD"

out = os.path.join(ROOT, "Sudan-Air-Support-Proposal-v2-AR.docx")
doc.save(out)
print("WROTE", out, os.path.getsize(out), "bytes")
