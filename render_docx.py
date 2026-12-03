# -*- coding: utf-8 -*-
""" renders neutral content blocks into a Word (.docx) document with native
   Arabic RTL support (Word shapes Arabic itself — no reshaper needed)."""
from docx import Document
from docx.shared import Pt, Mm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.section import WD_SECTION
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

NAVY = "16324F"
NAVY_D = "0E2237"
STEEL = "3D5A73"
ACCENT = "C8963E"
LIGHT = "EEF2F6"
LIGHTER = "F7F9FB"
GRAY = "5B6B7A"
LINE = "C9D4DE"
RED = "9E2B25"
REDBG = "F7ECEA"
INK = "22303C"
FONT = "Cairo"

TONES = {"gold": (LIGHT, ACCENT), "steel": (LIGHTER, STEEL), "red": (REDBG, RED)}

PPR_AFTER_BIDI = ('w:adjustRightInd', 'w:snapToGrid', 'w:spacing', 'w:ind',
                  'w:contextualSpacing', 'w:mirrorIndents', 'w:suppressOverlap',
                  'w:jc', 'w:textDirection', 'w:textAlignment', 'w:textboxTightWrap',
                  'w:outlineLvl', 'w:divId', 'w:cnfStyle', 'w:rPr', 'w:sectPr', 'w:pPrChange')
PPR_AFTER_SHD = ('w:tabs', 'w:suppressAutoHyphens', 'w:kinsoku', 'w:wordWrap',
                 'w:overflowPunct', 'w:topLinePunct', 'w:autoSpaceDE', 'w:autoSpaceDN',
                 'w:bidi') + PPR_AFTER_BIDI
PPR_AFTER_OUTLINE = ('w:divId', 'w:cnfStyle', 'w:rPr', 'w:sectPr', 'w:pPrChange')
TBLPR_AFTER_BIDI = ('w:tblStyleRowBandSize', 'w:tblStyleColBandSize', 'w:tblW', 'w:jc',
                    'w:tblCellSpacing', 'w:tblInd', 'w:tblBorders', 'w:shd', 'w:tblLayout',
                    'w:tblCellMar', 'w:tblLook', 'w:tblCaption', 'w:tblDescription', 'w:tblPrChange')
TBLPR_AFTER_BORDERS = ('w:shd', 'w:tblLayout', 'w:tblCellMar', 'w:tblLook',
                       'w:tblCaption', 'w:tblDescription', 'w:tblPrChange')
TCPR_AFTER_BORDERS = ('w:shd', 'w:noWrap', 'w:tcMar', 'w:textDirection', 'w:tcFitText',
                      'w:vAlign', 'w:hideMark', 'w:cellIns', 'w:cellDel', 'w:cellMerge', 'w:tcPrChange')


def _ins(parent, tag, successors):
    el = OxmlElement(tag)
    parent.insert_element_before(el, *successors)
    return el


def style_run(run, size=None, bold=None, color=None, name=FONT):
    run.font.name = name
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.insert(0, rFonts)
    for a in ('w:ascii', 'w:hAnsi', 'w:cs', 'w:eastAsia'):
        rFonts.set(qn(a), name)
    if size:
        run.font.size = Pt(size)
    if bold is not None:
        run.font.bold = bold
    if color:
        run.font.color.rgb = RGBColor.from_string(color)


def rtl(p, align=WD_ALIGN_PARAGRAPH.RIGHT):
    pPr = p._p.get_or_add_pPr()
    if pPr.find(qn('w:bidi')) is None:
        el = _ins(pPr, 'w:bidi', PPR_AFTER_BIDI)
        el.set(qn('w:val'), '1')
    p.alignment = align
    return p


def p_shade(p, fill):
    pPr = p._p.get_or_add_pPr()
    el = _ins(pPr, 'w:shd', PPR_AFTER_SHD)
    el.set(qn('w:val'), 'clear')
    el.set(qn('w:color'), 'auto')
    el.set(qn('w:fill'), fill)


def p_outline(p, lvl):
    pPr = p._p.get_or_add_pPr()
    el = _ins(pPr, 'w:outlineLvl', PPR_AFTER_OUTLINE)
    el.set(qn('w:val'), str(lvl))


def tbl_props(table):
    tbl = table._tbl
    tblPr = tbl.tblPr
    if tblPr is None:
        tblPr = OxmlElement('w:tblPr')
        tbl.insert(0, tblPr)
    return tblPr


def tbl_bidi(table):
    tblPr = tbl_props(table)
    if tblPr.find(qn('w:bidiVisual')) is None:
        _ins(tblPr, 'w:bidiVisual', TBLPR_AFTER_BIDI)
    lay = tblPr.find(qn('w:tblLayout'))
    if lay is None:
        lay = _ins(tblPr, 'w:tblLayout', TBLPR_AFTER_BORDERS)
    lay.set(qn('w:type'), 'fixed')


def tbl_borders(table, color=LINE, sz=4, none=False):
    tblPr = tbl_props(table)
    old = tblPr.find(qn('w:tblBorders'))
    if old is not None:
        tblPr.remove(old)
    b = _ins(tblPr, 'w:tblBorders', TBLPR_AFTER_BORDERS)
    for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        e = OxmlElement('w:' + edge)
        if none:
            e.set(qn('w:val'), 'none')
            e.set(qn('w:sz'), '0')
            e.set(qn('w:color'), 'auto')
        else:
            e.set(qn('w:val'), 'single')
            e.set(qn('w:sz'), str(sz))
            e.set(qn('w:space'), '0')
            e.set(qn('w:color'), color)
        b.append(e)


def cell_shade(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    el = _ins(tcPr, 'w:shd', TCPR_AFTER_BORDERS)
    el.set(qn('w:val'), 'clear')
    el.set(qn('w:color'), 'auto')
    el.set(qn('w:fill'), fill)


def cell_border_right(cell, color, sz=18):
    tcPr = cell._tc.get_or_add_tcPr()
    b = OxmlElement('w:tcBorders')
    r = OxmlElement('w:right')
    r.set(qn('w:val'), 'single')
    r.set(qn('w:sz'), str(sz))
    r.set(qn('w:space'), '0')
    r.set(qn('w:color'), color)
    b.append(r)
    tcPr.insert_element_before(b, *TCPR_AFTER_BORDERS)


def add_field(par, instr, size=7.5, color=GRAY):
    r = par.add_run()
    style_run(r, size=size, color=color)
    f1 = OxmlElement('w:fldChar'); f1.set(qn('w:fldCharType'), 'begin')
    it = OxmlElement('w:instrText'); it.set(qn('xml:space'), 'preserve'); it.text = instr
    f2 = OxmlElement('w:fldChar'); f2.set(qn('w:fldCharType'), 'end')
    r._r.append(f1); r._r.append(it); r._r.append(f2)


def build(content, out_path):
    doc = Document()
    doc.core_properties.title = content.DOC["title"]
    doc.core_properties.author = content.DOC["author"]

    # ---- defaults
    normal = doc.styles['Normal']
    normal.font.name = FONT
    normal.font.size = Pt(10)
    rPr = normal.element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts'); rPr.insert(0, rFonts)
    for a in ('w:ascii', 'w:hAnsi', 'w:cs', 'w:eastAsia'):
        rFonts.set(qn(a), FONT)
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.line_spacing = 1.35

    # ---- sections
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Mm(210), Mm(297)
    sec.left_margin = sec.right_margin = Mm(16)
    sec.top_margin, sec.bottom_margin = Mm(20), Mm(16)

    has_body = any(b[0] == "pagebreak" for b in content.BLOCKS)

    def attach_furniture(section):
        section.header.is_linked_to_previous = False
        section.footer.is_linked_to_previous = False
        ht = section.header.add_table(rows=1, cols=2, width=Mm(178))
        ht.autofit = False
        tbl_borders(ht, none=True)
        hr, hl = ht.rows[0].cells
        hr.width, hl.width = Mm(112), Mm(66)
        p = hr.paragraphs[0]; rtl(p)
        style_run(p.add_run(content.DOC["header_right"]), size=8, bold=True, color=STEEL)
        p2 = hl.paragraphs[0]; rtl(p2, WD_ALIGN_PARAGRAPH.LEFT)
        left_txt = content.DOC["header_left"]
        if "{page}" in left_txt:
            head, _ = left_txt.split("{page}")
            style_run(p2.add_run(head), size=7.5, color=GRAY)
            add_field(p2, "PAGE")
        else:
            style_run(p2.add_run(left_txt), size=7.5, color=GRAY)
        fp = section.footer.paragraphs[0]
        rtl(fp, WD_ALIGN_PARAGRAPH.CENTER)
        style_run(fp.add_run(content.DOC.get("footer",
                                             "سري — للاستخدام الداخلي وأغراض التفاوض")),
                  size=7.5, color=GRAY)

    if has_body:
        # ============================================================ cover
        for blk in content.BLOCKS:
            if blk[0] == "cover":
                continue
            if blk[0] == "pagebreak":
                break
            _emit(doc, blk, cover=True)
        # ============================================================ body
        sec2 = doc.add_section(WD_SECTION.NEW_PAGE)
        sec2.page_width, sec2.page_height = Mm(210), Mm(297)
        sec2.left_margin = sec2.right_margin = Mm(16)
        sec2.top_margin, sec2.bottom_margin = Mm(20), Mm(16)
        attach_furniture(sec2)
        started = False
        for blk in content.BLOCKS:
            if blk[0] == "pagebreak":
                if not started:
                    started = True
                continue
            if not started:
                continue
            _emit(doc, blk, cover=False)
    else:
        attach_furniture(sec)
        for blk in content.BLOCKS:
            if blk[0] == "cover":
                continue
            _emit(doc, blk, cover=False)
    doc.save(out_path)
    return out_path


def _emit(doc, blk, cover):
    kind = blk[0]
    if kind == "cover":
        return
    if kind == "ck":
        p = doc.add_paragraph(); rtl(p)
        style_run(p.add_run(blk[1]), size=14, bold=True, color=NAVY_D)
    elif kind == "ct":
        p = doc.add_paragraph(); rtl(p)
        style_run(p.add_run(blk[1]), size=22, bold=True, color=NAVY_D)
        p.paragraph_format.space_before = Pt(10)
    elif kind == "cs":
        p = doc.add_paragraph(); rtl(p)
        style_run(p.add_run(blk[1]), size=13, bold=True, color=STEEL)
    elif kind == "cn":
        p = doc.add_paragraph(); rtl(p)
        style_run(p.add_run(blk[1]), size=9, color=GRAY)
    elif kind == "h1":
        _key, _unused, text = (blk[1], None, blk[2]) if len(blk) > 2 else (None, None, blk[1])
        p = doc.add_paragraph(); rtl(p)
        p_shade(p, NAVY)
        p.paragraph_format.space_before = Pt(14)
        p.paragraph_format.space_after = Pt(10)
        style_run(p.add_run(text), size=14, bold=True, color="FFFFFF")
        p_outline(p, 0)
    elif kind == "h2":
        p = doc.add_paragraph(); rtl(p)
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(6)
        style_run(p.add_run(blk[1]), size=12.5, bold=True, color=NAVY)
        p_outline(p, 1)
    elif kind == "h3":
        p = doc.add_paragraph(); rtl(p)
        p.paragraph_format.space_before = Pt(8)
        p.paragraph_format.space_after = Pt(4)
        style_run(p.add_run(blk[1]), size=11, bold=True, color=STEEL)
    elif kind == "p":
        p = doc.add_paragraph(); rtl(p, WD_ALIGN_PARAGRAPH.JUSTIFY)
        style_run(p.add_run(blk[1]), size=10, color=INK)
    elif kind == "note":
        p = doc.add_paragraph(); rtl(p, WD_ALIGN_PARAGRAPH.JUSTIFY)
        style_run(p.add_run(blk[1]), size=9, color=GRAY)
    elif kind == "bullets":
        for item in blk[1]:
            p = doc.add_paragraph(); rtl(p, WD_ALIGN_PARAGRAPH.JUSTIFY)
            p.paragraph_format.right_indent = Pt(10)
            style_run(p.add_run("• " + item), size=10, color=INK)
    elif kind == "table":
        _table(doc, blk[1], blk[2], blk[3], blk[4])
    elif kind == "callout":
        _callout(doc, blk[1], blk[2], blk[3])
    elif kind == "toc":
        _toc(doc)
    elif kind == "spacer":
        sp = doc.add_paragraph(); rtl(sp)
        sp.paragraph_format.space_after = Pt(blk[1] * 2.8)
    elif kind == "pagebreak":
        p = doc.add_paragraph(); rtl(p)
        run = p.add_run()
        run.add_break(WD_BREAK.PAGE)
        run.font.size = Pt(1)
        p.paragraph_format.space_after = Pt(0)


def _table(doc, header, rows, widths, aligns):
    t = doc.add_table(rows=1 + len(rows), cols=len(header))
    t.autofit = False
    tbl_bidi(t)
    tbl_borders(t)
    amap = {"td": WD_ALIGN_PARAGRAPH.RIGHT, "td_c": WD_ALIGN_PARAGRAPH.CENTER,
            "td_b": WD_ALIGN_PARAGRAPH.RIGHT}
    # header
    for j, htext in enumerate(header):
        c = t.rows[0].cells[j]
        c.width = Mm(widths[j])
        cell_shade(c, NAVY)
        p = c.paragraphs[0]; rtl(p, WD_ALIGN_PARAGRAPH.CENTER)
        style_run(p.add_run(htext), size=9, bold=True, color="FFFFFF")
    # data
    for i, row in enumerate(rows):
        for j, val in enumerate(row):
            c = t.rows[i + 1].cells[j]
            c.width = Mm(widths[j])
            if i % 2 == 1:
                cell_shade(c, LIGHTER)
            p = c.paragraphs[0]
            rtl(p, amap.get(aligns.get(j, "td"), WD_ALIGN_PARAGRAPH.RIGHT))
            bold = aligns.get(j) == "td_b"
            style_run(p.add_run(str(val)), size=9, bold=bold, color=INK)
    sp = doc.add_paragraph(); rtl(sp); sp.paragraph_format.space_after = Pt(2)
    return t


def _callout(doc, title, body, tone):
    bg, bar = TONES.get(tone, TONES["gold"])
    t = doc.add_table(rows=1, cols=1)
    t.autofit = False
    tbl_bidi(t)
    tbl_borders(t, none=True)
    c = t.rows[0].cells[0]
    c.width = Mm(178)
    cell_shade(c, bg)
    cell_border_right(c, bar)
    p = c.paragraphs[0]; rtl(p)
    style_run(p.add_run(title), size=10.5, bold=True, color=NAVY_D)
    p2 = c.add_paragraph(); rtl(p2, WD_ALIGN_PARAGRAPH.JUSTIFY)
    style_run(p2.add_run(body), size=9.5, color=INK)
    sp = doc.add_paragraph(); rtl(sp); sp.paragraph_format.space_after = Pt(2)
    return t


def _toc(doc):
    p = doc.add_paragraph(); rtl(p)
    r = p.add_run()
    style_run(r, size=9, color=GRAY)
    b = OxmlElement('w:fldChar'); b.set(qn('w:fldCharType'), 'begin'); b.set(qn('w:dirty'), 'true')
    it = OxmlElement('w:instrText'); it.set(qn('xml:space'), 'preserve')
    it.text = 'TOC \\o "1-2" \\h \\z \\u'
    s = OxmlElement('w:fldChar'); s.set(qn('w:fldCharType'), 'separate')
    t = OxmlElement('w:t'); t.text = "الفهرس — يُحدَّث تلقائيًا عند الفتح في Word (أو Limits + F9)"
    e = OxmlElement('w:fldChar'); e.set(qn('w:fldCharType'), 'end')
    for el in (b, it, s, t, e):
        r._r.append(el)