# -*- coding: utf-8 -*-
"""Shared helpers: Arabic RTL shaping + reportlab document scaffolding.

Pipeline: logical Arabic text -> arabic_reshaper (contextual glyph forms)
-> python-bidi (visual reordering) -> reportlab Paragraph/Table (rendered LTR
as a pre-reordered string). Paragraphs are right-aligned to mimic RTL flow.
"""
import arabic_reshaper
from bidi.algorithm import get_display
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.lib import colors
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.enums import TA_RIGHT, TA_CENTER, TA_JUSTIFY
from reportlab.platypus import Paragraph, Table, TableStyle
from reportlab.lib.units import mm

FONT_DIR = "fonts/"

# ---------------------------------------------------------------- fonts
FONTS = {
    "ar": (FONT_DIR + "Cairo-Regular.ttf", FONT_DIR + "Cairo-Bold.ttf"),
    "arb": (FONT_DIR + "Cairo-SemiBold.ttf", FONT_DIR + "Cairo-Black.ttf"),
}
_registered = False


def register_fonts():
    global _registered
    if _registered:
        return
    pdfmetrics.registerFont(TTFont("Cairo", FONT_DIR + "Cairo-Regular.ttf"))
    pdfmetrics.registerFont(TTFont("Cairo-Semi", FONT_DIR + "Cairo-SemiBold.ttf"))
    pdfmetrics.registerFont(TTFont("Cairo-Bold", FONT_DIR + "Cairo-Bold.ttf"))
    pdfmetrics.registerFont(TTFont("Cairo-Black", FONT_DIR + "Cairo-Black.ttf"))
    from reportlab.pdfbase.pdfmetrics import registerFontFamily
    registerFontFamily("Cairo", normal="Cairo", bold="Cairo-Bold",
                       italic="Cairo", boldItalic="Cairo-Bold")
    registerFontFamily("CairoSemi", normal="Cairo-Semi", bold="Cairo-Black",
                       italic="Cairo-Semi", boldItalic="Cairo-Black")
    _registered = True


_reshaper = arabic_reshaper.ArabicReshaper()


def ar(text):
    """Logical (store-order) Arabic string -> display-order string."""
    if text is None:
        return ""
    s = str(text)
    return get_display(_reshaper.reshape(s))


# ---------------------------------------------------------------- palette
NAVY = colors.HexColor("#16324F")
NAVY_DARK = colors.HexColor("#0E2237")
STEEL = colors.HexColor("#3D5A73")
ACCENT = colors.HexColor("#C8963E")   # gold accent
LIGHT = colors.HexColor("#EEF2F6")
LIGHTER = colors.HexColor("#F7F9FB")
MIDGRAY = colors.HexColor("#5B6B7A")
LINEGRAY = colors.HexColor("#C9D4DE")
RED = colors.HexColor("#9E2B25")
GREEN = colors.HexColor("#2E6E4E")


# ---------------------------------------------------------------- styles
def styles():
    register_fonts()
    S = {}
    S["title"] = ParagraphStyle("title", fontName="Cairo-Black", fontSize=22,
                                leading=32, alignment=TA_RIGHT, textColor=NAVY_DARK)
    S["lh"] = ParagraphStyle("lh", fontName="Cairo-Black", fontSize=15.5, leading=24,
                             alignment=TA_RIGHT, textColor=NAVY_DARK)
    S["subtitle"] = ParagraphStyle("subtitle", fontName="Cairo-Semi", fontSize=13,
                                   leading=21, alignment=TA_RIGHT, textColor=STEEL)
    S["h1"] = ParagraphStyle("h1", fontName="Cairo-Black", fontSize=16, leading=24,
                             alignment=TA_RIGHT, textColor=colors.white,
                             backColor=NAVY, borderPadding=(6, 10, 6, 10),
                             spaceBefore=14, spaceAfter=10)
    S["h2"] = ParagraphStyle("h2", fontName="Cairo-Bold", fontSize=12.5, leading=19,
                             alignment=TA_RIGHT, textColor=NAVY,
                             spaceBefore=12, spaceAfter=6)
    S["h3"] = ParagraphStyle("h3", fontName="Cairo-Bold", fontSize=11, leading=17,
                             alignment=TA_RIGHT, textColor=STEEL,
                             spaceBefore=8, spaceAfter=4)
    S["body"] = ParagraphStyle("body", fontName="Cairo", fontSize=10.5, leading=18.5,
                               alignment=TA_JUSTIFY, textColor=colors.HexColor("#22303C"),
                               spaceAfter=6)
    S["bullet"] = ParagraphStyle("bullet", parent=S["body"], rightIndent=12,
                                 bulletIndent=2, spaceAfter=3)
    S["note"] = ParagraphStyle("note", fontName="Cairo", fontSize=9.5, leading=16,
                               alignment=TA_JUSTIFY, textColor=MIDGRAY, spaceAfter=6)
    S["callout_t"] = ParagraphStyle("callout_t", fontName="Cairo-Bold", fontSize=10.5,
                                    leading=17, alignment=TA_RIGHT, textColor=NAVY_DARK)
    S["callout_b"] = ParagraphStyle("callout_b", fontName="Cairo", fontSize=10,
                                    leading=16.5, alignment=TA_JUSTIFY,
                                    textColor=colors.HexColor("#22303C"))
    # table cell styles
    S["th"] = ParagraphStyle("th", fontName="Cairo-Bold", fontSize=9.5, leading=14.5,
                             alignment=TA_CENTER, textColor=colors.white)
    S["td"] = ParagraphStyle("td", fontName="Cairo", fontSize=9.5, leading=15,
                             alignment=TA_RIGHT, textColor=colors.HexColor("#22303C"))
    S["td_c"] = ParagraphStyle("td_c", parent=S["td"], alignment=TA_CENTER)
    S["td_b"] = ParagraphStyle("td_b", parent=S["td"], fontName="Cairo-Bold")
    S["td_navy"] = ParagraphStyle("td_navy", parent=S["td"], fontName="Cairo-Bold",
                                  textColor=NAVY_DARK)
    return S


# ---------------------------------------------------------------- RTL table
def rtl_table(header, rows, widths, S, align_map=None, font_size=9,
              header_bg=NAVY, zebra=True, row_heights=None, pad=4):
    """Build an RTL table. header/rows are in LOGICAL order (first logical
    column appears RIGHTMOST). align_map: dict col_index->ParagraphStyle key."""
    n = len(header)
    if align_map is None:
        align_map = {i: "td_c" for i in range(n)}

    def cell(text, style_key, hdr=False):
        st = S["th"] if hdr else S[style_key]
        if isinstance(text, Paragraph):
            return text
        return Paragraph(ar(text), st)

    data = [[cell(h, None, hdr=True) for h in header]]
    for r in rows:
        data.append([cell(c, align_map[i]) for i, c in enumerate(r)])
    # reverse columns for visual (LTR) order -> logical col 0 renders rightmost
    data = [row[::-1] for row in data]

    t = Table(data, colWidths=[w * mm for w in reversed(list(widths))],
              repeatRows=1, rowHeights=row_heights)
    cmds = [
        ("BACKGROUND", (0, 0), (-1, 0), header_bg),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), pad),
        ("BOTTOMPADDING", (0, 0), (-1, -1), pad),
        ("LEFTPADDING", (0, 0), (-1, -1), 5),
        ("RIGHTPADDING", (0, 0), (-1, -1), 5),
        ("GRID", (0, 0), (-1, -1), 0.5, LINEGRAY),
        ("LINEBELOW", (0, 0), (-1, 0), 0.8, header_bg),
    ]
    if zebra:
        for i in range(1, len(data)):
            if i % 2 == 0:
                cmds.append(("BACKGROUND", (0, i), (-1, i), LIGHTER))
    t.setStyle(TableStyle(cmds))
    return t


def callout(title, body, S, bg=LIGHT, bar=ACCENT, width=None):
    """Colored callout box with a right accent bar (RTL feel)."""
    inner = [[Paragraph(ar(title), S["callout_t"])],
             [Paragraph(ar(body), S["callout_b"])]]
    t = Table(inner, colWidths=[width] if width else None)
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), bg),
        ("LINEAFTER", (0, 0), (0, -1), 3, bar),
        ("TOPPADDING", (0, 0), (-1, -1), 6),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
        ("LEFTPADDING", (0, 0), (-1, -1), 10),
        ("RIGHTPADDING", (0, 0), (-1, -1), 10),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
    ]))
    return t


def bullets(items, S, bullet_char="•"):
    out = []
    for it in items:
        out.append(Paragraph(ar(it), S["bullet"], bulletText=bullet_char))
    return out