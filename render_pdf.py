# -*- coding: utf-8 -*-
"""Renders neutral content blocks into the styled Arabic RTL PDF (reportlab).
Two-pass support: pass 1 records section page numbers, pass 2 fills the TOC."""
import os
import rtl_helpers as R
from rtl_helpers import ar
from reportlab.platypus import (BaseDocTemplate, PageTemplate, Frame,
                                Paragraph, Spacer, Table, TableStyle,
                                NextPageTemplate, PageBreak)
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.lib import colors

PAGE_MAP = {}


class SecHead(Paragraph):
    key = None

    def drawOn(self, canv, x, y, **kw):
        if self.key:
            PAGE_MAP[self.key] = canv.getPageNumber()
        return super().drawOn(canv, x, y, **kw)


S = R.styles()
M = 16
W = 210 - 2 * M
TONES = {"gold": (R.LIGHT, R.ACCENT), "steel": (R.LIGHTER, R.STEEL),
         "red": (colors.HexColor("#F7ECEA"), R.RED)}


def make_furniture(doc_meta):
    def furniture(canv, doc):
        canv.saveState()
        w, h = A4
        canv.setFont("Cairo-Semi", 8)
        canv.setFillColor(R.MIDGRAY)
        canv.drawRightString(w - M * mm, h - 11 * mm, ar(doc_meta["header_right"]))
        canv.drawString(M * mm, h - 11 * mm,
                        ar(doc_meta["header_left"].replace("{page}", str(doc.page))))
        canv.setStrokeColor(R.LINEGRAY)
        canv.setLineWidth(0.6)
        canv.line(M * mm, h - 13 * mm, w - M * mm, h - 13 * mm)
        canv.restoreState()
    return furniture


def make_cover_furniture(canv, doc):
    canv.saveState()
    w, h = A4
    canv.setStrokeColor(R.NAVY)
    canv.setLineWidth(2)
    canv.line(M * mm, h - 30 * mm, w - M * mm, h - 30 * mm)
    canv.setStrokeColor(R.ACCENT)
    canv.setLineWidth(1)
    canv.line(M * mm, 22 * mm, w - M * mm, 22 * mm)
    canv.setFont("Cairo", 8)
    canv.setFillColor(R.MIDGRAY)
    canv.drawCentredString(w / 2, 16 * mm, ar("سري — للاستخدام الداخلي وأغراض التفاوض"))
    canv.restoreState()


def toc_flowable(toc_map, labels):
    rows = []
    for key, label in labels.items():
        num = "01" if key.startswith("s") and key[1:].isdigit() else "—"
        if key.startswith("s"):
            num = key[1:].zfill(2)
        rows.append([num, label, toc_map.get(key, "—")])
    return R.rtl_table(["", "القسم", "صفحة"], rows, [14, 138, 30], S,
                       align_map={0: "td_b", 1: "td", 2: "td_c"})


def build(content, out_path, toc_map=None):
    PAGE_MAP.clear()
    toc_map = toc_map or {}
    labels = getattr(content, "TOC_LABELS", {})
    frame = Frame(M * mm, 16 * mm, W * mm, A4[1] - 36 * mm, id="f")
    cframe = Frame(M * mm, 26 * mm, W * mm, A4[1] - 56 * mm, id="cf")
    doc = BaseDocTemplate(out_path, pagesize=A4,
                          rightMargin=M * mm, leftMargin=M * mm,
                          topMargin=20 * mm, bottomMargin=16 * mm,
                          title=content.DOC["title"], author=content.DOC["author"])
    doc.addPageTemplates([
        PageTemplate(id="cover", frames=[cframe], onPage=make_cover_furniture),
        PageTemplate(id="body", frames=[frame], onPage=make_furniture(content.DOC)),
    ])
    E = []
    in_cover = True
    for blk in content.BLOCKS:
        kind = blk[0]
        if kind == "cover":
            in_cover = True
            continue
        if kind == "pagebreak":
            if in_cover:
                E.append(NextPageTemplate("body"))
                E.append(PageBreak())
                in_cover = False
            continue
        if kind in ("ck", "ct", "cs", "cn") and not in_cover:
            pass
        if kind == "ck":
            E.append(Paragraph(ar(blk[1]), S["subtitle"]))
        elif kind == "ct":
            E.append(Paragraph(ar(blk[1]), S["title"]))
        elif kind == "cs":
            E.append(Paragraph(ar(blk[1]), S["subtitle"]))
        elif kind == "cn":
            E.append(Paragraph(ar(blk[1]), S["note"]))
        elif kind == "h1":
            p = SecHead(ar(blk[2]), S["h1"])
            p.key = blk[1]
            E.append(p)
        elif kind == "h2":
            E.append(Paragraph(ar(blk[1]), S["h2"]))
        elif kind == "h3":
            E.append(Paragraph(ar(blk[1]), S["h3"]))
        elif kind == "p":
            E.append(Paragraph(ar(blk[1]), S["body"]))
        elif kind == "note":
            E.append(Paragraph(ar(blk[1]), S["note"]))
        elif kind == "bullets":
            E.extend(R.bullets(blk[1], S))
        elif kind == "table":
            E.append(R.rtl_table(blk[1], blk[2], blk[3], S, align_map=blk[4]))
        elif kind == "callout":
            bg, bar = TONES.get(blk[3], TONES["gold"])
            E.append(R.callout(blk[1], blk[2], S, bg=bg, bar=bar, width=W * mm))
        elif kind == "toc":
            E.append(toc_flowable(toc_map, labels))
        elif kind == "spacer":
            E.append(Spacer(1, blk[1] * mm))
    doc.build(E)
    return dict(PAGE_MAP)


def build_two_pass(content, out_path, mapfile="toc_map.json"):
    toc = {}
    if os.path.exists(mapfile):
        old = _read(mapfile)
        if old.get("_owner") == content.__name__:
            toc = {k: v for k, v in old.items() if not k.startswith("_")}
    m = build(content, out_path, toc)
    old = _read(mapfile) if os.path.exists(mapfile) else {}
    if old.get("_owner") != content.__name__ or any(old.get(k) != v for k, v in m.items()):
        _write(mapfile, {**m, "_owner": content.__name__, "_attempt": 1})
        m2 = build(content, out_path, m)
        if any(m.get(k) != v for k, v in m2.items()):
            _write(mapfile, {**m2, "_owner": content.__name__, "_attempt": 2})
            m3 = build(content, out_path, m2)
            return m3
        return m2
    return m


def _read(p):
    import json
    return json.load(open(p, encoding="utf-8"))


def _write(p, d):
    import json
    json.dump(d, open(p, "w", encoding="utf-8"))