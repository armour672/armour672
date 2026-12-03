# -*- coding: utf-8 -*-
"""Builds all four deliverables: proposal + pricing annex, in PDF and DOCX."""
import os
import content_proposal, content_annex
import render_pdf, render_docx

OUT = "deliverables"
JOBS_PDF = [
    (content_proposal, f"{OUT}/Sudan-Air-Support-Proposal-v2.2-AR.pdf", "toc_map_proposal.json"),
    (content_annex, f"{OUT}/Pricing-Annex-v2.1-AR_Bo105-Mi17-UAV.pdf", "toc_map_annex.json"),
]
JOBS_DOCX = [
    (content_proposal, f"{OUT}/Sudan-Air-Support-Proposal-v2.2-AR.docx"),
    (content_annex, f"{OUT}/Pricing-Annex-v2.1-AR_Bo105-Mi17-UAV.docx"),
]

if __name__ == "__main__":
    import pymupdf
    for content, path, mapfile in JOBS_PDF:
        m = render_pdf.build_two_pass(content, path, mapfile)
        print("PDF ", path, "pages:", len(pymupdf.open(path)), "map:", m)
    for content, path in JOBS_DOCX:
        render_docx.build(content, path)
        print("DOCX", path)