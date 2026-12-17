#!/usr/bin/env python3
"""Build an ATS-friendly CV or cover letter as a Word (.docx) file from a JSON spec.

Style: Calibri, dark green headings over a thin green rule, single column,
no tables, text boxes, headers or footers (contact details sit in the body so
applicant tracking systems read them), real Word bullets.

Usage:
    python build_docx.py <spec.json> <out.docx>

Spec format (inline **bold** is supported in any text field):

CV:
{
  "type": "cv",
  "header": {"name": "...", "headline": "...", "keywords": "...", "contact": "..."},
  "sections": [
    {"title": "Professional Summary", "paragraphs": ["...", "..."]},
    {"title": "Core Competencies", "labeled": [["Label", "text"], ...]},
    {"title": "Professional Experience", "roles": [
       {"org": "Company  |  City, ST", "dates": "Jan 2024 to Present",
        "subtitle": "Title   ·   scope", "bullets": ["...", "..."]},
       {"org": "Consulting Firm  |  City, ST", "dates": "Jan 2015 to Dec 2023",
        "subtitle": "Placed with clients across ...",
        "assignments": [
          {"heading": "Client Assignment: Sector, Client, Scale", "role": "Title   ·   scope",
           "groups": [{"label": "Technical Execution", "bullets": ["..."]},
                      {"label": "Leadership", "bullets": ["..."]}]}
        ]}
    ]},
    {"title": "Education & Certifications", "paragraphs": ["..."]}
  ]
}

Cover letter:
{
  "type": "cover",
  "header": {"name": "...", "contact": "..."},
  "date": "January 15, 2027",
  "body": [{"p": "Dear Hiring Manager,"}, {"p": "..."},
           {"bullets": ["**Lead-in:** text", ...]}, {"p": "..."}],
  "closing": "Kind regards,",
  "signature": "Your Name"
}
"""
import json
import re
import sys

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor, Twips

FONT = "Calibri"
GREEN = RGBColor(0x2D, 0x6A, 0x4F)
GREEN_LIGHT = RGBColor(0x40, 0x91, 0x6C)
INK = RGBColor(0x1A, 0x1A, 0x1A)
GREY = RGBColor(0x55, 0x55, 0x55)
GREY_DATE = RGBColor(0x66, 0x66, 0x66)
RIGHT_TAB = Twips(10512)


def _font(run, size, color=INK, bold=False, italic=False):
    run.font.name = FONT
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rfonts.set(qn(attr), FONT)
    run.font.size = Pt(size)
    run.font.color.rgb = color
    run.font.bold = bold
    run.font.italic = italic


def _spacing(p, before=0, after=0, line=None):
    pf = p.paragraph_format
    pf.space_before = Twips(before)
    pf.space_after = Twips(after)
    if line:
        pf.line_spacing = line


def _rich(p, text, size, color=INK, italic=False, bold_color=None):
    """Add text with **bold** spans."""
    for i, part in enumerate(re.split(r"\*\*", text)):
        if not part:
            continue
        bold = i % 2 == 1
        _font(p.add_run(part), size, (bold_color or color) if bold else color,
              bold=bold, italic=italic)


def _rule(p):
    ppr = p._p.get_or_add_pPr()
    bdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    for k, v in (("w:val", "single"), ("w:sz", "6"), ("w:space", "2"), ("w:color", "40916C")):
        bottom.set(qn(k), v)
    bdr.append(bottom)
    ppr.append(bdr)


def _base_doc(top=600, side=864, line=1.0):
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Twips(12240), Twips(15840)
    sec.top_margin = sec.bottom_margin = Twips(top)
    sec.left_margin = sec.right_margin = Twips(side)
    normal = doc.styles["Normal"]
    normal.font.name = FONT
    normal.font.size = Pt(10)
    normal.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.line_spacing = line
    doc.styles["List Bullet"].paragraph_format.line_spacing = line
    return doc


def _centered(doc, text, size, color, bold=False, after=16):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _spacing(p, 0, after)
    _font(p.add_run(text), size, color, bold=bold)
    return p


def _header(doc, h):
    _centered(doc, h["name"].upper(), 22, GREEN, bold=True, after=26)
    if h.get("headline"):
        _centered(doc, h["headline"], 10.5, GREEN, bold=True)
    if h.get("keywords"):
        _centered(doc, h["keywords"], 10, GREY)
    _centered(doc, h["contact"], 9.5, GREY, after=60)


def _section_title(doc, title):
    p = doc.add_paragraph()
    p.paragraph_format.keep_with_next = True
    _spacing(p, 130, 50)
    _rule(p)
    _font(p.add_run(title.upper()), 11, GREEN, bold=True)


def _bullet(doc, text, size=10, before=10, after=10, indent=360):
    p = doc.add_paragraph(style="List Bullet")
    _spacing(p, before, after)
    p.paragraph_format.left_indent = Twips(indent)
    p.paragraph_format.first_line_indent = Twips(-220)
    _rich(p, text, size, bold_color=INK)
    return p


def build_cv(spec):
    doc = _base_doc()
    _header(doc, spec["header"])
    for sec in spec["sections"]:
        _section_title(doc, sec["title"])
        for text in sec.get("paragraphs", []):
            p = doc.add_paragraph()
            _spacing(p, 18, 18)
            _rich(p, text, 10)
        for label, text in sec.get("labeled", []):
            p = doc.add_paragraph()
            _spacing(p, 18, 18)
            _font(p.add_run(label + ":  "), 10, GREEN, bold=True)
            _rich(p, text, 10)
        for text in sec.get("bullets", []):
            _bullet(doc, text)
        for role in sec.get("roles", []):
            p = doc.add_paragraph()
            p.paragraph_format.keep_with_next = True
            p.paragraph_format.tab_stops.add_tab_stop(RIGHT_TAB, WD_TAB_ALIGNMENT.RIGHT)
            _spacing(p, 100, 10)
            _font(p.add_run(role["org"]), 10.5, INK, bold=True)
            if role.get("dates"):
                _font(p.add_run("\t" + role["dates"]), 10, GREY_DATE)
            if role.get("subtitle"):
                p = doc.add_paragraph()
                p.paragraph_format.keep_with_next = True
                _spacing(p, 0, 30)
                _rich(p, role["subtitle"], 10, GREEN_LIGHT, italic=True)
            for b in role.get("bullets", []):
                _bullet(doc, b)
            for a in role.get("assignments", []):
                p = doc.add_paragraph()
                p.paragraph_format.keep_with_next = True
                _spacing(p, 100, 10)
                _font(p.add_run(a["heading"]), 10.5, INK, bold=True)
                if a.get("role"):
                    p = doc.add_paragraph()
                    p.paragraph_format.keep_with_next = True
                    _spacing(p, 0, 30)
                    _rich(p, a["role"], 10, GREEN_LIGHT, italic=True)
                for g in a.get("groups", []):
                    p = doc.add_paragraph()
                    p.paragraph_format.keep_with_next = True
                    _spacing(p, 50, 10)
                    _font(p.add_run(g["label"]), 10, GREEN_LIGHT, bold=True)
                    for b in g["bullets"]:
                        _bullet(doc, b)
    return doc


def build_cover(spec):
    doc = _base_doc(top=900, side=1080)
    h = spec["header"]
    _centered(doc, h["name"].upper(), 22, GREEN, bold=True, after=26)
    p = _centered(doc, h["contact"], 10, GREY, after=60)
    _rule(p)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    _spacing(p, 240, 200)
    _font(p.add_run(spec["date"]), 11, INK)
    for block in spec["body"]:
        if "p" in block:
            p = doc.add_paragraph()
            _spacing(p, 0, 160, line=1.08)
            _rich(p, block["p"], 11, bold_color=GREEN)
        else:
            for i, b in enumerate(block["bullets"]):
                last = i == len(block["bullets"]) - 1
                bp = _bullet(doc, b, size=11, before=0, after=160 if last else 80, indent=400)
                bp.paragraph_format.line_spacing = 1.08
    p = doc.add_paragraph()
    _spacing(p, 120, 360)
    _font(p.add_run(spec.get("closing", "Kind regards,")), 11, INK)
    p = doc.add_paragraph()
    _font(p.add_run(spec.get("signature", "")), 11, INK, bold=True)
    return doc


def main():
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    spec = json.load(open(sys.argv[1], encoding="utf-8"))
    doc = build_cv(spec) if spec["type"] == "cv" else build_cover(spec)
    doc.core_properties.author = spec["header"]["name"]
    doc.core_properties.title = spec["header"]["name"] + (" - CV" if spec["type"] == "cv" else " - Cover Letter")
    doc.save(sys.argv[2])
    print("wrote", sys.argv[2])


if __name__ == "__main__":
    main()
