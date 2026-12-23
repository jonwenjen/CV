#!/usr/bin/env python3
"""Build ATS-friendly Word (.docx) resumes from data/resume.json.

Usage (from repo root):  python3 tools/build_docx.py

Writes one two-page resume per entry in "resumes" into downloads/.
All text comes from data/resume.json; this script only formats it.
Layout: single column, real heading styles, no tables or text boxes.
"""

import json
from datetime import datetime
from pathlib import Path

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.opc.constants import RELATIONSHIP_TYPE
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor, Mm

ROOT = Path(__file__).resolve().parent.parent
DATA_FILE = ROOT / "data" / "resume.json"
OUT_DIR = ROOT / "downloads"

ACCENT = RGBColor(0x0F, 0x4C, 0x5C)  # dark teal
MUTED = RGBColor(0x55, 0x55, 0x55)
FONT = "Calibri"
BODY_PT = 10.5
MARGIN_IN = 0.7

VARIANTS = {
    "senior": "Robin_Chung_Resume_Senior_PE_TE.docx",
    "data": "Robin_Chung_Resume_Data_Automation.docx",
    "quality": "Robin_Chung_Resume_Manufacturing_Quality.docx",
}

# --------------------------------------------------------------------------
# Low-level formatting helpers
# --------------------------------------------------------------------------

def set_run_font(run, size=None, bold=None, italic=None, color=None):
    run.font.name = FONT
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rfonts.set(qn(attr), FONT)
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic
    if color is not None:
        run.font.color.rgb = color
    return run


def style_font(style, size, bold=False, italic=False, color=None):
    style.font.name = FONT
    style.font.size = Pt(size)
    style.font.bold = bold
    style.font.italic = italic
    if color is not None:
        style.font.color.rgb = color
    rpr = style.element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rfonts.set(qn(attr), FONT)
    for attr in ("w:asciiTheme", "w:hAnsiTheme", "w:cstheme", "w:eastAsiaTheme"):
        if rfonts.get(qn(attr)) is not None:
            del rfonts.attrib[qn(attr)]


def set_bottom_border(paragraph_or_style_ppr, color="0F4C5C", size=6, space=1):
    ppr = paragraph_or_style_ppr
    pbdr = ppr.find(qn("w:pBdr"))
    if pbdr is None:
        pbdr = OxmlElement("w:pBdr")
        # pBdr must precede spacing/outlineLvl in the OOXML schema.
        anchor = next((c for c in ppr if c.tag in {qn("w:shd"), qn("w:tabs"),
                       qn("w:spacing"), qn("w:ind"), qn("w:jc"), qn("w:outlineLvl")}), None)
        if anchor is not None:
            anchor.addprevious(pbdr)
        else:
            ppr.append(pbdr)
    for child in list(pbdr):
        pbdr.remove(child)
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(size))
    bottom.set(qn("w:space"), str(space))
    bottom.set(qn("w:color"), color)
    pbdr.append(bottom)


def remove_borders(style):
    ppr = style.element.get_or_add_pPr()
    pbdr = ppr.find(qn("w:pBdr"))
    if pbdr is not None:
        ppr.remove(pbdr)


def para_spacing(paragraph, before=0, after=0, line=None):
    pf = paragraph.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    if line is not None:
        pf.line_spacing = line


# --------------------------------------------------------------------------
# Document setup
# --------------------------------------------------------------------------

def new_document():
    doc = Document()

    section = doc.sections[0]
    section.orientation = WD_ORIENT.PORTRAIT
    section.page_width = Mm(210)
    section.page_height = Mm(297)
    for side in ("left_margin", "right_margin"):
        setattr(section, side, Inches(MARGIN_IN))
    section.top_margin = Inches(0.6)
    section.bottom_margin = Inches(0.6)
    section.header_distance = Inches(0.3)
    section.footer_distance = Inches(0.3)

    styles = doc.styles

    normal = styles["Normal"]
    style_font(normal, BODY_PT)
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(2)
    normal.paragraph_format.line_spacing = 1.0

    title = styles["Title"]
    style_font(title, 24, bold=True, color=ACCENT)
    remove_borders(title)
    title.paragraph_format.space_before = Pt(0)
    title.paragraph_format.space_after = Pt(0)
    title.paragraph_format.line_spacing = 1.0

    h1 = styles["Heading 1"]
    style_font(h1, 11.5, bold=True, color=ACCENT)
    h1.font.all_caps = True
    h1.paragraph_format.space_before = Pt(9)
    h1.paragraph_format.space_after = Pt(3)
    h1.paragraph_format.keep_with_next = True
    h1.paragraph_format.line_spacing = 1.0
    set_bottom_border(h1.element.get_or_add_pPr())

    h2 = styles["Heading 2"]
    style_font(h2, BODY_PT + 0.5, bold=True, color=RGBColor(0x1A, 0x1A, 0x1A))
    h2.paragraph_format.space_before = Pt(6)
    h2.paragraph_format.space_after = Pt(0)
    h2.paragraph_format.keep_with_next = True
    h2.paragraph_format.line_spacing = 1.0

    bullet = styles["List Bullet"]
    style_font(bullet, BODY_PT)
    bullet.paragraph_format.left_indent = Inches(0.22)
    bullet.paragraph_format.first_line_indent = Inches(-0.16)
    bullet.paragraph_format.space_before = Pt(0)
    bullet.paragraph_format.space_after = Pt(1.5)
    bullet.paragraph_format.line_spacing = 1.0

    return doc


def text_width(doc):
    s = doc.sections[0]
    return s.page_width - s.left_margin - s.right_margin


def add_heading(doc, text):
    p = doc.add_paragraph(style="Heading 1")
    p.add_run(text)
    return p


def add_bullet(doc, text, suffix=None):
    p = doc.add_paragraph(style="List Bullet")
    set_run_font(p.add_run(text), size=BODY_PT)
    if suffix:
        set_run_font(p.add_run(f" ({suffix})"), size=BODY_PT - 1, color=MUTED)
    return p


def keep_tail_together(paragraphs):
    """Avoid a lone bullet at the top of a page: keep the last two together."""
    if len(paragraphs) >= 2:
        paragraphs[-2].paragraph_format.keep_with_next = True


# --------------------------------------------------------------------------
# Sections
# --------------------------------------------------------------------------

def date_range(start, end):
    return f"{start} – {end}" if start and end else (start or end or "")


def add_link(p, text, url):
    """Add a clickable link that keeps the look of the contact line."""
    link = OxmlElement("w:hyperlink")
    link.set(qn("r:id"), p.part.relate_to(url, RELATIONSHIP_TYPE.HYPERLINK, is_external=True))
    run = p.add_run(text)
    set_run_font(run, size=BODY_PT, color=MUTED)
    link.append(run._r)
    p._p.append(link)


def build_header(doc, profile):
    p = doc.add_paragraph(style="Title")
    p.add_run(profile["name"])

    if profile.get("headline"):
        p = doc.add_paragraph()
        para_spacing(p, before=1, after=1)
        set_run_font(p.add_run(profile["headline"]), size=11.5, bold=True,
                     color=RGBColor(0x26, 0x26, 0x26))

    p = doc.add_paragraph()
    para_spacing(p, before=0, after=2)
    set_run_font(p.add_run(profile["location"] + "  ·  "), size=BODY_PT, color=MUTED)
    add_link(p, profile["email"], "mailto:" + profile["email"])
    set_run_font(p.add_run("  ·  "), size=BODY_PT, color=MUTED)
    add_link(p, profile["linkedin"].removeprefix("https://www."), profile["linkedin"])


def build_role_header(doc, exp):
    # Line 1: "Role — Company" with dates right-aligned on a tab stop.
    # Line 2: location (kept off line 1 so long role titles never push the
    # dates onto a second line).
    width = text_width(doc)
    dark = RGBColor(0x1A, 0x1A, 0x1A)
    p = doc.add_paragraph(style="Heading 2")
    p.paragraph_format.tab_stops.add_tab_stop(width, WD_TAB_ALIGNMENT.RIGHT)
    set_run_font(p.add_run(exp["role"]), size=BODY_PT + 0.5, bold=True, color=dark)
    set_run_font(p.add_run(" — " + exp["company"]), size=BODY_PT + 0.5, bold=True, color=ACCENT)
    dates = date_range(exp.get("start"), exp.get("end"))
    if dates:
        set_run_font(p.add_run("\t" + dates), size=BODY_PT, bold=False, color=MUTED)

    if exp.get("location"):
        p = doc.add_paragraph()
        para_spacing(p, before=0, after=0)
        p.paragraph_format.keep_with_next = True
        set_run_font(p.add_run(exp["location"]), size=BODY_PT - 0.5, color=MUTED)

    if exp.get("summary"):
        p = doc.add_paragraph()
        para_spacing(p, before=1, after=2)
        p.paragraph_format.keep_with_next = True
        set_run_font(p.add_run(exp["summary"]), size=BODY_PT, italic=True)


def build_education(doc, data):
    edu = data.get("education", [])
    if not edu:
        return
    add_heading(doc, "Education")
    width = text_width(doc)
    for e in edu:
        p = doc.add_paragraph()
        para_spacing(p, after=1)
        p.paragraph_format.tab_stops.add_tab_stop(width, WD_TAB_ALIGNMENT.RIGHT)
        set_run_font(p.add_run(e["school"]), size=BODY_PT, bold=True)
        if e.get("program"):
            set_run_font(p.add_run(" — " + e["program"]), size=BODY_PT)
        dates = date_range(e.get("start"), e.get("end"))
        if dates:
            set_run_font(p.add_run("\t" + dates), size=BODY_PT, color=MUTED)


def add_labelled_bullets(doc, heading, items):
    """Bullets with a bold lead-in: [[label, text], ...]."""
    add_heading(doc, heading)
    paras = []
    for label, text in items:
        p = doc.add_paragraph(style="List Bullet")
        set_run_font(p.add_run(label + ": "), size=BODY_PT, bold=True)
        set_run_font(p.add_run(text), size=BODY_PT)
        paras.append(p)
    keep_tail_together(paras)


def build_variant(data, variant, out_path):
    v = data["resumes"][variant]
    name = data["profile"]["name"]
    doc = new_document()
    build_header(doc, {**data["profile"], "headline": v["headline"]})

    add_heading(doc, "Professional Summary")
    p = doc.add_paragraph()
    para_spacing(p, after=0)
    set_run_font(p.add_run(v["summary"]), size=BODY_PT)

    add_heading(doc, "Key Results")
    keep_tail_together([add_bullet(doc, b) for b in v["results"]])

    add_labelled_bullets(doc, "Special Experience", v["distinctive"])

    add_heading(doc, "Professional Experience")
    for idx, exp in enumerate(data["experience"]):
        build_role_header(doc, exp)
        keep_tail_together([add_bullet(doc, b) for b in (v["nxp"] if idx == 0 else exp["highlights"])])

    add_labelled_bullets(doc, "Selected Cases", v["cases"])

    add_heading(doc, "Skills")
    for group in v["skills"]:
        p = doc.add_paragraph()
        para_spacing(p, after=1.5)
        set_run_font(p.add_run(group + ": "), size=BODY_PT, bold=True)
        set_run_font(p.add_run(", ".join(data["skills"][group])), size=BODY_PT)
    build_education(doc, data)

    cp = doc.core_properties
    cp.title = f"{name} - Resume"
    cp.author = cp.last_modified_by = name
    cp.subject = v["headline"]
    cp.comments = ""
    cp.created = cp.modified = datetime.now()
    doc.save(out_path)


def main():
    data = json.loads(DATA_FILE.read_text(encoding="utf-8"))
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    for variant, filename in VARIANTS.items():
        out = OUT_DIR / filename
        build_variant(data, variant, out)
        print(f"  wrote {out.relative_to(ROOT)}")


if __name__ == "__main__":
    main()
