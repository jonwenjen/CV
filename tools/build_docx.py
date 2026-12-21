#!/usr/bin/env python3
"""Build ATS-friendly Word (.docx) resumes from data/resume.json.

Usage (from repo root):  python3 tools/build_docx.py

Writes one resume per bulletSets variant into downloads/:
  senior  -> Robin_Chung_Resume_Senior_PE_TE.docx
  data    -> Robin_Chung_Resume_Data_Automation.docx
  quality -> Robin_Chung_Resume_Manufacturing_Quality.docx

All content comes from data/resume.json. This script only selects, orders
and formats it. Layout: single column, real heading styles, no tables or
text boxes, Calibri, A4, ~0.7in margins, target two pages.
"""

import json
import re
import sys
from pathlib import Path

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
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

# Years eligible for "Selected Achievements".
ACHIEVEMENT_YEARS = ("2026", "2025", "2024")
MAX_ACHIEVEMENTS = 6
MAX_EXTRA_HIGHLIGHTS = 3

# Curated achievement picks per variant. Each entry is a distinctive
# substring of an achievement item in resume.json (not new content). Picks
# deliberately avoid repeating results already shown in the Experience
# section for that variant. If a key no longer matches, keyword scoring
# fills the gap and a warning is printed.
ACHIEVEMENT_PICKS = {
    "senior": [
        "16.4 seconds of hot-insertion",
        "incorrect UDI limit",
        "50% single-bin yield loss",
        "delta-test approach",
        "risk-based CPK and delta review",
        "8X probe path",
    ],
    "data": [
        "624 engineering hours",
        "three-temperature release-review format",
        "weekly WT+FT yield-report generator",
        "Power BI dashboards for final-test performance",
        "rapid coverage-comparison template",
        "risk-based CPK and delta review",
    ],
    "quality": [
        "50% single-bin yield loss",
        "incorrect UDI limit",
        "customer-quality releases protecting",
        "severe contact issue",
        "TX/RX monitoring trigger rules",
        "new test-platform release",
    ],
}

# Fallback theme keywords (used only to fill missing picks).
THEME_KEYWORDS = {
    "senior": ["test time", "test-time", "yield", "release", "safe launch", "coverage", "capacity"],
    "data": ["power bi", "o+", "automat", "dashboard", "tool", "template", "report"],
    "quality": ["quality", "containment", "ocap", "ecid", "yield", "safe launch", "rescreen"],
}

# Preferred order of extra NXP highlights per variant (indices into
# experience[0].highlights). Any highlight that overlaps in meaning with the
# variant's bulletSets bullets is skipped automatically as well.
HIGHLIGHT_PREFERENCE = {
    "senior": [4, 5, 6, 0, 1, 2, 3],
    "data": [0, 1, 2, 5, 6, 3, 4],
    "quality": [0, 1, 2, 6, 5, 3, 4],
}

# Condensed one-line competency text, built only from terms in
# competencies[].items. Groups not listed here are condensed automatically.
CONDENSED_COMPETENCIES = {
    "Semiconductor Product & Test Engineering": (
        "WT/FT test-program release, limit review, DSA, CPK/CPKn, drift and correlation; "
        "test-time reduction and test-stage elimination; Safe Launch, UDI, qualification, "
        "MRB, OCAP and containment; yield learning, ECID traceability and wafer-map analysis."
    ),
    "Data, Automation & Tools": (
        "Power BI dashboards; R and O+ monitoring rules and data pipelines; Excel VBA, HTML "
        "and automated PowerPoint reporting; large-scale fail-log processing; "
        "GenAI-assisted tool development."
    ),
    "Leadership & Execution": (
        "Cross-functional and cross-site technical ownership (Taiwan, the Netherlands, Germany, "
        "global test factories); tester-capacity governance, risk escalation and knowledge "
        "transfer; reusable methods, templates and training material."
    ),
}

STOPWORDS = set(
    """a an and the of to for by in on at with from across through while into
    about approximately more than up as or two three
    """.split()
)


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
# Content selection
# --------------------------------------------------------------------------

def words(text):
    return {
        w for w in re.findall(r"[a-z0-9+%./-]+", text.lower())
        if w not in STOPWORDS and len(w) > 2
    }


def numbers(text):
    return set(re.findall(r"\d[\d,.]*%?", text)) - {"2", "3"}


def overlaps(candidate, references, threshold=0.28):
    """True if candidate repeats a result or most of the wording of any reference."""
    cw, cn = words(candidate), numbers(candidate)
    for ref in references:
        rw, rn = words(ref), numbers(ref)
        if cn & rn:
            return True
        if cw and rw and len(cw & rw) / min(len(cw), len(rw)) >= threshold * 2:
            return True
        if cw and rw and len(cw & rw) / len(cw | rw) >= threshold:
            return True
    return False


def select_extra_highlights(data, variant):
    highlights = data["experience"][0].get("highlights", [])
    bullets = data["bulletSets"][variant]["bullets"]
    order = HIGHLIGHT_PREFERENCE.get(variant, range(len(highlights)))
    order = [i for i in order if i < len(highlights)]
    order += [i for i in range(len(highlights)) if i not in order]
    picked = []
    for i in order:
        h = highlights[i]
        if overlaps(h, bullets):
            continue
        picked.append(h)
        if len(picked) == MAX_EXTRA_HIGHLIGHTS:
            break
    return picked


def achievement_pool(data):
    pool = []
    for block in data.get("achievements", []):
        if block.get("year") not in ACHIEVEMENT_YEARS:
            continue
        for group in block.get("groups", []):
            for item in group.get("items", []):
                pool.append((block["year"], item))
    return pool


def select_achievements(data, variant, shown):
    pool = achievement_pool(data)
    chosen = []
    for key in ACHIEVEMENT_PICKS.get(variant, []):
        match = next((p for p in pool if key in p[1]), None)
        if match is None:
            print(f"  warning: achievement pick not found for '{variant}': {key!r}", file=sys.stderr)
            continue
        if match not in chosen and not overlaps(match[1], shown):
            chosen.append(match)
    # Fill any gaps by theme keyword score, skipping repeats of shown content.
    if len(chosen) < MAX_ACHIEVEMENTS:
        kws = THEME_KEYWORDS.get(variant, [])
        scored = sorted(
            (p for p in pool if p not in chosen and not overlaps(p[1], shown)),
            key=lambda p: -sum(k in p[1].lower() for k in kws),
        )
        chosen.extend(scored[: MAX_ACHIEVEMENTS - len(chosen)])
    return chosen[:MAX_ACHIEVEMENTS]


def condense_competency(group):
    name = group["group"]
    if name in CONDENSED_COMPETENCIES:
        return CONDENSED_COMPETENCIES[name]
    parts = []
    for item in group.get("items", []):
        terms = [t.strip().rstrip(".") for t in item.split(",") if t.strip()]
        parts.append(", ".join(t.removeprefix("and ") for t in terms[:2]))
    return "; ".join(parts) + "."


def date_range(start, end):
    return f"{start} – {end}" if start and end else (start or end or "")


# --------------------------------------------------------------------------
# Sections
# --------------------------------------------------------------------------

def build_header(doc, profile):
    p = doc.add_paragraph(style="Title")
    p.add_run(profile["name"])

    if profile.get("headline"):
        p = doc.add_paragraph()
        para_spacing(p, before=1, after=1)
        set_run_font(p.add_run(profile["headline"]), size=11.5, bold=True,
                     color=RGBColor(0x26, 0x26, 0x26))

    contact = [profile.get(k, "").strip() for k in ("location", "email", "phone", "linkedin")]
    contact = [c for c in contact if c]
    if contact:
        p = doc.add_paragraph()
        para_spacing(p, before=0, after=2)
        set_run_font(p.add_run("  ·  ".join(contact)), size=BODY_PT, color=MUTED)


def build_summary(doc, data):
    add_heading(doc, "Professional Summary")
    p = doc.add_paragraph()
    para_spacing(p, after=0)
    set_run_font(p.add_run(data["summary"]["full"]), size=BODY_PT)


def build_differentiators(doc, data):
    """'What Sets Me Apart': bold title + one-line short description."""
    items = data.get("differentiators", [])
    if not items:
        return
    add_heading(doc, "What Sets Me Apart")
    paras = []
    for d in items:
        p = doc.add_paragraph(style="List Bullet")
        set_run_font(p.add_run(d["title"] + ": "), size=BODY_PT, bold=True)
        set_run_font(p.add_run(d["approach"]), size=BODY_PT)
        paras.append(p)
    keep_tail_together(paras)


def build_competencies(doc, data):
    add_heading(doc, "Core Competencies")
    for group in data.get("competencies", []):
        p = doc.add_paragraph()
        para_spacing(p, after=2)
        set_run_font(p.add_run(group["group"] + ": "), size=BODY_PT, bold=True)
        set_run_font(p.add_run(condense_competency(group)), size=BODY_PT)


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
    dates = date_range(exp.get("start"), exp.get("end")).replace(" ", "\u00a0")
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


def build_experience(doc, data, variant):
    add_heading(doc, "Professional Experience")
    shown = []
    for idx, exp in enumerate(data.get("experience", [])):
        build_role_header(doc, exp)
        if idx == 0:
            bullets = list(data["bulletSets"][variant]["bullets"])
            bullets += select_extra_highlights(data, variant)
        else:
            bullets = list(exp.get("highlights", []))
        paras = [add_bullet(doc, b) for b in bullets]
        keep_tail_together(paras)
        shown.extend(bullets)
    return shown


def build_achievements(doc, data, variant, shown):
    picks = select_achievements(data, variant, shown)
    if not picks:
        return
    add_heading(doc, "Selected Achievements")
    keep_tail_together([add_bullet(doc, item, suffix=year) for year, item in picks])


def build_skills(doc, data):
    skills = data.get("skills", {})
    if not skills:
        return
    add_heading(doc, "Tools & Technologies")
    for category, items in skills.items():
        p = doc.add_paragraph()
        para_spacing(p, after=1.5)
        set_run_font(p.add_run(category + ": "), size=BODY_PT, bold=True)
        set_run_font(p.add_run(", ".join(items)), size=BODY_PT)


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


def set_properties(doc, data, variant):
    cp = doc.core_properties
    name = data["profile"]["name"]
    cp.title = f"{name} — Resume"
    cp.author = name
    cp.last_modified_by = name
    cp.subject = data["bulletSets"][variant].get("label", "")
    cp.keywords = ", ".join(data["profile"].get("coreDomains", []))
    cp.comments = ""
    cp.category = "Resume"


def select_leadership_cases(data, variant):
    """One real case per capability, skipping cases that repeat Experience bullets."""
    exp_lines = data["bulletSets"][variant]["bullets"] + select_extra_highlights(data, variant)
    picked = []
    for pillar in data.get("leadership", []):
        cases = pillar.get("cases", [])
        fresh = [c for c in cases if not overlaps(c["action"] + " " + c["result"], exp_lines)]
        case = (fresh or cases or [None])[0]
        if case:
            picked.append((pillar["pillar"], case))
    return picked


def build_leadership(doc, data, variant):
    picks = select_leadership_cases(data, variant)
    if not picks:
        return []
    add_heading(doc, "Leadership & Ownership in Practice")
    paras, lines = [], []
    for pillar, c in picks:
        p = doc.add_paragraph(style="List Bullet")
        set_run_font(p.add_run(pillar + ": "), size=BODY_PT, bold=True)
        text = c["action"].rstrip(".") + " \u2013 " + c["result"]
        set_run_font(p.add_run(text), size=BODY_PT)
        paras.append(p)
        lines.append(c["action"] + " " + c["result"])
    keep_tail_together(paras)
    return lines


def build_variant(data, variant, out_path):
    doc = new_document()
    build_header(doc, data["profile"])
    build_summary(doc, data)
    lead_lines = build_leadership(doc, data, variant)
    # 'What Sets Me Apart' is left to the website, deck and LinkedIn: on a
    # 2-page CV the real-case leadership section carries the same message.
    build_competencies(doc, data)
    shown = build_experience(doc, data, variant)
    build_achievements(doc, data, variant, shown + lead_lines)
    build_skills(doc, data)
    build_education(doc, data)
    set_properties(doc, data, variant)
    doc.save(out_path)


def main():
    data = json.loads(DATA_FILE.read_text(encoding="utf-8"))
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    sets = data.get("bulletSets", {})
    for variant, filename in VARIANTS.items():
        if variant not in sets:
            print(f"  skip: bulletSets has no '{variant}' variant", file=sys.stderr)
            continue
        out = OUT_DIR / filename
        build_variant(data, variant, out)
        print(f"  wrote {out.relative_to(ROOT)}")


if __name__ == "__main__":
    main()
