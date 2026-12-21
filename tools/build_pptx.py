#!/usr/bin/env python3
"""Build the PowerPoint career-introduction deck from data/resume.json.

Usage (from the repo root):  python3 tools/build_pptx.py

resume.json is the single source of truth: every word on the slides and in the
speaker notes comes from it. The deck follows resume.json["slides"] in order,
with these visual treatments:
  * slide "Impact at a Glance" is rendered as 6 metric cards from `impact`
  * slide "Career Timeline" is rendered as a horizontal timeline graphic
  * "Interview Stories" (STAR format, from `stories`) and a closing
    "Thank you" slide are appended at the end.

Text sizes are computed conservatively by measuring the wrapped text with a
Calibri-metric font (Carlito) when available, so nothing overflows its box.
"""

import json
import os
import re
import sys

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA_PATH = os.path.join(ROOT, "data", "resume.json")
OUT_DIR = os.path.join(ROOT, "downloads")

# ---------------------------------------------------------------- design ---
SLIDE_W, SLIDE_H = 13.333, 7.5
FONT = "Calibri"

TEAL = "0F4C5C"
AMBER = "E9A23B"
AMBER_DARK = "8A5A10"
BG = "F7F9FA"
TEXT = "1F2933"
MUTED = "52606D"
GREY = "7B8794"
BORDER = "D9E2E7"
WHITE = "FFFFFF"
ON_TEAL = "CFE3E8"      # soft text on the teal background
TEAL_DARK = "0A3743"
EARLY = "9AA5B1"        # timeline colour for the earlier employer

MARGIN_X = 0.65
CONTENT_W = SLIDE_W - 2 * MARGIN_X
BODY_TOP = 1.6
BODY_BOTTOM = 6.75

WARNINGS = []


def rgb(hex_str):
    return RGBColor.from_string(hex_str)


# ------------------------------------------------------- text measurement ---
_FONT_FILES = {
    (False, False): ["Carlito-Regular.ttf", "calibri.ttf", "Calibri.ttf"],
    (True, False): ["Carlito-Bold.ttf", "calibrib.ttf", "Calibri Bold.ttf"],
    (False, True): ["Carlito-Italic.ttf", "calibrii.ttf", "Calibri Italic.ttf"],
    (True, True): ["Carlito-BoldItalic.ttf", "calibriz.ttf"],
}
_FONT_DIRS = [
    "/usr/share/fonts/truetype/crosextra",
    "/usr/share/fonts/truetype/carlito",
    "/usr/share/fonts/truetype/msttcorefonts",
    "/Library/Fonts",
    "C:/Windows/Fonts",
]
_font_cache = {}


def _pil_font(size, bold, italic):
    key = (round(size * 4) / 4, bold, italic)
    if key in _font_cache:
        return _font_cache[key]
    font = None
    try:
        from PIL import ImageFont

        for name in _FONT_FILES[(bold, italic)]:
            for d in _FONT_DIRS:
                path = os.path.join(d, name)
                if os.path.exists(path):
                    font = ImageFont.truetype(path, key[0])
                    break
            if font:
                break
    except Exception:  # PIL missing or font unreadable -> heuristic below
        font = None
    _font_cache[key] = font
    return font


def text_width_pt(text, size, bold=False, italic=False):
    font = _pil_font(size, bold, italic)
    if font is not None:
        return font.getlength(text) * 1.04  # small safety margin
    return len(text) * size * (0.56 if bold else 0.52)


ZWSP = "\u200b"  # zero-width space: an allowed line-break point inside a word


def _tokens(runs, size, bold, italic):
    """Split runs into words: [width_pt, gap_before_pt], honouring per-run formats."""
    tokens, cur, gap = [], None, 0.0
    for text, fmt in runs:
        rs = fmt.get("size", size)
        rb = fmt.get("bold", bold)
        ri = fmt.get("italic", italic)
        for piece in re.split(r"([ \t\u200b])", text):
            if piece in (" ", "\t", ZWSP):
                if cur is not None:
                    tokens.append(cur)
                    cur = None
                gap = text_width_pt(" ", rs, rb, ri) if piece != ZWSP else 0.0
            elif piece:
                w = text_width_pt(piece, rs, rb, ri)
                if cur is None:
                    cur, gap = [w, gap], 0.0
                else:
                    cur[0] += w
    if cur is not None:
        tokens.append(cur)
    return tokens


def count_run_lines(runs, size, width_pt, bold=False, italic=False):
    """Greedy word-wrap line count. A word wider than the box returns a huge
    number so the caller picks a smaller size instead of a mid-word break."""
    tokens = _tokens(runs, size, bold, italic)
    if not tokens:
        return 1
    lines, x = 1, 0.0
    for w, gap in tokens:
        if w > width_pt:
            return 999
        if x == 0:
            x = w
        elif x + gap + w <= width_pt:
            x += gap + w
        else:
            lines += 1
            x = w
    return lines


def count_lines(text, size, width_pt, bold=False, italic=False):
    return count_run_lines([(text, {})], size, width_pt, bold, italic)


LINE_FACTOR = 1.24  # rendered line height / font size (Calibri ~1.22)


class Para:
    """One paragraph: a list of runs plus paragraph formatting."""

    def __init__(self, runs, size, color=TEXT, bold=False, italic=False,
                 align=PP_ALIGN.LEFT, space_after=0, space_before=0,
                 bullet=None, indent=0.0):
        if isinstance(runs, str):
            runs = [(runs, {})]
        self.runs = runs
        self.size = size
        self.color = color
        self.bold = bold
        self.italic = italic
        self.align = align
        self.space_after = space_after
        self.space_before = space_before
        self.bullet = bullet
        self.indent = indent

    @property
    def text(self):
        return "".join(t for t, _ in self.runs)

    def height_pt(self, width_in, inset):
        width_pt = (width_in - 2 * inset - self.indent) * 72
        sizes = [fmt.get("size", self.size) for _, fmt in self.runs] or [self.size]
        size = max(sizes)
        n = count_run_lines(self.runs, self.size, width_pt, self.bold, self.italic)
        return n * size * LINE_FACTOR + self.space_after + self.space_before


def paras_height_in(paras, width_in, inset=0.05):
    total = sum(p.height_pt(width_in, inset) for p in paras)
    if paras:
        total -= paras[-1].space_after
    return total / 72 + 2 * inset


def fit(build, width_in, height_in, scales, label, inset=0.05):
    """Return (paras, scale) for the first scale whose text fits the box."""
    for s in scales:
        paras = build(s)
        if paras_height_in(paras, width_in, inset) <= height_in:
            return paras, s
    WARNINGS.append(f"text may be tight on '{label}' (smallest size used)")
    return build(scales[-1]), scales[-1]


# --------------------------------------------------------- shape helpers ---
def add_rect(slide, x, y, w, h, fill, line=None, shape=MSO_SHAPE.RECTANGLE,
             radius=None, line_w=0.75):
    shp = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    shp.shadow.inherit = False
    _drop_style(shp)
    if fill is None:
        shp.fill.background()
    else:
        shp.fill.solid()
        shp.fill.fore_color.rgb = rgb(fill)
    if line is None:
        shp.line.fill.background()
    else:
        shp.line.color.rgb = rgb(line)
        shp.line.width = Pt(line_w)
    if radius is not None:
        shp.adjustments[0] = radius
    return shp


def _drop_style(shape):
    """Remove the theme style reference so no theme shadow/outline is applied."""
    style = shape._element.find(qn("p:style"))
    if style is not None:
        shape._element.remove(style)


def nbsp_units(text):
    """Keep numbers together with short units/arrows (e.g. '45.86 s', '2 -> 0')."""
    text = re.sub(r"(?<=\d) (?=(s|K|GB|%)\b)", "\u00a0", text)
    return re.sub(r"(?<=\d) \u2192 (?=\d)", "\u00a0\u2192\u00a0", text)


def _set_bullet(p, char, color, indent_in):
    pPr = p._p.get_or_add_pPr()
    pPr.set("marL", str(Inches(indent_in)))
    pPr.set("indent", str(-Inches(indent_in)))
    bu_clr = etree.SubElement(pPr, qn("a:buClr"))
    etree.SubElement(bu_clr, qn("a:srgbClr")).set("val", color)
    etree.SubElement(pPr, qn("a:buSzPct")).set("val", "100000")
    etree.SubElement(pPr, qn("a:buFont")).set("typeface", "Arial")
    etree.SubElement(pPr, qn("a:buChar")).set("char", char)


def add_text(slide, x, y, w, h, paras, anchor=MSO_ANCHOR.TOP, inset=0.05):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.margin_left = tf.margin_right = Inches(inset)
    tf.margin_top = tf.margin_bottom = Inches(inset)
    tf.vertical_anchor = anchor
    for i, pd in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = pd.align
        p.space_after = Pt(pd.space_after)
        p.space_before = Pt(pd.space_before)
        if pd.bullet:
            _set_bullet(p, pd.bullet, AMBER, pd.indent)
        for txt, fmt in pd.runs:
            r = p.add_run()
            r.text = txt
            f = r.font
            f.name = FONT
            f.size = Pt(fmt.get("size", pd.size))
            f.bold = fmt.get("bold", pd.bold)
            f.italic = fmt.get("italic", pd.italic)
            f.color.rgb = rgb(fmt.get("color", pd.color))
    return tb


def add_line(slide, x1, y1, x2, y2, color, width_pt=1.5):
    ln = slide.shapes.add_connector(1, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    ln.line.color.rgb = rgb(color)
    ln.line.width = Pt(width_pt)
    _drop_style(ln)
    return ln


def set_notes(slide, text):
    slide.notes_slide.notes_text_frame.text = text


# --------------------------------------------------------- slide chrome ---
class Deck:
    def __init__(self, data):
        self.data = data
        self.prs = Presentation()
        self.prs.slide_width = Inches(SLIDE_W)
        self.prs.slide_height = Inches(SLIDE_H)
        self.blank = self.prs.slide_layouts[6]
        self.footer_label = f"{data['profile']['name']}  |  Career Introduction"

    def new_slide(self, bg=BG):
        slide = self.prs.slides.add_slide(self.blank)
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb = rgb(bg)
        return slide

    def content_slide(self, title):
        slide = self.new_slide()
        add_text(slide, MARGIN_X, 0.38, CONTENT_W, 0.75,
                 [Para(title, 32, TEAL, bold=True)], anchor=MSO_ANCHOR.BOTTOM, inset=0)
        add_rect(slide, MARGIN_X, 1.2, 0.9, 0.07, AMBER)
        n = len(self.prs.slides)
        add_text(slide, MARGIN_X, 7.0, 8, 0.3, [Para(self.footer_label, 10, GREY)],
                 anchor=MSO_ANCHOR.MIDDLE, inset=0)
        add_text(slide, SLIDE_W - MARGIN_X - 1.5, 7.0, 1.5, 0.3,
                 [Para(str(n), 10, GREY, align=PP_ALIGN.RIGHT)],
                 anchor=MSO_ANCHOR.MIDDLE, inset=0)
        return slide


# ------------------------------------------------------- speaker notes ---
def _first(*getters):
    """Return text from the first getter that works (keeps notes data-driven)."""
    parts = []
    for g in getters:
        try:
            v = g()
        except (KeyError, IndexError, TypeError):
            continue
        if v:
            parts.append(v.strip())
    return " ".join(parts)


def notes_for(title, data, body):
    exp = data.get("experience", [])
    pos = data.get("positioning", [])
    comp = data.get("competencies", [])
    impact = data.get("impact", [])
    slides = data.get("slides", [])

    def ach(year, group_title, idx):
        for a in data.get("achievements", []):
            if a["year"] == year:
                for g in a["groups"]:
                    if g["title"] == group_title:
                        return g["items"][idx]
        raise KeyError(group_title)

    table = {
        "Professional Profile": lambda: _first(lambda: pos[0], lambda: pos[1], lambda: pos[2]),
        "Impact at a Glance": lambda: _first(
            lambda: exp[0]["highlights"][0],
            lambda: f"{impact[4]['metric']} {impact[4]['label'].lower()}: {impact[4]['detail']}",
            lambda: slides[2]["body"][5]),
        "Test Cost & Yield Engineering": lambda: _first(
            lambda: ach("2026", "Test-Time Reduction & Cost Optimization", 3),
            lambda: ach("2026", "Test-Time Reduction & Cost Optimization", 1)),
        "Quality, Launch & Production Ownership": lambda: _first(
            lambda: exp[0]["highlights"][2], lambda: pos[3]),
        "Engineering Automation": lambda: _first(
            lambda: exp[0]["highlights"][3], lambda: exp[0]["highlights"][4]),
        "Cross-Functional Leadership": lambda: _first(
            lambda: comp[2]["items"][0], lambda: comp[2]["items"][1]),
        "Career Timeline": lambda: _first(
            lambda: (f"{exp[1]['role']} at {exp[1]['company']} ({exp[1]['start']} - "
                     f"{exp[1]['end']}), then {exp[0]['role']} at {exp[0]['company']} "
                     f"since {exp[0]['start']}."),
            lambda: exp[0]["summary"]),
        "Technical Value Proposition": lambda: _first(
            lambda: pos[4], lambda: data["bulletSets"]["senior"]["bullets"][4]),
        "Next Focus": lambda: _first(lambda: pos[2], lambda: comp[2]["items"][3]),
    }
    text = table[title]() if title in table else ""
    if not text:
        text = " ".join(body[:3])
    return text


# ----------------------------------------------------------- the slides ---
def title_slide(deck, sd):
    data = deck.data
    prof = data["profile"]
    slide = deck.new_slide(bg=TEAL)
    # simple geometric accents
    add_rect(slide, 0, SLIDE_H - 0.55, SLIDE_W, 0.55, TEAL_DARK)
    add_rect(slide, SLIDE_W - 3.2, 0, 3.2, SLIDE_H - 0.55, "135A6B")
    add_rect(slide, 0.9, 2.05, 1.1, 0.09, AMBER)

    add_text(slide, 0.85, 2.3, 8.9, 1.2, [Para(sd["title"], 60, WHITE, bold=True)],
             anchor=MSO_ANCHOR.TOP, inset=0)
    paras = []
    if sd.get("subtitle"):
        paras.append(Para(sd["subtitle"], 30, AMBER, bold=True, space_after=10))
    for line in sd.get("body", []):
        paras.append(Para(line, 20, ON_TEAL, space_after=6))
    add_text(slide, 0.85, 3.55, 8.6, 2.0, paras, inset=0)

    facts = [f"{prof['yearsExperience']} years" if prof.get("yearsExperience") else "",
             prof.get("industry", ""), prof.get("location", "")]
    facts = "   \u2022   ".join(f for f in facts if f)
    add_text(slide, 0.85, SLIDE_H - 0.55, 10, 0.55, [Para(facts, 14, ON_TEAL)],
             anchor=MSO_ANCHOR.MIDDLE, inset=0)
    set_notes(slide, data["summary"]["short"])
    return slide


_PREFIX = re.compile(r"^([A-Z][A-Za-z /&-]{1,18}):\s+(.*)$")


def _bullet_runs(text):
    m = _PREFIX.match(text)
    if m:
        return [(m.group(1) + ": ", {"bold": True, "color": TEAL}), (m.group(2), {})]
    return [(text, {})]


SIDE_X = 8.9                      # left edge of the right-hand side panel
SIDE_W = SLIDE_W - MARGIN_X - SIDE_X
LEFT_W = SIDE_X - 0.45 - MARGIN_X


def bullet_slide(deck, sd, sidebar=None):
    """Bullets on the left; a 'Result:' bullet becomes a teal panel on the right."""
    slide = deck.content_slide(sd["title"])
    body = sd.get("body", [])
    result = [b for b in body if b.startswith("Result:")]
    bullets = [b for b in body if not b.startswith("Result:")]
    has_side = sidebar is not None or bool(result)
    width = LEFT_W if has_side else CONTENT_W
    avail = BODY_BOTTOM - BODY_TOP

    if not has_side and 0 < len(bullets) <= 3:
        # short lists read better as full-width statement cards
        gap = 0.3
        card_h = min(1.45, (avail - gap * (len(bullets) - 1)) / len(bullets))
        for i, b in enumerate(bullets):
            y = BODY_TOP + i * (card_h + gap)
            add_rect(slide, MARGIN_X, y, CONTENT_W, card_h, WHITE, line=BORDER)
            add_rect(slide, MARGIN_X, y, 0.1, card_h, AMBER)
            paras, _ = fit(lambda s, b=b: [Para(_bullet_runs(b), s, TEXT)],
                           CONTENT_W - 0.8, card_h - 0.2, (22, 21, 20, 19, 18),
                           f"{sd['title']} card {i + 1}")
            add_text(slide, MARGIN_X + 0.45, y + 0.1, CONTENT_W - 0.8, card_h - 0.2, paras,
                     anchor=MSO_ANCHOR.MIDDLE)
        set_notes(slide, notes_for(sd["title"], deck.data, body))
        return slide

    def build_bullets(s, gap):
        return [Para(_bullet_runs(b), s, TEXT, bullet="\u2022", indent=0.38,
                     space_after=gap) for b in bullets]

    size = None
    for s in (20, 19, 18, 17, 16):
        if paras_height_in(build_bullets(s, round(s * 0.7)), width) <= avail:
            size = s
            break
    if size is None:
        size = 16
        WARNINGS.append(f"bullets tight on '{sd['title']}'")
    # spread the bullets a little when there is room (capped, so short lists stay compact)
    text_h = paras_height_in(build_bullets(size, 0), width)
    n = max(len(bullets) - 1, 1)
    gap = (avail * 0.62 - text_h) * 72 / n
    gap = int(max(round(size * 0.7), min(gap, 30)))
    bp = build_bullets(size, gap)
    while paras_height_in(bp, width) > avail and gap > round(size * 0.7):
        gap -= 2
        bp = build_bullets(size, gap)
    add_text(slide, MARGIN_X, BODY_TOP, width, paras_height_in(bp, width) + 0.1, bp)

    if result:
        txt = result[0][len("Result:"):].strip()
        txt = txt[:1].upper() + txt[1:]
        txt = re.sub(r"(?<=[A-Za-z])/(?=[A-Za-z])", "/" + ZWSP, txt)
        h = avail
        add_rect(slide, SIDE_X, BODY_TOP, SIDE_W, h, TEAL)
        add_rect(slide, SIDE_X, BODY_TOP, SIDE_W, 0.08, AMBER)

        def build_result(s):
            return [Para("RESULT", 14, AMBER, bold=True, space_after=10),
                    Para(txt, s, WHITE, bold=True)]

        rp, _ = fit(build_result, SIDE_W - 0.8, h - 0.9, (28, 26, 24, 22, 20),
                    f"result on {sd['title']}")
        add_text(slide, SIDE_X + 0.4, BODY_TOP + 0.45, SIDE_W - 0.8, h - 0.9, rp,
                 anchor=MSO_ANCHOR.MIDDLE)
    elif sidebar is not None:
        sidebar(slide)
    set_notes(slide, notes_for(sd["title"], deck.data, body))
    return slide


def profile_sidebar(deck):
    prof = deck.data["profile"]
    edu = deck.data.get("education", [])

    def draw(slide):
        x, y, w = SIDE_X, BODY_TOP, SIDE_W
        paras = [Para("AT A GLANCE", 12, AMBER, bold=True, space_after=8)]
        if prof.get("yearsExperience"):
            paras.append(Para(prof["yearsExperience"], 40, TEAL, bold=True))
            paras.append(Para("years of experience", 14, MUTED, space_after=12))
        for label, value in (("INDUSTRY", prof.get("industry")),
                             ("BASED IN", prof.get("location"))):
            if value:
                paras.append(Para(label, 11, GREY, bold=True, space_after=2))
                paras.append(Para(value, 16, TEXT, bold=True, space_after=12))
        if edu:
            e = edu[0]
            paras.append(Para("EDUCATION", 11, GREY, bold=True, space_after=2))
            paras.append(Para(e["school"], 16, TEXT, bold=True, space_after=2))
            paras.append(Para(f"{e['program']}, {e['start']}\u2013{e['end']}", 14, MUTED))
        inner_w = w - 0.6
        h = paras_height_in(paras, inner_w) + 0.6
        h = min(h, BODY_BOTTOM - y)
        add_rect(slide, x, y, w, h, WHITE, line=BORDER)
        add_rect(slide, x, y, w, 0.07, TEAL)
        add_text(slide, x + 0.3, y + 0.3, inner_w, h - 0.5, paras)

    return draw


def impact_slide(deck, sd):
    slide = deck.content_slide(sd["title"])
    items = deck.data["impact"][:6]
    cols, rows, gap = 3, 2, 0.3
    cw = (CONTENT_W - gap * (cols - 1)) / cols
    ch = (BODY_BOTTOM - BODY_TOP - gap * (rows - 1)) / rows
    def build(s, it):
        return [Para(nbsp_units(it["metric"]), round(44 * s), TEAL, bold=True, space_after=2),
                Para(nbsp_units(it["label"]), round(17 * s), TEXT, bold=True, space_after=6),
                Para(nbsp_units(it["detail"]), round(14 * s), MUTED)]

    # one common scale so every card uses the same type sizes
    scale = None
    for sc in (1.0, 0.94, 0.88, 0.82, 0.76):
        if all(paras_height_in(build(sc, it), cw - 0.5) <= ch - 0.45 for it in items):
            scale = sc
            break
    if scale is None:
        scale = 0.76
        WARNINGS.append("impact cards may be tight")
    for i, it in enumerate(items):
        r, c = divmod(i, cols)
        x = MARGIN_X + c * (cw + gap)
        y = BODY_TOP + r * (ch + gap)
        add_rect(slide, x, y, cw, ch, WHITE, line=BORDER)
        add_rect(slide, x, y, cw, 0.08, AMBER)
        add_text(slide, x + 0.25, y + 0.25, cw - 0.5, ch - 0.4, build(scale, it))
    notes = notes_for(sd["title"], deck.data, sd.get("body", []))
    set_notes(slide, notes)
    return slide


_TL = re.compile(r"^\s*(\d{4}(?:\s*[-\u2013]\s*\d{4})?)\s*:\s*(.*)$")


def _year(s):
    m = re.search(r"(\d{4})", s or "")
    return int(m.group(1)) if m else None


def timeline_slide(deck, sd):
    slide = deck.content_slide(sd["title"])
    exp = deck.data.get("experience", [])
    entries = []
    for b in sd.get("body", []):
        m = _TL.match(b)
        entries.append((m.group(1), m.group(2)) if m else ("", b))
    n = len(entries)

    # Employer per entry: the latest experience whose start year <= entry start year.
    starts = sorted(((_year(e["start"]), e) for e in exp if _year(e["start"])),
                    key=lambda t: t[0])

    def employer(label):
        y = _year(label)
        owner = None
        for sy, e in starts:
            if y is not None and y >= sy:
                owner = e
        return owner

    latest = starts[-1][1] if starts else None

    def colour(e):
        return TEAL if (e is None or e is latest) else EARLY

    line_y = 4.0
    first_c, last_c = 1.55, SLIDE_W - 1.55
    step = (last_c - first_c) / max(n - 1, 1)
    box_w = min(2.6, 2 * step - 0.3)
    top_box = (BODY_TOP, line_y - 0.45)       # above-line boxes
    bot_box = (line_y + 0.45, 6.35)           # below-line boxes

    # base line, coloured by employer
    owners = [employer(lbl) for lbl, _ in entries]
    add_rect(slide, MARGIN_X, line_y - 0.04, CONTENT_W, 0.08, TEAL)
    for i in range(n):
        if colour(owners[i]) != TEAL:
            x0 = MARGIN_X if i == 0 else first_c + (i - 0.5) * step
            x1 = first_c + (i + 0.5) * step
            add_rect(slide, x0, line_y - 0.04, x1 - x0, 0.08, colour(owners[i]))

    def build(s, i):
        label, desc = entries[i]
        return [Para(label, round(18 * s), colour(owners[i]) if colour(owners[i]) == TEAL else MUTED,
                     bold=True, align=PP_ALIGN.CENTER, space_after=3),
                Para(desc, round(15 * s), TEXT, align=PP_ALIGN.CENTER)]

    # one common scale for all entries so the graphic looks uniform
    scale = None
    for s in (1.0, 0.94, 0.88, 0.82, 0.76):
        if all(paras_height_in(build(s, i), box_w) <=
               ((top_box[1] - top_box[0]) if i % 2 == 0 else (bot_box[1] - bot_box[0]))
               for i in range(n)):
            scale = s
            break
    if scale is None:
        scale = 0.76
        WARNINGS.append("timeline text may be tight")

    for i in range(n):
        cx = first_c + i * step
        col = colour(owners[i])
        above = i % 2 == 0
        bx = min(max(cx - box_w / 2, 0.3), SLIDE_W - 0.3 - box_w)
        paras = build(scale, i)
        ph = paras_height_in(paras, box_w)
        if above:
            by0, by1 = top_box
            add_text(slide, bx, by1 - ph - 0.05, box_w, ph + 0.05, paras, anchor=MSO_ANCHOR.BOTTOM)
            add_line(slide, cx, by1, cx, line_y - 0.17, col, 1.5)
        else:
            by0, by1 = bot_box
            add_text(slide, bx, by0, box_w, ph + 0.05, paras, anchor=MSO_ANCHOR.TOP)
            add_line(slide, cx, line_y + 0.17, cx, by0, col, 1.5)
        add_rect(slide, cx - 0.16, line_y - 0.16, 0.32, 0.32, col, line=WHITE,
                 shape=MSO_SHAPE.OVAL, line_w=2.5)

    # legend (employers, from `experience`)
    legend = []
    for e in sorted(exp, key=lambda e: _year(e["start"]) or 0):
        c = colour(e)
        legend.append(("\u25CF ", {"color": c, "bold": True}))
        legend.append((f"{e['company']}  ({e['start']} \u2013 {e['end']})      ",
                       {"color": MUTED}))
    if legend:
        legend[-1] = (legend[-1][0].rstrip(), legend[-1][1])
        add_text(slide, MARGIN_X, 6.45, CONTENT_W, 0.35,
                 [Para(legend, 13, MUTED, align=PP_ALIGN.CENTER)], anchor=MSO_ANCHOR.MIDDLE)
    set_notes(slide, notes_for(sd["title"], deck.data, sd.get("body", [])))
    return slide


def value_prop_slide(deck, sd):
    slide = deck.content_slide(sd["title"])
    y = BODY_TOP
    if sd.get("subtitle"):
        sub = [Para(sd["subtitle"], 20, TEAL, italic=True)]
        sh = paras_height_in(sub, CONTENT_W)
        add_text(slide, MARGIN_X, y, CONTENT_W, sh, sub)
        y += sh + 0.3
    items = sd.get("body", [])
    row_h = min(0.85, (BODY_BOTTOM - y) / max(len(items), 1))
    for i, b in enumerate(items):
        ry = y + i * row_h
        d = min(0.55, row_h - 0.2)
        add_rect(slide, MARGIN_X, ry + (row_h - d) / 2, d, d, AMBER, shape=MSO_SHAPE.OVAL)
        add_text(slide, MARGIN_X, ry + (row_h - d) / 2, d, d,
                 [Para(str(i + 1), 18, WHITE, bold=True, align=PP_ALIGN.CENTER)],
                 anchor=MSO_ANCHOR.MIDDLE, inset=0)
        paras, _ = fit(lambda s: [Para(b, s, TEXT)], CONTENT_W - d - 0.35, row_h - 0.1,
                       (20, 19, 18), f"{sd['title']} row {i + 1}")
        add_text(slide, MARGIN_X + d + 0.3, ry, CONTENT_W - d - 0.35, row_h, paras,
                 anchor=MSO_ANCHOR.MIDDLE)
        if i < len(items) - 1:
            add_line(slide, MARGIN_X + d + 0.3, ry + row_h, MARGIN_X + CONTENT_W, ry + row_h,
                     BORDER, 1)
    set_notes(slide, notes_for(sd["title"], deck.data, items))
    return slide


def edge_slide(deck):
    """'What Sets Me Apart': 6 cards (title, how it differs, evidence)."""
    items = deck.data.get("differentiators", [])[:6]
    if not items:
        return None
    slide = deck.content_slide("What Sets Me Apart")
    add_text(slide, MARGIN_X + 5.5, 0.38, CONTENT_W - 5.5, 0.75,
             [Para("Beyond the usual product-engineer toolkit", 14, GREY,
                   align=PP_ALIGN.RIGHT)], anchor=MSO_ANCHOR.BOTTOM, inset=0)
    cols, rows, gap = 3, 2, 0.3
    cw = (CONTENT_W - gap * (cols - 1)) / cols
    ch = (BODY_BOTTOM - BODY_TOP - gap * (rows - 1)) / rows

    def build(s, it):
        return [Para(nbsp_units(it["title"]), round(19 * s), TEAL, bold=True, space_after=6),
                Para(nbsp_units(it["evidence"]), round(14 * s), TEXT)]

    scale = None
    for sc in (1.0, 0.95, 0.9, 0.85, 0.8, 0.75):
        if all(paras_height_in(build(sc, it), cw - 0.5) <= ch - 0.4 for it in items):
            scale = sc
            break
    if scale is None:
        scale = 0.75
        WARNINGS.append("differentiator cards may be tight")
    for i, it in enumerate(items):
        r, c = divmod(i, cols)
        x = MARGIN_X + c * (cw + gap)
        y = BODY_TOP + r * (ch + gap)
        add_rect(slide, x, y, cw, ch, WHITE, line=BORDER)
        add_rect(slide, x, y, 0.08, ch, TEAL)
        add_text(slide, x + 0.25, y + 0.2, cw - 0.45, ch - 0.35, build(scale, it))
    set_notes(slide, " ".join(f"{it['title']}: {it['approach']}" for it in items))
    return slide


def leadership_slide(deck):
    """'Leadership in Practice': one real case per capability, 5 columns."""
    pillars = deck.data.get("leadership", [])[:5]
    if not pillars:
        return None
    slide = deck.content_slide("Leadership in Practice")
    add_text(slide, MARGIN_X + 5.5, 0.38, CONTENT_W - 5.5, 0.75,
             [Para("Real cases: what I did \u2192 result", 14, GREY,
                   align=PP_ALIGN.RIGHT)], anchor=MSO_ANCHOR.BOTTOM, inset=0)
    n, gap = len(pillars), 0.25
    cw = (CONTENT_W - gap * (n - 1)) / n
    ch = BODY_BOTTOM - BODY_TOP
    head_h = 0.6

    def build(s, c):
        return [Para(nbsp_units(c["title"]), round(16 * s), TEAL, bold=True, space_after=6),
                Para(nbsp_units(c["action"]), round(13 * s), TEXT, space_after=8),
                Para([("RESULT  ", {"color": AMBER_DARK, "bold": True, "size": round(11 * s)}),
                      (nbsp_units(c["result"]), {"bold": True})], round(13 * s), TEAL)]

    cases = [p["cases"][0] for p in pillars]
    body_h = ch - head_h - 0.35
    scale = None
    for sc in (1.0, 0.95, 0.9, 0.85, 0.8, 0.75):
        if all(paras_height_in(build(sc, c), cw - 0.4) <= body_h for c in cases):
            scale = sc
            break
    if scale is None:
        scale = 0.75
        WARNINGS.append("leadership cards may be tight")
    for i, (p, c) in enumerate(zip(pillars, cases)):
        x = MARGIN_X + i * (cw + gap)
        add_rect(slide, x, BODY_TOP, cw, ch, WHITE, line=BORDER)
        add_rect(slide, x, BODY_TOP, cw, head_h, TEAL)
        add_text(slide, x + 0.2, BODY_TOP, cw - 0.4, head_h,
                 [Para(p["pillar"], 17, WHITE, bold=True)], anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, x + 0.2, BODY_TOP + head_h + 0.2, cw - 0.4, body_h, build(scale, c))
    more = []
    for p in pillars:
        for c in p["cases"][1:]:
            more.append(f"{p['pillar']} - {c['title']}: {c['result']}")
    set_notes(slide, "More cases: " + " ".join(more))
    return slide


def stories_slides(deck, stories, per_slide=3):
    if not stories:
        return
    chunks = [stories[i:i + per_slide] for i in range(0, len(stories), per_slide)][:2]
    total = len(chunks)
    for ci, chunk in enumerate(chunks):
        title = "Interview Stories" + (f" ({ci + 1}/{total})" if total > 1 else "")
        slide = deck.content_slide(title)
        add_text(slide, MARGIN_X + 4.5, 0.38, CONTENT_W - 4.5, 0.75,
                 [Para("STAR format: Situation \u2022 Action \u2022 Result", 14, GREY,
                       align=PP_ALIGN.RIGHT)], anchor=MSO_ANCHOR.BOTTOM, inset=0)
        cols, gap = len(chunk), 0.3
        cw = (CONTENT_W - gap * (cols - 1)) / cols
        ch = BODY_BOTTOM - BODY_TOP
        head_h = 0.95

        def build_story(s, st):
            out = []
            for key, lab in (("situation", "Situation"), ("action", "Action"),
                             ("result", "Result")):
                if st.get(key):
                    is_res = key == "result"
                    out.append(Para([(lab.upper() + "  ", {"color": AMBER, "bold": True,
                                                             "size": round(s * 0.8)}),
                                     (nbsp_units(st[key]), {"bold": is_res})],
                                    s, TEAL if is_res else TEXT, space_after=round(s * 0.75)))
            return out

        body_h = ch - head_h - 0.3
        size = None
        for s in (20, 19, 18, 17, 16, 15, 14, 13):
            if all(paras_height_in(build_story(s, st), cw - 0.5) <= body_h for st in chunk):
                size = s
                break
        if size is None:
            size = 13
            WARNINGS.append(f"story text may be tight on '{title}'")
        for i, st in enumerate(chunk):
            x = MARGIN_X + i * (cw + gap)
            add_rect(slide, x, BODY_TOP, cw, ch, WHITE, line=BORDER)
            add_rect(slide, x, BODY_TOP, cw, head_h, TEAL)
            hp, _ = fit(lambda s, st=st: [Para(st["title"], s, WHITE, bold=True)],
                        cw - 0.5, head_h - 0.2, (19, 18, 17, 16, 15), f"story title {st['title']}")
            add_text(slide, x + 0.25, BODY_TOP + 0.1, cw - 0.5, head_h - 0.2, hp,
                     anchor=MSO_ANCHOR.MIDDLE)

            add_text(slide, x + 0.25, BODY_TOP + head_h + 0.2, cw - 0.5,
                     ch - head_h - 0.25, build_story(size, st))
        set_notes(slide, " ".join(f"{st['title']}: {st['result']}" for st in chunk))


def thank_you_slide(deck):
    prof = deck.data["profile"]
    slide = deck.new_slide(bg=TEAL)
    add_rect(slide, 0, SLIDE_H - 0.55, SLIDE_W, 0.55, TEAL_DARK)
    add_rect(slide, 0.9, 2.05, 1.1, 0.09, AMBER)
    add_text(slide, 0.85, 2.3, 11.5, 1.2, [Para("Thank you", 60, WHITE, bold=True)], inset=0)
    paras = [Para(prof["name"], 30, AMBER, bold=True, space_after=8),
             Para(prof.get("headline", ""), 20, ON_TEAL, space_after=18)]
    contacts = [(k, prof.get(k, "")) for k in ("email", "phone", "linkedin", "location")]
    contacts = [v for _, v in contacts if v]
    if contacts:
        paras.append(Para("   \u2022   ".join(contacts), 18, WHITE))
    add_text(slide, 0.85, 3.6, 11.5, 2.4, paras, inset=0)
    n = len(deck.prs.slides)
    add_text(slide, SLIDE_W - MARGIN_X - 1.5, SLIDE_H - 0.55, 1.5, 0.55,
             [Para(str(n), 10, ON_TEAL, align=PP_ALIGN.RIGHT)], anchor=MSO_ANCHOR.MIDDLE, inset=0)
    set_notes(slide, f"{prof['name']}: {prof.get('headline', '')}. {deck.data['summary']['short']}")


# ------------------------------------------------------------------ main ---
def build(data):
    deck = Deck(data)
    for i, sd in enumerate(data["slides"]):
        title = sd["title"]
        if i == 0:
            title_slide(deck, sd)
        elif title == "Impact at a Glance" and data.get("impact"):
            impact_slide(deck, sd)
            edge_slide(deck)
        elif title == "Career Timeline":
            timeline_slide(deck, sd)
        elif title == "Technical Value Proposition":
            value_prop_slide(deck, sd)
        elif title == "Professional Profile":
            bullet_slide(deck, sd, sidebar=profile_sidebar(deck))
        else:
            bullet_slide(deck, sd)
        if title == "Cross-Functional Leadership":
            leadership_slide(deck)
    stories_slides(deck, data.get("stories", []))
    thank_you_slide(deck)

    cp = deck.prs.core_properties
    cp.title = f"{data['profile']['name']} - Career Introduction"
    cp.author = data["profile"]["name"]
    cp.subject = data["profile"].get("headline", "")
    return deck.prs


def main():
    with open(DATA_PATH, encoding="utf-8") as fh:
        data = json.load(fh)
    prs = build(data)
    os.makedirs(OUT_DIR, exist_ok=True)
    name = data["profile"]["name"].replace(" ", "_")
    out = os.path.join(OUT_DIR, f"{name}_Career_Introduction.pptx")
    prs.save(out)
    print(f"Wrote {os.path.relpath(out, ROOT)} ({len(prs.slides)} slides)")
    for w in WARNINGS:
        print(f"  warning: {w}", file=sys.stderr)


if __name__ == "__main__":
    main()
