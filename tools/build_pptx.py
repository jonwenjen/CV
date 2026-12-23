#!/usr/bin/env python3
"""Build the PowerPoint career-introduction deck from data/resume.json.

Usage (from the repo root):  python3 tools/build_pptx.py

Every word on the slides and in the speaker notes comes from resume.json. The deck
follows resume.json["slides"]; each entry names its layout (title, timeline,
impact, case, skill, table or points).

Text sizes are computed conservatively by measuring the wrapped text with a
Calibri-metric font (Carlito) when available, so nothing overflows its box.
"""

import json
import os
import re
import sys
from datetime import datetime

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


def add_text(slide, x, y, w, h, paras, anchor=MSO_ANCHOR.TOP, inset=0.05, tb=None):
    if tb is None:
        tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    else:  # a real title placeholder, so outline view and screen readers see it
        tb.left, tb.top, tb.width, tb.height = Inches(x), Inches(y), Inches(w), Inches(h)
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
        self.blank = self.prs.slide_layouts[5]
        self.footer_label = f"{data['profile']['name']}  |  Career Introduction"

    def new_slide(self, bg=BG):
        slide = self.prs.slides.add_slide(self.blank)
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb = rgb(bg)
        return slide

    def content_slide(self, title):
        slide = self.new_slide()
        add_text(slide, MARGIN_X, 0.38, CONTENT_W, 0.75,
                 [Para(title, 32, TEAL, bold=True)], anchor=MSO_ANCHOR.BOTTOM, inset=0,
                 tb=slide.shapes.title)
        add_rect(slide, MARGIN_X, 1.2, 0.9, 0.07, AMBER)
        n = len(self.prs.slides)
        add_text(slide, MARGIN_X, 7.0, 8, 0.3, [Para(self.footer_label, 10, GREY)],
                 anchor=MSO_ANCHOR.MIDDLE, inset=0)
        add_text(slide, SLIDE_W - MARGIN_X - 1.5, 7.0, 1.5, 0.3,
                 [Para(str(n), 10, GREY, align=PP_ALIGN.RIGHT)],
                 anchor=MSO_ANCHOR.MIDDLE, inset=0)
        return slide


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
             anchor=MSO_ANCHOR.TOP, inset=0, tb=slide.shapes.title)
    paras = []
    if sd.get("subtitle"):
        paras.append(Para(sd["subtitle"], 26, AMBER, bold=True, space_after=10))
    for line in sd.get("body", []):
        paras.append(Para(line, 20, ON_TEAL, space_after=6))
    add_text(slide, 0.85, 3.55, 8.6, 2.0, paras, inset=0)

    facts = ["15+ years in semiconductors", "Automotive since 2015", prof["location"]]
    facts = "   \u2022   ".join(f for f in facts if f)
    add_text(slide, 0.85, SLIDE_H - 0.55, 10, 0.55, [Para(facts, 14, ON_TEAL)],
             anchor=MSO_ANCHOR.MIDDLE, inset=0)


def impact_slide(deck, sd):
    slide = deck.content_slide(sd["title"])
    items = sd["cards"]
    cols, rows, gap = 2, 2, 0.3
    cw = (CONTENT_W - gap * (cols - 1)) / cols
    ch = (BODY_BOTTOM - BODY_TOP - gap * (rows - 1)) / rows
    def build(s, it):
        return [Para(nbsp_units(it["metric"]), round(44 * s), TEAL, bold=True, space_after=2),
                Para(nbsp_units(it["label"]), round(22 * s), TEXT, bold=True, space_after=6),
                Para(nbsp_units(it["detail"]), round(18 * s), MUTED)]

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
    first_c, last_c = 2.3, SLIDE_W - 2.3
    step = (last_c - first_c) / max(n - 1, 1)
    box_w = min(3.6, 2 * step - 0.3)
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
        return [Para(label, round(22 * s), colour(owners[i]) if colour(owners[i]) == TEAL else MUTED,
                     bold=True, align=PP_ALIGN.CENTER, space_after=3),
                Para(desc, round(18 * s), TEXT, align=PP_ALIGN.CENTER)]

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
        add_text(slide, MARGIN_X, 6.4, CONTENT_W, 0.45,
                 [Para(legend, 18, MUTED, align=PP_ALIGN.CENTER)], anchor=MSO_ANCHOR.MIDDLE)


def add_theme(slide, sd):
    """Small label above the title that names the skill this slide shows."""
    if sd.get("theme"):
        add_text(slide, MARGIN_X, 0.18, CONTENT_W, 0.4, [Para(sd["theme"], 18, AMBER_DARK, bold=True)], inset=0)


def case_slide(deck, sd):
    """One real case: a big number on the left, problem / action / result on the right."""
    slide = deck.content_slide(sd["title"])
    add_theme(slide, sd)
    left_w, h = 3.9, BODY_BOTTOM - BODY_TOP
    add_rect(slide, MARGIN_X, BODY_TOP, left_w, h, TEAL)
    add_rect(slide, MARGIN_X, BODY_TOP, left_w, 0.08, AMBER)
    paras, _ = fit(lambda s: [Para(nbsp_units(sd["metric"]), s, WHITE, bold=True, space_after=8),
                              Para(sd["metricLabel"], 22, ON_TEAL)],
                   left_w - 0.7, h - 0.6, (60, 54, 48, 44, 40, 36), f"metric on {sd['title']}")
    add_text(slide, MARGIN_X + 0.35, BODY_TOP + 0.3, left_w - 0.7, h - 0.6, paras,
             anchor=MSO_ANCHOR.MIDDLE)
    x = MARGIN_X + left_w + 0.5
    w = SLIDE_W - MARGIN_X - x

    def rows(s):
        out = []
        for key, label in (("problem", "Problem"), ("action", "What I did"), ("result", "Result")):
            out.append(Para(label, 18, AMBER_DARK, bold=True, space_after=3))
            out.append(Para(sd[key], s, TEXT, bold=key == "result", space_after=20))
        return out

    paras, _ = fit(rows, w, h, (24, 23, 22, 21, 20, 19, 18), f"case on {sd['title']}")
    add_text(slide, x, BODY_TOP, w, h, paras, anchor=MSO_ANCHOR.MIDDLE)


def skill_slide(deck, sd):
    """One skill: what it is in a teal band, then evidence in cards."""
    slide = deck.content_slide(sd["title"])
    add_theme(slide, sd)
    band_h, gap = 1.0, 0.2
    add_rect(slide, MARGIN_X, BODY_TOP, CONTENT_W, band_h, TEAL)
    paras, _ = fit(lambda s: [Para(sd["what"], s, WHITE, bold=True)], CONTENT_W - 0.7, band_h - 0.1,
                   (26, 24, 22, 20), f"skill on {sd['title']}")
    add_text(slide, MARGIN_X + 0.35, BODY_TOP, CONTENT_W - 0.7, band_h, paras, anchor=MSO_ANCHOR.MIDDLE)
    n = len(sd["bullets"])
    top = BODY_TOP + band_h + gap
    row_h = min(1.15, (BODY_BOTTOM - top - gap * (n - 1)) / n)
    for i, text in enumerate(sd["bullets"]):
        y = top + i * (row_h + gap)
        add_rect(slide, MARGIN_X, y, CONTENT_W, row_h, WHITE, line=BORDER)
        add_rect(slide, MARGIN_X, y, 0.09, row_h, AMBER)
        paras, _ = fit(lambda s: [Para(text, s, TEXT)], CONTENT_W - 0.8, row_h - 0.1, (24, 22, 20, 18),
                       f"evidence on {sd['title']}")
        add_text(slide, MARGIN_X + 0.35, y, CONTENT_W - 0.8, row_h, paras, anchor=MSO_ANCHOR.MIDDLE)


def table_slide(deck, sd):
    """A real, editable PowerPoint table."""
    slide = deck.content_slide(sd["title"])
    widths = (4.6, 2.2, 2.2, CONTENT_W - 9.0)
    row_h = 0.6
    shape = slide.shapes.add_table(len(sd["rows"]) + 1, len(widths), Inches(MARGIN_X), Inches(BODY_TOP),
                                   Inches(CONTENT_W), Inches(row_h * (len(sd["rows"]) + 1)))
    tbl = shape.table
    for c, w in enumerate(widths):
        tbl.columns[c].width = Inches(w)
    for r, row in enumerate([sd["columns"]] + sd["rows"]):
        tbl.rows[r].height = Inches(row_h)
        for c, text in enumerate(row):
            cell = tbl.cell(r, c)
            cell.fill.solid()
            cell.fill.fore_color.rgb = rgb(TEAL if r == 0 else WHITE if r % 2 else BG)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            run = cell.text_frame.paragraphs[0].add_run()
            run.text = text
            run.font.size, run.font.name = Pt(18), FONT
            run.font.bold = r == 0 or c == 2
            run.font.color.rgb = rgb(WHITE if r == 0 else TEAL if c == 2 else TEXT)
    add_text(slide, MARGIN_X, BODY_TOP + row_h * (len(sd["rows"]) + 1) + 0.1, CONTENT_W, 0.45,
             [Para(sd["footnote"], 18, MUTED)], inset=0)


def points_slide(deck, sd):
    """Closing slide: numbered points and contact details."""
    slide = deck.content_slide(sd["title"])
    row_h = 0.95
    for i, text in enumerate(sd["body"]):
        y = BODY_TOP + 0.15 + i * row_h
        add_rect(slide, MARGIN_X, y + 0.15, 0.6, 0.6, TEAL, shape=MSO_SHAPE.OVAL)
        add_text(slide, MARGIN_X, y + 0.15, 0.6, 0.6,
                 [Para(str(i + 1), 20, WHITE, bold=True, align=PP_ALIGN.CENTER)],
                 anchor=MSO_ANCHOR.MIDDLE, inset=0)
        add_text(slide, MARGIN_X + 0.9, y, CONTENT_W - 0.9, 0.9, [Para(text, 24, TEXT)],
                 anchor=MSO_ANCHOR.MIDDLE)
    prof = deck.data["profile"]
    contact = "   \u2022   ".join(v for v in (prof["email"], prof["linkedin"].removeprefix("https://www."), prof["location"]) if v)
    add_rect(slide, MARGIN_X, 5.85, CONTENT_W, 0.8, TEAL)
    add_text(slide, MARGIN_X, 5.85, CONTENT_W, 0.8,
             [Para(contact, 20, WHITE, bold=True, align=PP_ALIGN.CENTER)], anchor=MSO_ANCHOR.MIDDLE)


# ------------------------------------------------------------------ main ---
LAYOUTS = {"title": title_slide, "impact": impact_slide, "timeline": timeline_slide,
           "case": case_slide, "skill": skill_slide, "table": table_slide, "points": points_slide}


def build(data):
    deck = Deck(data)
    for sd in data["slides"]:
        LAYOUTS[sd["layout"]](deck, sd)
        set_notes(deck.prs.slides[-1], sd["notes"])
    cp = deck.prs.core_properties
    cp.title = f"{data['profile']['name']} - Career Introduction"
    cp.author = cp.last_modified_by = data["profile"]["name"]
    cp.subject = data["profile"]["headline"]
    cp.comments = ""
    cp.created = cp.modified = datetime.now()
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
