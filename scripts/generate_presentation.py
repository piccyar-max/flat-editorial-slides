#!/usr/bin/env python3
"""
flat-editorial-slides: generate a 16:9 .pptx deck from a JSON outline.

Usage:
    python3 scripts/generate_presentation.py outline.json output.pptx

The design system (palette, fonts, accent rules) is defined once, below, and
enforced in code. See README.md for the rules and SKILL.md for the slide types.
"""

from datetime import datetime
import json
import math
import sys
from io import BytesIO
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

try:
    from PIL import Image, ImageDraw
except ImportError:  # pragma: no cover
    sys.exit("Pillow is required: pip install -r requirements.txt")

# --------------------------------------------------------------------------
# Design system
# --------------------------------------------------------------------------

PALETTE = {
    "cream": "FFF6E7",       # page background
    "white": "FFFFFF",       # card background
    "blu": "3D5CFF",         # primary accent, the only accent used as text colour
    "oro": "FEC400",         # decorative fill only, never text
    "corallo": "FF8C90",     # decorative fill only, never text
    "ink": "22242A",         # primary text
    "gray": "414248",        # secondary / body text
    "gray_light": "ECE7DD",  # borders, dividers, zebra stripes
}
COLORS = {k: RGBColor.from_string(v) for k, v in PALETTE.items()}

ACCENT_CYCLE = ["blu", "oro", "corallo"]
QUOTE_CYCLE = ["blu", "oro"]          # rule 5: Corallo never a quote background
FONT_TITLE = "Sora"
FONT_BODY = "Work Sans"

SLIDE_W = Emu(12192000)               # 13.333 in
SLIDE_H = Emu(6858000)                # 7.5 in
W, H = 13.333, 7.5                    # inches, for layout maths
M = 0.75                              # outer margin
CW = W - 2 * M                        # content width
CONTENT_TOP = 2.55
CONTENT_H = 4.0

ICON_NAMES = ["bulb", "chart", "briefcase", "star", "gear", "user", "check", "search", "heart"]

LIMITS = {                            # max items per slide type
    "toc": 6, "list": 4, "cards": 4, "grid_5": 8, "timeline": 4,
    "roadmap": 4, "stats": 4, "process": 5, "table": 9,
}
SLIDE_TYPES = [
    "cover", "toc", "section", "body", "list", "cards", "grid_5", "quote",
    "timeline", "table", "chart", "roadmap", "split", "stats", "process", "closing",
]


class SlideError(ValueError):
    pass


def on_color(fill_name: str) -> str:
    """Rule 4: text on Oro/Corallo is always Ink. White only on Blu."""
    return "white" if fill_name == "blu" else "ink"


# --------------------------------------------------------------------------
# Icons (drawn with Pillow, no SVG dependency)
# --------------------------------------------------------------------------

def icon_png(name: str, color_hex: str, size: int = 256) -> BytesIO:
    col = tuple(int(color_hex[i:i + 2], 16) for i in (0, 2, 4)) + (255,)
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    c = size / 2
    u = size / 100.0

    def s(v):
        return v * u

    def w(v):
        return max(1, int(round(v * u)))

    if name == "bulb":
        r = s(28)
        d.ellipse([(c - r, c - r - s(6)), (c + r, c + r - s(6))], outline=col, width=w(5))
        d.rectangle([(c - s(10), c + r - s(2)), (c + s(10), c + r + s(10))], fill=col)
    elif name == "chart":
        d.rectangle([(c - s(26), c), (c - s(12), c + s(30))], fill=col)
        d.rectangle([(c - s(7), c - s(14)), (c + s(7), c + s(30))], fill=col)
        d.rectangle([(c + s(12), c - s(28)), (c + s(26), c + s(30))], fill=col)
    elif name == "briefcase":
        d.rectangle([(c - s(30), c - s(10)), (c + s(30), c + s(26))], outline=col, width=w(5))
        d.rectangle([(c - s(14), c - s(24)), (c + s(14), c - s(10))], outline=col, width=w(5))
        d.line([(c - s(30), c + s(4)), (c + s(30), c + s(4))], fill=col, width=w(4))
    elif name == "star":
        pts = []
        for i in range(10):
            ang = math.radians(-90 + i * 36)
            rad = s(32) if i % 2 == 0 else s(14)
            pts.append((c + rad * math.cos(ang), c + rad * math.sin(ang)))
        d.polygon(pts, fill=col)
    elif name == "gear":
        d.ellipse([(c - s(20), c - s(20)), (c + s(20), c + s(20))], outline=col, width=w(6))
        d.ellipse([(c - s(8), c - s(8)), (c + s(8), c + s(8))], fill=col)
        for deg in range(0, 360, 45):
            a = math.radians(deg)
            d.line([(c + s(22) * math.cos(a), c + s(22) * math.sin(a)),
                    (c + s(32) * math.cos(a), c + s(32) * math.sin(a))], fill=col, width=w(6))
    elif name == "user":
        d.ellipse([(c - s(14), c - s(30)), (c + s(14), c - s(2))], fill=col)
        d.pieslice([(c - s(28), c + s(2)), (c + s(28), c + s(58))], 180, 360, fill=col)
    elif name == "check":
        d.line([(c - s(24), c + s(2)), (c - s(8), c + s(20))], fill=col, width=w(9))
        d.line([(c - s(8), c + s(20)), (c + s(26), c - s(20))], fill=col, width=w(9))
    elif name == "search":
        d.ellipse([(c - s(26), c - s(26)), (c + s(8), c + s(8))], outline=col, width=w(6))
        d.line([(c + s(6), c + s(6)), (c + s(28), c + s(28))], fill=col, width=w(8))
    elif name == "heart":
        r = s(16)
        d.ellipse([(c - s(30), c - s(26)), (c - s(30) + 2 * r + s(8), c - s(26) + 2 * r + s(8))], fill=col)
        d.ellipse([(c + s(30) - 2 * r - s(8), c - s(26)), (c + s(30), c - s(26) + 2 * r + s(8))], fill=col)
        d.polygon([(c - s(29), c - s(2)), (c + s(29), c - s(2)), (c, c + s(32))], fill=col)
    buf = BytesIO()
    img.save(buf, format="PNG")
    buf.seek(0)
    return buf


# --------------------------------------------------------------------------
# Low-level helpers
# --------------------------------------------------------------------------

def _cpl(size_pt: float, width_in: float, bold: bool, title_font: bool) -> int:
    factor = 0.64 if title_font else 0.56
    if bold:
        factor += 0.04
    return max(1, int(width_in * 72 / (factor * size_pt)))


def est_lines(text: str, size_pt: float, width_in: float, bold: bool, title_font: bool) -> int:
    """Conservative, word-aware estimate of wrapped line count (no font metrics needed)."""
    cpl = _cpl(size_pt, width_in, bold, title_font)
    lines = 0
    for para in str(text).split("\n"):
        cur, n = 0, 1
        for word in para.split():
            wl = len(word)
            if wl > cpl:                      # a word wider than the box breaks mid-word
                n += math.ceil(wl / cpl) - 1 + (1 if cur else 0)
                cur = wl % cpl
            elif cur == 0:
                cur = wl
            elif cur + 1 + wl <= cpl:
                cur += 1 + wl
            else:
                n += 1
                cur = wl
        lines += n
    return lines


def fit_size(text, width_in, height_in, max_pt, min_pt, bold=False, title_font=False, spacing=1.2):
    """Largest size (<= max_pt) where the text fits the box and no word breaks mid-word."""
    longest = max((len(w) for w in str(text).split()), default=0)
    size = max_pt
    while size > min_pt:
        needed = est_lines(text, size, width_in, bold, title_font) * size * spacing / 72
        if needed <= height_in and longest <= _cpl(size, width_in, bold, title_font):
            return size
        size -= 1
    return min_pt


def rect(slide, x, y, w, h, fill, radius=None, line=None, shape=None):
    kind = shape or (MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE)
    shp = slide.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
    if radius and kind == MSO_SHAPE.ROUNDED_RECTANGLE:
        shp.adjustments[0] = min(0.5, radius / min(w, h))
    shp.fill.solid()
    shp.fill.fore_color.rgb = COLORS[fill]
    if line:
        shp.line.color.rgb = COLORS[line]
        shp.line.width = Pt(1)
    else:
        shp.line.fill.background()
    shp.shadow.inherit = False
    # Drop the theme style reference too: some renderers (LibreOffice, Keynote)
    # still apply the theme's shadow even when the shape has an empty effect list.
    style = shp._element.find(qn("p:style"))
    if style is not None:
        shp._element.remove(style)
    return shp


def text(slide, x, y, w, h, content, size, color="ink", font=FONT_BODY, bold=False,
         align="l", anchor="t", min_size=None, spacing=1.15):
    """Add a text box. If min_size is given, shrink-to-fit using a conservative estimate."""
    content = "" if content is None else str(content)
    if min_size is not None:
        size = fit_size(content, w, h, size, min_size, bold, font == FONT_TITLE, spacing + 0.05)
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = {"t": MSO_ANCHOR.TOP, "m": MSO_ANCHOR.MIDDLE, "b": MSO_ANCHOR.BOTTOM}[anchor]
    for i, para in enumerate(content.split("\n")):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT}[align]
        p.line_spacing = spacing
        r = p.add_run()
        r.text = para
        r.font.name = font
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.color.rgb = COLORS[color]
    return tb


def background(slide, name):
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = COLORS[name]


def icon_chip(slide, x, y, size, accent, icon, warn):
    """Rounded square chip in the accent colour with a Pillow-drawn icon."""
    rect(slide, x, y, size, size, accent, radius=size * 0.22)
    if icon in ICON_NAMES:
        pad = size * 0.2
        slide.shapes.add_picture(icon_png(icon, PALETTE[on_color(accent)]),
                                 Inches(x + pad), Inches(y + pad),
                                 Inches(size - 2 * pad), Inches(size - 2 * pad))
    elif icon:
        warn(f"unknown icon '{icon}' (valid: {', '.join(ICON_NAMES)}), rendering an empty chip")


def shared_size(texts, width_in, height_in, max_pt, min_pt, bold=False, title_font=False, spacing=1.2):
    """One font size for a set of sibling boxes: the largest size at which every text fits.

    Used for titles and descriptions in rows of cards, so a single long label shrinks
    the whole row instead of standing out at a smaller size.
    """
    return min((fit_size(t, width_in, height_in, max_pt, min_pt, bold, title_font, spacing)
                for t in texts if t), default=max_pt)


def split_title(title: str):
    """Split a long cover title into two lines, first slightly shorter when possible.

    A line made of a single word is never produced (unless the title has only two words),
    so a title like "How companies integrate AI" breaks as "How companies / integrate AI".
    """
    if "\n" in title:                         # the author chose the break: keep it
        return [line.strip() for line in title.split("\n") if line.strip()]
    words = title.split()
    if len(title) <= 22 or len(words) < 2:
        return [title]
    best, best_score = None, None
    for i in range(1, len(words)):
        a, b = " ".join(words[:i]), " ".join(words[i:])
        if len(words) > 2 and (i == 1 or i == len(words) - 1):
            continue                          # no orphan word on either line
        score = abs(len(a) - 0.45 * len(title))
        if len(a) > len(b):
            score += 2                        # prefer a shorter first line, but not at any cost
        if len(words[i - 1]) <= 3 and words[i - 1].islower():
            score += 8                        # don't end line one on "to", "of", "per", "il"...
        if best_score is None or score < best_score:
            best, best_score = [a, b], score
    return best or [title]


def req(spec, key, kind):
    if key not in spec or spec[key] in (None, "", []):
        raise SlideError(f"'{kind}' slide needs a '{key}' field")
    return spec[key]


def limit(items, kind, lo=1):
    hi = LIMITS[kind]
    if len(items) > hi:
        raise SlideError(f"'{kind}' slide allows at most {hi} items, got {len(items)}")
    if len(items) < lo:
        raise SlideError(f"'{kind}' slide needs at least {lo} items, got {len(items)}")


# --------------------------------------------------------------------------
# Deck
# --------------------------------------------------------------------------

class Deck:
    def __init__(self, title="", author=""):
        self.prs = Presentation()
        self.prs.slide_width, self.prs.slide_height = SLIDE_W, SLIDE_H
        self.prs.core_properties.title = title
        # python-pptx's default template carries its own author metadata: reset it
        props = self.prs.core_properties
        props.author = author or ""
        props.last_modified_by = author or ""
        props.created = props.modified = datetime.now()
        self.n = 0
        self.accent_i = 0
        self.quote_i = 0

    # -- bookkeeping --------------------------------------------------------
    def warn(self, msg):
        print(f"warning: slide {self.n}: {msg}", file=sys.stderr)

    def new_slide(self, bg="cream"):
        slide = self.prs.slides.add_slide(self.prs.slide_layouts[6])
        self.n += 1
        background(slide, bg)
        return slide

    def next_accent(self):
        a = ACCENT_CYCLE[self.accent_i % len(ACCENT_CYCLE)]
        self.accent_i += 1
        return a

    # -- shared chrome -------------------------------------------------------
    def mark(self, slide, color):
        """Small editorial corner mark, top-left."""
        rect(slide, M, 0.5, 0.17, 0.17, color)
        rect(slide, M + 0.27, 0.575, 0.55, 0.035, color)

    def badge(self, slide, accent):
        """Page-number badge, bottom-right, in the slide's accent."""
        x, y, s = W - M - 0.55, H - 0.8, 0.55
        rect(slide, x, y, s, s, accent, radius=0.12)
        text(slide, x, y, s, s, f"{self.n:02d}", 14, on_color(accent), FONT_TITLE, bold=True,
             align="c", anchor="m")

    def chrome(self, slide, accent):
        self.mark(slide, accent)
        self.badge(slide, accent)

    def header(self, slide, title, eyebrow=None, subtitle=None):
        if eyebrow:
            text(slide, M, 0.95, CW, 0.3, str(eyebrow).upper(), 12, "blu", bold=True)
        text(slide, M, 1.25, CW, 0.8, title, 32, "ink", FONT_TITLE, bold=True, min_size=20, spacing=1.05)
        if subtitle:
            text(slide, M, 2.05, CW, 0.4, subtitle, 16, "gray", min_size=12)

    def card(self, slide, x, y, w, h):
        return rect(slide, x, y, w, h, "white", radius=0.12, line="gray_light")

    def standard(self, s, kind):
        """Create a content slide: accent, chrome, header."""
        accent = self.next_accent()
        slide = self.new_slide()
        self.chrome(slide, accent)
        self.header(slide, req(s, "title", kind), s.get("eyebrow"), s.get("subtitle"))
        return slide, accent

    # -- slide types ---------------------------------------------------------
    def cover(self, s):
        slide = self.new_slide()
        self.mark(slide, "blu")
        lines = split_title(req(s, "title", "cover"))
        longest = max(len(l) for l in lines)
        size = max(28, min(60, 7.4 * 72 / (0.68 * longest)))
        text(slide, M, 1.9, 7.6, 2.8, "\n".join(lines), size, "ink", FONT_TITLE, bold=True,
             anchor="b", spacing=1.05)
        if s.get("subtitle"):
            text(slide, M, 4.95, 7.0, 1.3, s["subtitle"], 20, "gray", min_size=13)
        rect(slide, 9.0, 1.2, 3.3, 3.3, "blu", radius=0.4)
        rect(slide, 10.4, 3.3, 2.4, 2.4, "oro", radius=0.3)
        rect(slide, 8.5, 4.6, 2.0, 2.0, "corallo", radius=0.25)
        return slide

    def toc(self, s):
        sections = req(s, "sections", "toc")
        limit(sections, "toc")
        accent = self.next_accent()
        slide = self.new_slide()
        self.chrome(slide, accent)
        self.header(slide, s.get("title", "Contents"), s.get("eyebrow"), s.get("subtitle"))
        colw = (CW - 0.5) / 2
        for i, sec in enumerate(sections):
            if isinstance(sec, str):
                sec = {"title": sec}
            col, row = i % 2, i // 2
            x, y = M + col * (colw + 0.5), CONTENT_TOP + row * 1.38
            text(slide, x, y, 0.95, 0.7, sec.get("number", f"{i + 1:02d}"), 30, "blu", FONT_TITLE, bold=True)
            text(slide, x + 1.05, y + 0.02, colw - 1.05, 0.45, sec.get("title", ""), 18, "ink", FONT_TITLE,
                 bold=True, min_size=13)
            if sec.get("description"):
                text(slide, x + 1.05, y + 0.5, colw - 1.05, 0.75, sec["description"], 14, "gray", min_size=11)
        return slide

    def section(self, s):
        accent = self.next_accent()
        fg = on_color(accent)
        slide = self.new_slide(bg=accent)
        self.mark(slide, fg)
        text(slide, M, 1.5, 6, 1.8, str(s.get("number", f"{self.accent_i:02d}")), 110, fg, FONT_TITLE, bold=True)
        text(slide, M, 3.5, 10.8, 1.8, req(s, "title", "section"), 44, fg, FONT_TITLE, bold=True,
             min_size=26, spacing=1.05)
        if s.get("subtitle"):
            text(slide, M, 5.5, 9.5, 0.9, s["subtitle"], 20, fg, min_size=13)
        return slide

    def body(self, s):
        content = req(s, "content", "body")
        cols = content if isinstance(content, list) else [content]
        if len(cols) > 2:
            raise SlideError("'body' content can be a string or a list of at most 2 strings")
        slide, _ = self.standard(s, "body")
        w = CW if len(cols) == 1 else (CW - 0.3) / 2
        longest = max(cols, key=len)
        size = fit_size(longest, w - 0.8, CONTENT_H - 0.7, 20, 12, spacing=1.25)
        need = est_lines(longest, size, w - 0.8, False, False) * size * 1.25 / 72 + 0.7
        h = max(1.8, min(CONTENT_H, need))
        y = CONTENT_TOP + (CONTENT_H - h) / 2    # short text: centre the card, no empty band below
        for i, col in enumerate(cols):
            x = M + i * (w + 0.3)
            self.card(slide, x, y, w, h)
            text(slide, x + 0.4, y + 0.35, w - 0.8, h - 0.7, col, size, "gray")
        return slide

    def list_(self, s):
        items = req(s, "items", "list")
        limit(items, "list")
        slide, accent = self.standard(s, "list")
        row_h, gap = 0.88, 0.12
        for i, it in enumerate(items):
            y = CONTENT_TOP + i * (row_h + gap)
            self.card(slide, M, y, CW, row_h)
            rect(slide, M + 0.2, y + 0.15, 0.6, 0.6, accent, radius=0.12)
            text(slide, M + 0.2, y + 0.15, 0.6, 0.6, f"{i + 1}", 18, on_color(accent), FONT_TITLE,
                 bold=True, align="c", anchor="m")
            text(slide, M + 1.05, y + 0.1, CW - 1.35, row_h - 0.2, it, 18, "ink", min_size=12, anchor="m")
        return slide

    def cards(self, s):
        items = req(s, "items", "cards")
        limit(items, "cards", lo=2)
        slide, accent = self.standard(s, "cards")
        n = len(items)
        w = (CW - (n - 1) * 0.3) / n
        any_icon = any(it.get("icon") for it in items)
        y0 = CONTENT_TOP + 0.4 + (0.95 if any_icon else 0)
        t_size = shared_size([it.get("title", "") for it in items], w - 0.6, 0.8, 20, 13, True, True, 1.1)
        d_size = shared_size([it.get("description", "") for it in items], w - 0.6,
                             CONTENT_TOP + CONTENT_H - (y0 + 0.9) - 0.3, 15, 11, spacing=1.2)
        for i, it in enumerate(items):
            x = M + i * (w + 0.3)
            self.card(slide, x, CONTENT_TOP, w, CONTENT_H)
            rect(slide, x, CONTENT_TOP, w, 0.09, accent)
            y = CONTENT_TOP + 0.4
            if any_icon:
                if it.get("icon"):
                    icon_chip(slide, x + 0.3, y, 0.7, accent, it["icon"], self.warn)
                y += 0.95
            text(slide, x + 0.3, y, w - 0.6, 0.8, it.get("title", ""), t_size, "ink", FONT_TITLE, bold=True,
                 spacing=1.05)
            ty = y + 0.9
            text(slide, x + 0.3, ty, w - 0.6, CONTENT_TOP + CONTENT_H - ty - 0.3, it.get("description", ""),
                 d_size, "gray")
        return slide

    def grid_5(self, s):
        items = req(s, "items", "grid_5")
        limit(items, "grid_5")
        slide, accent = self.standard(s, "grid_5")
        cols, gap, ch = 4, 0.25, 1.87
        w = (CW - (cols - 1) * gap) / cols
        t_size = shared_size([it.get("title", "") for it in items], w - 0.44, 0.35, 15, 11, True, True, 1.2)
        d_size = shared_size([it.get("description", "") for it in items], w - 0.44, ch - 1.4, 12, 10)
        for i, it in enumerate(items):
            x = M + (i % cols) * (w + gap)
            y = CONTENT_TOP + (i // cols) * (ch + gap)
            self.card(slide, x, y, w, ch)
            icon_chip(slide, x + 0.22, y + 0.22, 0.55, accent, it.get("icon"), self.warn)
            text(slide, x + 0.22, y + 0.9, w - 0.44, 0.35, it.get("title", ""), t_size, "ink", FONT_TITLE,
                 bold=True)
            text(slide, x + 0.22, y + 1.27, w - 0.44, ch - 1.4, it.get("description", ""), d_size, "gray")
        return slide

    def quote(self, s):
        accent = QUOTE_CYCLE[self.quote_i % len(QUOTE_CYCLE)]
        self.quote_i += 1
        fg = on_color(accent)
        slide = self.new_slide(bg=accent)
        self.mark(slide, fg)
        text(slide, 1.2, 1.4, W - 2.4, 4.0, "“" + req(s, "quote", "quote") + "”", 36, fg,
             FONT_TITLE, bold=True, anchor="m", min_size=20, spacing=1.15)
        if s.get("attribution"):
            text(slide, 1.2, 5.75, W - 2.4, 0.5, s["attribution"], 18, fg, min_size=12)
        return slide

    def timeline(self, s):
        events = req(s, "events", "timeline")
        limit(events, "timeline")
        slide, accent = self.standard(s, "timeline")
        n = len(events)
        colw = CW / n
        rect(slide, M, 3.575, CW, 0.015, "gray")
        t_size = shared_size([ev.get("label", "") for ev in events], colw - 0.3, 0.8, 18, 12, True, True, 1.1)
        d_size = shared_size([ev.get("description", "") for ev in events], colw - 0.3, 1.6, 14, 10)
        for i, ev in enumerate(events):
            x = M + i * colw
            rect(slide, x, 3.37, 0.42, 0.42, accent, shape=MSO_SHAPE.OVAL)
            text(slide, x, 4.1, colw - 0.3, 0.8, ev.get("label", ""), t_size, "ink", FONT_TITLE, bold=True,
                 spacing=1.05)
            text(slide, x, 5.0, colw - 0.3, 1.6, ev.get("description", ""), d_size, "gray")
        return slide

    def table(self, s):
        headers, rows = req(s, "headers", "table"), req(s, "rows", "table")
        limit(rows, "table")
        slide, _ = self.standard(s, "table")
        ncol, nrow = len(headers), len(rows) + 1
        row_h = min(0.6, CONTENT_H / nrow)
        gf = slide.shapes.add_table(nrow, ncol, Inches(M), Inches(CONTENT_TOP), Inches(CW), Inches(row_h * nrow))
        tbl = gf.table
        tbl.first_row, tbl.horz_banding = True, False
        size = 14 if (nrow <= 6 and ncol <= 4) else 12

        def fill_cell(cell, value, fill, color, font, bold):
            cell.fill.solid()
            cell.fill.fore_color.rgb = COLORS[fill]
            cell.margin_left = cell.margin_right = Inches(0.14)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = cell.text_frame.paragraphs[0]
            r = p.add_run()
            r.text = str(value)
            r.font.name, r.font.size, r.font.bold = font, Pt(size), bold
            r.font.color.rgb = COLORS[color]

        for c, h in enumerate(headers):          # rule 3: header is always Blu / White
            fill_cell(tbl.cell(0, c), h, "blu", "white", FONT_TITLE, True)
        for r_i, row in enumerate(rows, start=1):
            for c in range(ncol):
                val = row[c] if c < len(row) else ""
                fill_cell(tbl.cell(r_i, c), val, "white" if r_i % 2 else "gray_light", "ink", FONT_BODY, False)
        for r_i in range(nrow):
            tbl.rows[r_i].height = Inches(row_h)
        return slide

    def chart(self, s):
        slide, accent = self.standard(s, "chart")
        rect(slide, M, CONTENT_TOP, CW, CONTENT_H, "gray_light", radius=0.12)
        text(slide, M, CONTENT_TOP, CW, CONTENT_H, "[Chart placeholder: no charting library connected]",
             16, "gray", align="c", anchor="m")
        return slide

    def roadmap(self, s):
        phases = req(s, "phases", "roadmap")
        limit(phases, "roadmap")
        slide, accent = self.standard(s, "roadmap")
        n = len(phases)
        colw = CW / n
        rect(slide, M, 3.595, CW, 0.015, "gray")
        t_size = shared_size([ph.get("label", "") for ph in phases], colw - 0.3, 0.7, 18, 12, True, True, 1.1)
        d_size = shared_size([ph.get("description", "") for ph in phases], colw - 0.3, 1.5, 14, 10)
        for i, ph in enumerate(phases):
            x = M + i * colw
            text(slide, x, 2.7, colw - 0.3, 0.3, str(ph.get("phase", "")).upper(), 12, "blu", bold=True)
            icon_chip(slide, x, 3.2, 0.8, accent, ph.get("icon"), self.warn)
            text(slide, x, 4.3, colw - 0.3, 0.7, ph.get("label", ""), t_size, "ink", FONT_TITLE, bold=True,
                 spacing=1.05)
            text(slide, x, 5.1, colw - 0.3, 1.5, ph.get("description", ""), d_size, "gray")
        return slide

    def split(self, s):
        accent = self.next_accent()
        slide = self.new_slide()
        self.chrome(slide, accent)
        side = s.get("image_side", "right")
        img_w, txt_w, gap, top, h = 5.6, 5.7, CW - 5.6 - 5.7, 1.2, 5.1
        img_x = M if side == "left" else M + txt_w + gap
        txt_x = M + img_w + gap if side == "left" else M
        path = s.get("image")
        placed = False
        if path:
            p = Path(path)
            if p.exists():
                im = Image.open(p).convert("RGB")
                target = img_w / h
                iw, ih = im.size
                if iw / ih > target:
                    nw = int(ih * target)
                    im = im.crop(((iw - nw) // 2, 0, (iw - nw) // 2 + nw, ih))
                else:
                    nh = int(iw / target)
                    im = im.crop((0, (ih - nh) // 2, iw, (ih - nh) // 2 + nh))
                buf = BytesIO()
                im.save(buf, format="PNG")
                buf.seek(0)
                slide.shapes.add_picture(buf, Inches(img_x), Inches(top), Inches(img_w), Inches(h))
                placed = True
            else:
                self.warn(f"image '{path}' not found, using placeholder")
        if not placed:
            rect(slide, img_x, top, img_w, h, accent, radius=0.15)
            text(slide, img_x, top, img_w, h, "[Image: " + (s.get("image_alt") or "to be added") + "]", 16,
                 on_color(accent), align="c", anchor="m")
        title = req(s, "title", "split")
        t_size = fit_size(title, txt_w, 1.5, 30, 20, True, True, 1.1)
        t_h = est_lines(title, t_size, txt_w, True, True) * t_size * 1.1 / 72
        text(slide, txt_x, top, txt_w, t_h + 0.1, title, t_size, "ink", FONT_TITLE, bold=True, spacing=1.05)
        c_top = top + t_h + 0.45
        text(slide, txt_x, c_top, txt_w, top + h - c_top, req(s, "content", "split"), 17, "gray", min_size=11)
        return slide

    def stats(self, s):
        items = req(s, "items", "stats")
        limit(items, "stats")
        slide, _ = self.standard(s, "stats")
        n = len(items)
        cols = n if n <= 3 else 2
        rows = 1 if n <= 3 else 2
        gap = 0.3
        bw = (CW - (cols - 1) * gap) / cols
        bh = (CONTENT_H - (rows - 1) * gap) / rows
        if rows == 1:
            bh = min(bh, 3.2)
        for i, it in enumerate(items):
            fill = ACCENT_CYCLE[i % 3]
            fg = on_color(fill)
            x, y = M + (i % cols) * (bw + gap), CONTENT_TOP + (i // cols) * (bh + gap)
            rect(slide, x, y, bw, bh, fill, radius=0.15)
            text(slide, x + 0.4, y + 0.2, bw - 0.8, bh * 0.5, it.get("value", ""), 48, fg, FONT_TITLE,
                 bold=True, min_size=24, anchor="b")
            text(slide, x + 0.4, y + bh * 0.62, bw - 0.8, bh * 0.32, it.get("caption", ""), 16, fg, min_size=10)
        return slide

    def process(self, s):
        items = req(s, "items", "process")
        limit(items, "process")
        slide, _ = self.standard(s, "process")
        n = len(items)
        gap = 0.2
        bw = (CW - (n - 1) * gap) / n
        defaults = ["search", "bulb", "gear", "check", "star"]
        t_size = shared_size([it.get("title", "") for it in items], bw - 0.5, 0.8, 18, 12, True, True, 1.1)
        d_size = shared_size([it.get("description", "") for it in items], bw - 0.5, 1.5, 14, 10)
        for i, it in enumerate(items):
            fill = ACCENT_CYCLE[i % 3]
            fg = on_color(fill)
            x = M + i * (bw + gap)
            rect(slide, x, CONTENT_TOP, bw, 3.6, fill, radius=0.15)
            rect(slide, x + 0.25, CONTENT_TOP + 0.25, 0.7, 0.7, "white", radius=0.15)
            name = it.get("icon") or defaults[i % len(defaults)]
            if name in ICON_NAMES:
                slide.shapes.add_picture(icon_png(name, PALETTE["ink"]), Inches(x + 0.4),
                                         Inches(CONTENT_TOP + 0.4), Inches(0.4), Inches(0.4))
            else:
                self.warn(f"unknown icon '{name}' (valid: {', '.join(ICON_NAMES)})")
            text(slide, x + 0.25, CONTENT_TOP + 1.2, bw - 0.5, 0.8, it.get("title", ""), t_size, fg, FONT_TITLE,
                 bold=True, spacing=1.05)
            text(slide, x + 0.25, CONTENT_TOP + 2.05, bw - 0.5, 1.5, it.get("description", ""), d_size, fg)
        return slide

    def closing(self, s):
        slide = self.new_slide()
        self.mark(slide, "blu")
        text(slide, M, 1.8, 7.6, 2.0, s.get("title", "Thank you!"), 66, "ink", FONT_TITLE, bold=True,
             anchor="b", min_size=36)
        y = 4.2
        for key in ("email", "phone", "website"):
            val = (s.get("contact") or {}).get(key)
            if val:
                text(slide, M, y, 7.6, 0.45, val, 22, "ink")
                y += 0.6
        rect(slide, 9.2, 1.4, 3.0, 3.0, "oro", radius=0.4)
        rect(slide, 10.5, 3.4, 2.3, 2.3, "corallo", radius=0.3)
        rect(slide, 8.7, 4.4, 1.9, 1.9, "blu", radius=0.25)
        return slide

    # -- dispatch ------------------------------------------------------------
    def add(self, spec, index):
        kind = spec.get("type")
        if kind == "icons":
            kind = "grid_5"
        if kind not in SLIDE_TYPES:
            raise SlideError(f"slide {index}: unknown slide type '{kind}' (valid: {', '.join(SLIDE_TYPES)})")
        method = getattr(self, "list_" if kind == "list" else kind)
        try:
            slide = method(spec)
        except SlideError as e:
            raise SlideError(f"slide {index}: {e}") from None
        if spec.get("notes"):
            slide.notes_slide.notes_text_frame.text = str(spec["notes"])
        return slide


def build(outline: dict) -> Presentation:
    deck = Deck(outline.get("presentation_title", ""), outline.get("author", ""))
    slides = outline.get("slides")
    if not slides:
        raise SlideError("outline needs a non-empty 'slides' list")
    for i, spec in enumerate(slides, start=1):
        deck.add(spec, i)
    return deck.prs


def main(argv):
    if len(argv) != 3:
        print(__doc__)
        return 2
    src, dst = Path(argv[1]), Path(argv[2])
    try:
        outline = json.loads(src.read_text(encoding="utf-8"))
        prs = build(outline)
    except (OSError, json.JSONDecodeError, SlideError) as e:
        print(f"error: {e}", file=sys.stderr)
        return 1
    prs.save(dst)
    print(f"Generated: {dst}")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
