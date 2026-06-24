"""
lumenore_kit.py — Lumenore AI / Netlink brand design system.

Reproduces the look of the client `Presentation1.pptx` template:
  * Light background, vivid-blue bold slide titles, cyan sub-headers.
  * Soft light-blue rounded panels with bullet lists.
  * KPI "stat" cards with a coloured top border.
  * Lumenore logo + Netlink co-brand footer with social icons.

Low-level primitives are reused from `deckkit`.
"""

from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR, MSO_AUTO_SIZE

from deckkit import (
    shp, oval, rect, rrect, line, text, set_bg, _tint, draw_icon, badge,
    BODY_FONT, TITLE_FONT,
)

# --------------------------------------------------------------------------- #
#  Brand palette (sampled from the client template)
# --------------------------------------------------------------------------- #
LBLUE   = RGBColor(0x21, 0x6A, 0xDF)   # vivid royal-blue slide titles
CYAN    = RGBColor(0x12, 0x9C, 0xD9)   # cyan sub-headers
NAVY    = RGBColor(0x14, 0x26, 0x4A)   # dark headers / architecture bands
INK     = RGBColor(0x1C, 0x2B, 0x45)   # strong text
SLATE   = RGBColor(0x3C, 0x49, 0x5C)   # body text
GRAYLAB = RGBColor(0x7A, 0x86, 0x99)   # small grey labels
SOFT    = RGBColor(0xEA, 0xF3, 0xFC)   # light-blue panel fill
SOFT2   = RGBColor(0xE5, 0xEF, 0xFA)
LINE    = RGBColor(0xD9, 0xE4, 0xF2)
TEAL    = RGBColor(0x14, 0xBF, 0xC8)
WHITE   = RGBColor(0xFF, 0xFF, 0xFF)
GREEN   = RGBColor(0x15, 0xB3, 0x6A)
AMBER   = RGBColor(0xF5, 0xA6, 0x23)
ORANGE  = RGBColor(0xF2, 0x6A, 0x35)   # Netlink mark
PURPLE  = RGBColor(0x7A, 0x5C, 0xF0)   # Lumenore "AI" badge

BRONZE  = RGBColor(0xB5, 0x73, 0x2B)
SILVER  = RGBColor(0x8A, 0x93, 0xA3)
GOLD    = RGBColor(0xE0, 0xA5, 0x2E)
RISK_DARK = RGBColor(0x1F, 0x3B, 0x73)
RISK_MID  = RGBColor(0x2E, 0x6F, 0xE0)

LIGHTBG = RGBColor(0xFF, 0xFF, 0xFF)


# --------------------------------------------------------------------------- #
#  Gradient helper
# --------------------------------------------------------------------------- #
def grad(shape, c1, c2, angle=90):
    shape.fill.gradient()
    stops = shape.fill.gradient_stops
    stops[0].position = 0.0
    stops[0].color.rgb = c1
    stops[1].position = 1.0
    stops[1].color.rgb = c2
    try:
        shape.fill.gradient_angle = angle
    except Exception:
        pass
    shape.line.fill.background()
    try:
        shape.shadow.inherit = False
    except Exception:
        pass
    return shape


def grad_rrect(slide, x, y, w, h, c1, c2, angle=90, radius=0.5):
    s = shp(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h, fill=c1, adj=[radius])
    grad(s, c1, c2, angle)
    return s


# --------------------------------------------------------------------------- #
#  Logos & footer
# --------------------------------------------------------------------------- #
def lumenore_logo(slide, x, y, h=0.40, word_color=NAVY):
    """Stylised Lumenore 'L' mark + LUMENORE wordmark + purple AI badge."""
    bw = h * 0.30
    # vertical bar (blue -> teal gradient)
    grad_rrect(slide, x, y, bw, h, RGBColor(0x3E, 0x8F, 0xE0), TEAL, angle=90,
               radius=0.45)
    # foot
    grad_rrect(slide, x, y + h - bw, h * 0.66, bw, TEAL,
               RGBColor(0x3E, 0x8F, 0xE0), angle=0, radius=0.5)
    # wordmark
    wx = x + h * 0.95
    text(slide, wx, y - h * 0.07, h * 6.0, h * 1.2,
         [{"text": "LUMENORE", "size": h * 41, "color": word_color, "bold": True,
           "font": TITLE_FONT, "space_after": 0}],
         anchor=MSO_ANCHOR.MIDDLE, space_after=0)
    # AI badge
    bx = wx + h * (0.118 * len("LUMENORE")) * 6.0 / 6.0  # approx after wordmark
    bx = wx + h * 3.02
    bd = h * 0.5
    rrect(slide, bx, y, bd, bd, fill=PURPLE, radius=0.30)
    text(slide, bx - 0.02, y - 0.02, bd + 0.04, bd + 0.04,
         [{"text": "AI", "size": h * 20, "color": WHITE, "bold": True,
           "align": PP_ALIGN.CENTER, "font": TITLE_FONT, "space_after": 0}],
         anchor=MSO_ANCHOR.MIDDLE, space_after=0)


def netlink_mark(slide, x, y, h=0.34):
    grad_rrect(slide, x, y, h, h, ORANGE, RGBColor(0xF4, 0x9A, 0x3A), angle=45,
               radius=0.22)
    text(slide, x - 0.02, y - 0.03, h + 0.04, h + 0.04,
         [{"text": "N", "size": h * 46, "color": WHITE, "bold": True,
           "align": PP_ALIGN.CENTER, "font": TITLE_FONT, "space_after": 0}],
         anchor=MSO_ANCHOR.MIDDLE, space_after=0)


def _yt(slide, x, y, h):
    rrect(slide, x, y, h * 1.35, h, fill=RGBColor(0xFF, 0x00, 0x00), radius=0.30)
    t = shp(slide, MSO_SHAPE.ISOSCELES_TRIANGLE, x + h * 0.52, y + h * 0.28,
            h * 0.34, h * 0.44, fill=WHITE)
    t.rotation = 90


def _li(slide, x, y, h):
    rrect(slide, x, y, h, h, fill=RGBColor(0x0A, 0x66, 0xC2), radius=0.22)
    text(slide, x - 0.02, y - 0.04, h + 0.04, h + 0.04,
         [{"text": "in", "size": h * 38, "color": WHITE, "bold": True,
           "align": PP_ALIGN.CENTER, "font": TITLE_FONT, "space_after": 0}],
         anchor=MSO_ANCHOR.MIDDLE, space_after=0)


def _x(slide, x, y, h):
    rrect(slide, x, y, h, h, fill=RGBColor(0x10, 0x10, 0x10), radius=0.22)
    text(slide, x - 0.02, y - 0.05, h + 0.04, h + 0.04,
         [{"text": "X", "size": h * 38, "color": WHITE, "bold": True,
           "align": PP_ALIGN.CENTER, "font": TITLE_FONT, "space_after": 0}],
         anchor=MSO_ANCHOR.MIDDLE, space_after=0)


def brand_footer(slide, page=None, total=None, on_dark=False):
    """Co-brand footer: Netlink + Lumenore (left), url + socials (right)."""
    y = 7.06
    line(slide, 0.55, y, 12.78, y, LINE if not on_dark else _tint(NAVY, 0.25), 0.75)
    fy = y + 0.10
    netlink_mark(slide, 0.55, fy, 0.30)
    text(slide, 0.92, fy - 0.02, 1.0, 0.34,
         [{"text": "netlink", "size": 11, "color": (WHITE if on_dark else NAVY),
           "bold": True, "space_after": 0}], anchor=MSO_ANCHOR.MIDDLE,
         space_after=0)
    line(slide, 1.74, fy - 0.01, 1.74, fy + 0.31,
         LINE if not on_dark else _tint(NAVY, 0.3), 1.0)
    lumenore_logo(slide, 1.92, fy + 0.01, 0.27,
                  word_color=(WHITE if on_dark else NAVY))
    # right side
    url_color = GRAYLAB if not on_dark else _tint(NAVY, 0.6)
    text(slide, 8.7, fy, 2.4, 0.34,
         [{"text": "www.lumenore.com", "size": 10.5, "color": url_color,
           "align": PP_ALIGN.RIGHT, "space_after": 0}],
         anchor=MSO_ANCHOR.MIDDLE, space_after=0)
    sx = 11.35
    _yt(slide, sx, fy + 0.02, 0.26)
    _li(slide, sx + 0.50, fy + 0.02, 0.26)
    _x(slide, sx + 0.88, fy + 0.02, 0.26)
    if page is not None:
        text(slide, 12.3, fy, 0.5, 0.34,
             [{"text": str(page), "size": 9, "color": url_color,
               "align": PP_ALIGN.RIGHT, "space_after": 0}],
             anchor=MSO_ANCHOR.MIDDLE, space_after=0)


# --------------------------------------------------------------------------- #
#  Content components
# --------------------------------------------------------------------------- #
def slide_title(slide, title, sub=None, x=0.6, y=0.34, color=LBLUE, size=30):
    text(slide, x, y, 12.2, 0.7,
         [{"text": title, "size": size, "color": color, "bold": True,
           "font": TITLE_FONT, "space_after": 0}], space_after=0)
    if sub:
        text(slide, x, y + 0.62, 12.2, 0.6, sub, size=12.5, color=SLATE,
             font=BODY_FONT, spacing=1.02, space_after=0)


def kpi_stat(slide, x, y, w, h, label, value, sub, top=TEAL):
    rrect(slide, x, y, w, h, fill=SOFT, radius=0.07)
    rrect(slide, x, y, w, 0.07, fill=top, radius=0.0)
    text(slide, x, y + 0.18, w, 0.3,
         [{"text": label, "size": 11, "color": GRAYLAB, "bold": False,
           "align": PP_ALIGN.CENTER, "space_after": 0}], space_after=0)
    text(slide, x, y + 0.44, w, 0.5,
         [{"text": value, "size": 27, "color": NAVY, "bold": True,
           "align": PP_ALIGN.CENTER, "font": TITLE_FONT, "space_after": 0}],
         space_after=0)
    text(slide, x + 0.1, y + h - 0.42, w - 0.2, 0.4,
         [{"text": sub, "size": 9.5, "color": GRAYLAB, "align": PP_ALIGN.CENTER,
           "spacing": 0.96, "space_after": 0}], space_after=0)


def panel(slide, x, y, w, h, header, items, accent=CYAN, fill=SOFT,
          body=11.5, hsize=15, body_color=SLATE, line_spacing=1.0,
          space_after=6, top_line=None, header_y=0.16, body_top=0.62,
          radius=0.05):
    rrect(slide, x, y, w, h, fill=fill, radius=radius)
    if top_line is not None:
        line(slide, x + 0.04, y, x + w - 0.04, y, top_line, 2.2)
    if header:
        text(slide, x + 0.30, y + header_y, w - 0.55, 0.4,
             [{"text": header, "size": hsize, "color": accent, "bold": True,
               "font": TITLE_FONT, "space_after": 0}], space_after=0)
    tb = slide.shapes.add_textbox(Inches(x + 0.30), Inches(y + body_top),
                                  Inches(w - 0.56), Inches(h - body_top - 0.12))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    for i, it in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.line_spacing = line_spacing
        p.space_after = Pt(space_after)
        rb = p.add_run()
        rb.text = "\u2022  "
        rb.font.size = Pt(body)
        rb.font.bold = True
        rb.font.color.rgb = accent
        rb.font.name = BODY_FONT
        rt = p.add_run()
        rt.text = it
        rt.font.size = Pt(body)
        rt.font.color.rgb = body_color
        rt.font.name = BODY_FONT
    return tb
