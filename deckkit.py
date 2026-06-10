"""
deckkit.py — Reusable design system for the Netlink E-Commerce CX deck.

Provides:
  * A modern corporate colour palette and type scale.
  * Low-level shape helpers (cards, text, chevrons, KPI stats, pills).
  * A hand-built vector icon library (no external fonts / images required),
    so the deck renders identically on any machine that opens it.
"""

from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.text import MSO_AUTO_SIZE
from pptx.oxml.ns import qn

# --------------------------------------------------------------------------- #
#  Palette
# --------------------------------------------------------------------------- #
NAVY    = RGBColor(0x0B, 0x1F, 0x3A)   # deep background / titles
INK     = RGBColor(0x10, 0x29, 0x4A)   # heading text
INDIGO  = RGBColor(0x1B, 0x3A, 0x6B)
BLUE    = RGBColor(0x2E, 0x6B, 0xE6)   # primary brand blue
TEAL    = RGBColor(0x07, 0xB6, 0xC9)   # accent
CYAN    = RGBColor(0x1F, 0xC8, 0xDE)
CORAL   = RGBColor(0xFF, 0x6B, 0x4A)   # warm accent
AMBER   = RGBColor(0xF5, 0xA6, 0x23)
GREEN   = RGBColor(0x16, 0xB3, 0x6A)
PURPLE  = RGBColor(0x7C, 0x5C, 0xFC)
PINK    = RGBColor(0xE8, 0x4D, 0x8A)

LIGHT   = RGBColor(0xF4, 0xF7, 0xFB)   # page background
CARD    = RGBColor(0xFF, 0xFF, 0xFF)
SOFT    = RGBColor(0xEE, 0xF3, 0xFA)   # soft tint card
LINE    = RGBColor(0xE1, 0xE8, 0xF2)
GRAY    = RGBColor(0x5A, 0x6B, 0x82)   # body text
MUTED   = RGBColor(0x8A, 0x99, 0xAD)
WHITE   = RGBColor(0xFF, 0xFF, 0xFF)
DARKTXT = RGBColor(0x1B, 0x2A, 0x3F)

TITLE_FONT = "Segoe UI Semibold"
HEAD_FONT  = "Segoe UI"
BODY_FONT  = "Segoe UI"

EMU_IN = 914400

# --------------------------------------------------------------------------- #
#  Low-level helpers
# --------------------------------------------------------------------------- #
def _noshadow(shape):
    try:
        shape.shadow.inherit = False
    except Exception:
        pass


def set_bg(slide, color):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def shp(slide, mso, x, y, w, h, fill=None, line=None, lw=1.0,
        adj=None, shadow=False):
    """Add an autoshape; coordinates in inches (floats)."""
    s = slide.shapes.add_shape(mso, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill is None:
        s.fill.background()
    else:
        s.fill.solid()
        s.fill.fore_color.rgb = fill
    if line is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = line
        s.line.width = Pt(lw)
    if adj is not None:
        try:
            for i, v in enumerate(adj):
                s.adjustments[i] = v
        except Exception:
            pass
    if not shadow:
        _noshadow(s)
    s.text_frame.paragraphs[0].text = ""
    return s


def oval(slide, x, y, d, fill, line=None, lw=1.0):
    return shp(slide, MSO_SHAPE.OVAL, x, y, d, d, fill=fill, line=line, lw=lw)


def rect(slide, x, y, w, h, fill, line=None, lw=1.0):
    return shp(slide, MSO_SHAPE.RECTANGLE, x, y, w, h, fill=fill, line=line, lw=lw)


def rrect(slide, x, y, w, h, fill, line=None, lw=1.0, radius=0.12):
    return shp(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h,
               fill=fill, line=line, lw=lw, adj=[radius])


def line(slide, x1, y1, x2, y2, color, w=1.0, dash=None):
    c = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,
                                   Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    c.line.color.rgb = color
    c.line.width = Pt(w)
    if dash:
        ln = c.line._get_or_add_ln()
        d = ln.makeelement(qn('a:prstDash'), {'val': dash})
        ln.append(d)
    _noshadow(c)
    return c


def card(slide, x, y, w, h, fill=CARD, line_c=LINE, lw=1.0, radius=0.07, bar=None,
         bar_w=0.06):
    """Rounded card with optional coloured left accent bar."""
    c = rrect(slide, x, y, w, h, fill=fill, line=line_c, lw=lw, radius=radius)
    if bar is not None:
        rrect(slide, x, y, bar_w, h, fill=bar, radius=0.5)
    return c


def _set_para(p, text, size, color, bold, font, align, italic=False,
              spacing=None, space_after=None, space_before=None):
    p.text = text
    if align is not None:
        p.alignment = align
    if spacing is not None:
        p.line_spacing = spacing
    if space_after is not None:
        p.space_after = Pt(space_after)
    if space_before is not None:
        p.space_before = Pt(space_before)
    r = p.runs[0] if p.runs else p.add_run()
    r.text = text
    f = r.font
    f.size = Pt(size)
    f.bold = bold
    f.italic = italic
    f.name = font
    f.color.rgb = color
    return p


def text(slide, x, y, w, h, lines, size=14, color=GRAY, bold=False,
         align=PP_ALIGN.LEFT, font=BODY_FONT, anchor=MSO_ANCHOR.TOP,
         spacing=1.0, space_after=4, wrap=True):
    """
    lines: str OR list of (str | dict). dict keys: text,size,color,bold,font,
           align,italic,spacing,space_after,space_before,bullet,bullet_color.
    """
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = wrap
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = anchor
    for m in (tf.margin_left, ):
        pass
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    if isinstance(lines, str):
        lines = [lines]
    # Expand any embedded newlines into separate paragraphs.
    expanded = []
    for ln in lines:
        if isinstance(ln, dict):
            parts = str(ln.get("text", "")).split("\n")
            for k, part in enumerate(parts):
                d = dict(ln)
                d["text"] = part
                expanded.append(d)
        else:
            for part in str(ln).split("\n"):
                expanded.append(part)
    for i, ln in enumerate(expanded):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        if isinstance(ln, dict):
            _set_para(
                p, ln.get("text", ""), ln.get("size", size),
                ln.get("color", color), ln.get("bold", bold),
                ln.get("font", font), ln.get("align", align),
                ln.get("italic", False), ln.get("spacing", spacing),
                ln.get("space_after", space_after), ln.get("space_before", None),
            )
        else:
            _set_para(p, ln, size, color, bold, font, align,
                      spacing=spacing, space_after=space_after)
    return tb


def page_header(slide, eyebrow, title, idx, total=10, accent=TEAL,
                title_color=INK, sub=None, left=0.62, top=0.42, width=11.3):
    """Standard slide header: accent tick, eyebrow, title, page tag."""
    # accent tick
    rrect(slide, left, top + 0.02, 0.07, 0.62, fill=accent, radius=0.5)
    text(slide, left + 0.22, top - 0.04, width, 0.3,
         eyebrow.upper(), size=11, color=accent, bold=True, font=BODY_FONT,
         space_after=0)
    text(slide, left + 0.22, top + 0.22, width, 0.6,
         title, size=27, color=title_color, bold=True, font=TITLE_FONT,
         space_after=0)
    if sub:
        text(slide, left + 0.22, top + 0.74, width, 0.35, sub,
             size=13, color=GRAY, font=BODY_FONT, space_after=0)
    # page tag
    text(slide, 11.7, top + 0.04, 1.0, 0.3,
         [{"text": f"{idx:02d}", "size": 22, "color": accent, "bold": True,
           "align": PP_ALIGN.RIGHT},
          {"text": f"/ {total}", "size": 10, "color": MUTED,
           "align": PP_ALIGN.RIGHT, "space_after": 0}],
         space_after=0)


def footer(slide, accent=TEAL):
    line(slide, 0.62, 7.06, 12.71, 7.06, LINE, 0.75)
    text(slide, 0.62, 7.1, 8.0, 0.3,
         "NETLINK  ·  Customer Experience Solutions for E-Commerce",
         size=8.5, color=MUTED, font=BODY_FONT, space_after=0)
    text(slide, 9.0, 7.1, 3.71, 0.3,
         "Confidential — prepared for client leadership",
         size=8.5, color=MUTED, align=PP_ALIGN.RIGHT, font=BODY_FONT,
         space_after=0)


def chevron(slide, x, y, w, h, fill, text_str=None, t_color=WHITE, t_size=12,
            first=False):
    mso = MSO_SHAPE.PENTAGON if first else MSO_SHAPE.CHEVRON
    s = shp(slide, mso, x, y, w, h, fill=fill, adj=[0.5])
    if text_str:
        tf = s.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        _set_para(p, text_str, t_size, t_color, True, BODY_FONT, PP_ALIGN.CENTER)
    return s


def kpi_card(slide, x, y, w, h, value, label, accent=TEAL, icon=None,
             value_size=34):
    card(slide, x, y, w, h, fill=CARD, line_c=LINE, radius=0.10)
    rrect(slide, x, y, w, 0.10, fill=accent, radius=0.0)
    ty = y + 0.30
    if icon:
        badge(slide, x + 0.26, y + 0.28, 0.62, accent, icon)
        ty = y + 0.28
        text(slide, x + 1.02, ty, w - 1.2, 0.6,
             [{"text": value, "size": value_size, "color": INK, "bold": True,
               "font": TITLE_FONT, "space_after": 0}], space_after=0)
        text(slide, x + 1.02, ty + 0.62, w - 1.2, 0.6, label,
             size=11.5, color=GRAY, font=BODY_FONT, spacing=1.0, space_after=0)
    else:
        text(slide, x, ty, w, 0.7,
             [{"text": value, "size": value_size, "color": INK, "bold": True,
               "font": TITLE_FONT, "align": PP_ALIGN.CENTER, "space_after": 0}],
             space_after=0)
        text(slide, x + 0.15, ty + 0.66, w - 0.3, 0.6, label,
             size=11.5, color=GRAY, align=PP_ALIGN.CENTER, font=BODY_FONT,
             spacing=1.0, space_after=0)


def badge(slide, x, y, d, color, icon_name, ring=False, glyph=WHITE):
    """Circular icon badge of diameter d (inches), drawn at top-left x,y."""
    if ring:
        oval(slide, x - 0.05, y - 0.05, d + 0.10, _tint(color, 0.85))
    oval(slide, x, y, d, color)
    draw_icon(slide, icon_name, x, y, d, glyph)


def _tint(color, amt):
    """Lighten an RGBColor toward white by amt (0..1)."""
    r, g, b = color[0], color[1], color[2]
    r = int(r + (255 - r) * amt)
    g = int(g + (255 - g) * amt)
    b = int(b + (255 - b) * amt)
    return RGBColor(r, g, b)


# --------------------------------------------------------------------------- #
#  Vector icon library
#  Each icon draws white (or `c`) primitives centred inside a square box
#  (bx, by, bs) representing the badge bounds.
# --------------------------------------------------------------------------- #
def draw_icon(slide, name, bx, by, bs, c=WHITE):
    fn = _ICONS.get(name, _ic_dot)
    # inner drawing box ~ 52% of badge, centred
    s = bs * 0.50
    ix = bx + (bs - s) / 2
    iy = by + (bs - s) / 2
    fn(slide, ix, iy, s, c)


def _r(slide, x, y, w, h, c, rad=0.25):
    return shp(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h, fill=c, adj=[rad])


def _sq(slide, x, y, w, h, c):
    return shp(slide, MSO_SHAPE.RECTANGLE, x, y, w, h, fill=c)


def _o(slide, x, y, d, c):
    return shp(slide, MSO_SHAPE.OVAL, x, y, d, d, fill=c)


def _ov(slide, x, y, w, h, c):
    return shp(slide, MSO_SHAPE.OVAL, x, y, w, h, fill=c)


def _tri(slide, x, y, w, h, c, rot=0):
    s = shp(slide, MSO_SHAPE.ISOSCELES_TRIANGLE, x, y, w, h, fill=c)
    if rot:
        s.rotation = rot
    return s


def _ln(slide, x1, y1, x2, y2, c, w=1.6):
    return line(slide, x1, y1, x2, y2, c, w)


# --- individual icons --------------------------------------------------------
def _ic_dot(slide, x, y, s, c):
    _o(slide, x + s*0.3, y + s*0.3, s*0.4, c)


def _ic_clock(slide, x, y, s, c):
    shp(slide, MSO_SHAPE.OVAL, x, y, s, s, fill=None, line=c, lw=2.0)
    _ln(slide, x + s*0.5, y + s*0.5, x + s*0.5, y + s*0.22, c, 2.0)
    _ln(slide, x + s*0.5, y + s*0.5, x + s*0.72, y + s*0.58, c, 2.0)


def _ic_users(slide, x, y, s, c):
    _o(slide, x + s*0.10, y + s*0.05, s*0.34, c)
    _r(slide, x + s*0.02, y + s*0.45, s*0.50, s*0.45, c, 0.45)
    _o(slide, x + s*0.55, y + s*0.12, s*0.30, c)
    _r(slide, x + s*0.50, y + s*0.48, s*0.46, s*0.42, c, 0.45)


def _ic_pin(slide, x, y, s, c):
    t = _tri(slide, x + s*0.2, y + s*0.45, s*0.6, s*0.6, c, rot=180)
    _o(slide, x + s*0.2, y + s*0.02, s*0.6, c)
    # hole
    _o(slide, x + s*0.37, y + s*0.19, s*0.26, WHITE)


def _ic_headset(slide, x, y, s, c):
    shp(slide, MSO_SHAPE.BLOCK_ARC, x, y, s, s, fill=c, adj=[180.0/360, 0.0, 0.22])
    _r(slide, x - s*0.02, y + s*0.42, s*0.20, s*0.40, c, 0.4)
    _r(slide, x + s*0.82, y + s*0.42, s*0.20, s*0.40, c, 0.4)
    _r(slide, x + s*0.40, y + s*0.78, s*0.45, s*0.14, c, 0.5)  # mic boom
    _o(slide, x + s*0.78, y + s*0.74, s*0.20, c)


def _ic_phone(slide, x, y, s, c):
    s2 = shp(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x + s*0.18, y, s*0.64, s, fill=c, adj=[0.22])
    _r(slide, x + s*0.30, y + s*0.12, s*0.40, s*0.66, WHITE, 0.05)
    _o(slide, x + s*0.44, y + s*0.82, s*0.12, c)


def _ic_chat(slide, x, y, s, c):
    shp(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, s, s*0.74, fill=c, adj=[0.35])
    _tri(slide, x + s*0.12, y + s*0.55, s*0.28, s*0.32, c, rot=200)
    for i in range(3):
        _o(slide, x + s*0.24 + i*s*0.20, y + s*0.30, s*0.10, WHITE)


def _ic_mail(slide, x, y, s, c):
    shp(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y + s*0.12, s, s*0.72, fill=c, adj=[0.12])
    _tri(slide, x + s*0.12, y + s*0.16, s*0.76, s*0.46, WHITE, rot=180)
    _tri(slide, x + s*0.18, y + s*0.18, s*0.64, s*0.40, c, rot=180)


def _ic_whatsapp(slide, x, y, s, c):
    shp(slide, MSO_SHAPE.OVAL, x, y, s, s, fill=c)
    _tri(slide, x + s*0.02, y + s*0.64, s*0.30, s*0.34, c, rot=215)
    h = _r(slide, x + s*0.42, y + s*0.28, s*0.17, s*0.46, WHITE, 0.5)
    h.rotation = 40
    _o(slide, x + s*0.30, y + s*0.30, s*0.12, WHITE)
    _o(slide, x + s*0.56, y + s*0.56, s*0.12, WHITE)


def _ic_social(slide, x, y, s, c):
    _o(slide, x + s*0.55, y, s*0.30, c)
    _o(slide, x + s*0.55, y + s*0.55, s*0.30, c)
    _o(slide, x, y + s*0.30, s*0.30, c)
    _ln(slide, x + s*0.15, y + s*0.45, x + s*0.62, y + s*0.18, c, 2.0)
    _ln(slide, x + s*0.15, y + s*0.50, x + s*0.62, y + s*0.66, c, 2.0)


def _ic_sms(slide, x, y, s, c):
    shp(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y + s*0.05, s, s*0.66, fill=c, adj=[0.30])
    _tri(slide, x + s*0.55, y + s*0.55, s*0.26, s*0.34, c, rot=180)
    for i in range(3):
        _o(slide, x + s*0.20 + i*s*0.22, y + s*0.30, s*0.09, WHITE)


def _ic_gear(slide, x, y, s, c):
    shp(slide, MSO_SHAPE.GEAR_6, x, y, s, s, fill=c)
    _o(slide, x + s*0.34, y + s*0.34, s*0.32, WHITE)


def _ic_store(slide, x, y, s, c):
    _r(slide, x + s*0.05, y + s*0.40, s*0.90, s*0.52, c, 0.05)
    # awning
    for i in range(4):
        _tri(slide, x + s*0.02 + i*s*0.24, y + s*0.10, s*0.26, s*0.30, c, rot=180)
    _sq(slide, x + s*0.38, y + s*0.55, s*0.24, s*0.37, WHITE)


def _ic_globe(slide, x, y, s, c):
    shp(slide, MSO_SHAPE.OVAL, x, y, s, s, fill=None, line=c, lw=2.0)
    shp(slide, MSO_SHAPE.OVAL, x + s*0.30, y, s*0.40, s, fill=None, line=c, lw=1.6)
    _ln(slide, x, y + s*0.5, x + s, y + s*0.5, c, 1.6)
    _ln(slide, x + s*0.08, y + s*0.24, x + s*0.92, y + s*0.24, c, 1.2)
    _ln(slide, x + s*0.08, y + s*0.76, x + s*0.92, y + s*0.76, c, 1.2)


def _ic_ai(slide, x, y, s, c):
    # chip leads
    for off in (0.30, 0.70):
        _ln(slide, x + s*off, y, x + s*off, y + s*0.18, c, 1.8)
        _ln(slide, x + s*off, y + s*0.82, x + s*off, y + s, c, 1.8)
        _ln(slide, x, y + s*off, x + s*0.18, y + s*off, c, 1.8)
        _ln(slide, x + s*0.82, y + s*off, x + s, y + s*off, c, 1.8)
    _r(slide, x + s*0.18, y + s*0.18, s*0.64, s*0.64, c, 0.20)
    _o(slide, x + s*0.34, y + s*0.34, s*0.32, WHITE)
    _o(slide, x + s*0.43, y + s*0.43, s*0.14, c)


def _ic_analytics(slide, x, y, s, c):
    heights = [0.35, 0.6, 0.45, 0.8]
    for i, hh in enumerate(heights):
        _r(slide, x + i*s*0.25 + s*0.02, y + s*(1-hh), s*0.16, s*hh, c, 0.25)


def _ic_chart(slide, x, y, s, c):
    _ln(slide, x + s*0.05, y + s*0.05, x + s*0.05, y + s*0.95, c, 2.0)
    _ln(slide, x + s*0.05, y + s*0.95, x + s*0.95, y + s*0.95, c, 2.0)
    _ln(slide, x + s*0.12, y + s*0.7, x + s*0.4, y + s*0.45, c, 2.0)
    _ln(slide, x + s*0.4, y + s*0.45, x + s*0.66, y + s*0.6, c, 2.0)
    _ln(slide, x + s*0.66, y + s*0.6, x + s*0.95, y + s*0.2, c, 2.0)


def _ic_dashboard(slide, x, y, s, c):
    shp(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, s, s, fill=None, line=c, lw=2.0, adj=[0.12])
    _r(slide, x + s*0.14, y + s*0.16, s*0.32, s*0.30, c, 0.2)
    _r(slide, x + s*0.54, y + s*0.16, s*0.32, s*0.18, c, 0.2)
    _r(slide, x + s*0.54, y + s*0.40, s*0.32, s*0.10, c, 0.3)
    _r(slide, x + s*0.14, y + s*0.56, s*0.72, s*0.12, c, 0.3)
    _r(slide, x + s*0.14, y + s*0.74, s*0.50, s*0.12, c, 0.3)


def _ic_shield(slide, x, y, s, c):
    shp(slide, MSO_SHAPE.PENTAGON, x + s*0.1, y, s*0.8, s*0.55, fill=c)
    _tri(slide, x + s*0.1, y + s*0.30, s*0.8, s*0.7, c, rot=180)
    # check
    _ln(slide, x + s*0.32, y + s*0.45, x + s*0.45, y + s*0.58, WHITE, 2.2)
    _ln(slide, x + s*0.45, y + s*0.58, x + s*0.70, y + s*0.30, WHITE, 2.2)


def _ic_check(slide, x, y, s, c):
    _ln(slide, x + s*0.14, y + s*0.52, x + s*0.40, y + s*0.78, c, 2.6)
    _ln(slide, x + s*0.40, y + s*0.78, x + s*0.92, y + s*0.22, c, 2.6)


def _ic_cart(slide, x, y, s, c):
    _ln(slide, x, y + s*0.08, x + s*0.18, y + s*0.08, c, 2.0)
    _ln(slide, x + s*0.18, y + s*0.08, x + s*0.30, y + s*0.62, c, 2.0)
    shp(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x + s*0.22, y + s*0.20, s*0.72, s*0.42, fill=c, adj=[0.15])
    _o(slide, x + s*0.34, y + s*0.74, s*0.18, c)
    _o(slide, x + s*0.66, y + s*0.74, s*0.18, c)


def _ic_truck(slide, x, y, s, c):
    _r(slide, x, y + s*0.30, s*0.58, s*0.40, c, 0.10)
    _tri(slide, x + s*0.55, y + s*0.36, s*0.40, s*0.40, c, rot=90)
    _r(slide, x + s*0.56, y + s*0.42, s*0.34, s*0.28, c, 0.10)
    _o(slide, x + s*0.10, y + s*0.66, s*0.20, c)
    _o(slide, x + s*0.62, y + s*0.66, s*0.20, c)


def _ic_return(slide, x, y, s, c):
    shp(slide, MSO_SHAPE.BLOCK_ARC, x, y, s, s, fill=c, adj=[200.0/360, 90.0/360, 0.22])
    _tri(slide, x + s*0.02, y + s*0.30, s*0.34, s*0.34, c, rot=300)


def _ic_refund(slide, x, y, s, c):
    p = slide.shapes.add_textbox(Inches(x), Inches(y - s*0.04), Inches(s), Inches(s))
    tf = p.text_frame; tf.word_wrap=False; tf.margin_top=0; tf.margin_bottom=0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    par=tf.paragraphs[0]; par.alignment=PP_ALIGN.CENTER
    run=par.add_run(); run.text="$"; run.font.bold=True
    run.font.size=Pt(max(8, s*72*0.7)); run.font.color.rgb=WHITE; run.font.name=BODY_FONT


def _ic_heart(slide, x, y, s, c):
    shp(slide, MSO_SHAPE.HEART, x, y, s, s, fill=c)


def _ic_search(slide, x, y, s, c):
    shp(slide, MSO_SHAPE.OVAL, x, y, s*0.66, s*0.66, fill=None, line=c, lw=2.2)
    _ln(slide, x + s*0.55, y + s*0.55, x + s*0.92, y + s*0.92, c, 2.6)


def _ic_box(slide, x, y, s, c):
    _r(slide, x + s*0.06, y + s*0.18, s*0.88, s*0.74, c, 0.05)
    _ln(slide, x + s*0.5, y + s*0.18, x + s*0.5, y + s*0.92, WHITE, 1.6)
    _ln(slide, x + s*0.06, y + s*0.40, x + s*0.94, y + s*0.40, WHITE, 1.6)


def _ic_card(slide, x, y, s, c):
    _r(slide, x, y + s*0.18, s, s*0.62, c, 0.16)
    _sq(slide, x, y + s*0.34, s, s*0.12, WHITE)
    _r(slide, x + s*0.12, y + s*0.60, s*0.30, s*0.10, WHITE, 0.5)


def _ic_megaphone(slide, x, y, s, c):
    _tri(slide, x + s*0.05, y + s*0.18, s*0.7, s*0.64, c, rot=270)
    _r(slide, x + s*0.6, y + s*0.34, s*0.34, s*0.30, c, 0.2)
    _ln(slide, x + s*0.16, y + s*0.66, x + s*0.30, y + s*0.92, c, 2.2)


def _ic_star(slide, x, y, s, c):
    shp(slide, MSO_SHAPE.STAR_5_POINT, x, y, s, s, fill=c)


def _ic_smiley(slide, x, y, s, c):
    shp(slide, MSO_SHAPE.OVAL, x, y, s, s, fill=None, line=c, lw=2.0)
    _o(slide, x + s*0.30, y + s*0.32, s*0.10, c)
    _o(slide, x + s*0.60, y + s*0.32, s*0.10, c)
    shp(slide, MSO_SHAPE.BLOCK_ARC, x + s*0.20, y + s*0.18, s*0.6, s*0.6, fill=c, adj=[20.0/360, 160.0/360, 0.16])


def _ic_rocket(slide, x, y, s, c):
    _tri(slide, x + s*0.30, y, s*0.40, s*0.60, c)
    _r(slide, x + s*0.34, y + s*0.30, s*0.32, s*0.46, c, 0.3)
    _o(slide, x + s*0.40, y + s*0.34, s*0.20, WHITE)
    _tri(slide, x + s*0.14, y + s*0.55, s*0.22, s*0.28, c, rot=210)
    _tri(slide, x + s*0.64, y + s*0.55, s*0.22, s*0.28, c, rot=150)
    _tri(slide, x + s*0.40, y + s*0.74, s*0.20, s*0.26, c)


def _ic_target(slide, x, y, s, c):
    shp(slide, MSO_SHAPE.OVAL, x, y, s, s, fill=None, line=c, lw=2.2)
    shp(slide, MSO_SHAPE.OVAL, x + s*0.22, y + s*0.22, s*0.56, s*0.56, fill=None, line=c, lw=2.0)
    _o(slide, x + s*0.40, y + s*0.40, s*0.20, c)


def _ic_uparrow(slide, x, y, s, c):
    shp(slide, MSO_SHAPE.UP_ARROW, x + s*0.2, y, s*0.6, s, fill=c)


def _ic_route(slide, x, y, s, c):
    _o(slide, x, y, s*0.26, c)
    _o(slide, x + s*0.74, y + s*0.74, s*0.26, c)
    _o(slide, x + s*0.74, y, s*0.26, c)
    _ln(slide, x + s*0.13, y + s*0.13, x + s*0.13, y + s*0.6, c, 2.0)
    _ln(slide, x + s*0.13, y + s*0.6, x + s*0.6, y + s*0.6, c, 2.0)
    _ln(slide, x + s*0.6, y + s*0.6, x + s*0.85, y + s*0.26, c, 2.0)
    _ln(slide, x + s*0.13, y + s*0.13, x + s*0.74, y + s*0.13, c, 2.0)


def _ic_doc(slide, x, y, s, c):
    _r(slide, x + s*0.12, y, s*0.76, s, c, 0.06)
    for i in range(4):
        _ln(slide, x + s*0.26, y + s*0.22 + i*s*0.16, x + s*0.74, y + s*0.22 + i*s*0.16, WHITE, 1.6)


def _ic_soundwave(slide, x, y, s, c):
    hs = [0.3, 0.6, 0.9, 0.5, 0.75, 0.4]
    for i, hh in enumerate(hs):
        _r(slide, x + i*s*0.17 + s*0.02, y + s*(1-hh)/2, s*0.09, s*hh, c, 0.5)


def _ic_calendar(slide, x, y, s, c):
    shp(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y + s*0.08, s, s*0.84, fill=None, line=c, lw=2.0, adj=[0.10])
    _r(slide, x, y + s*0.08, s, s*0.22, c, 0.15)
    _ln(slide, x + s*0.25, y, x + s*0.25, y + s*0.18, c, 2.0)
    _ln(slide, x + s*0.75, y, x + s*0.75, y + s*0.18, c, 2.0)
    for r in range(2):
        for col in range(3):
            _o(slide, x + s*0.20 + col*s*0.24, y + s*0.42 + r*s*0.22, s*0.08, c)


def _ic_beaker(slide, x, y, s, c):
    _ln(slide, x + s*0.32, y, x + s*0.32, y + s*0.36, c, 2.0)
    _ln(slide, x + s*0.68, y, x + s*0.68, y + s*0.36, c, 2.0)
    _tri(slide, x + s*0.12, y + s*0.30, s*0.76, s*0.66, c, rot=180)
    _o(slide, x + s*0.42, y + s*0.66, s*0.12, WHITE)
    _o(slide, x + s*0.56, y + s*0.78, s*0.08, WHITE)


def _ic_handshake(slide, x, y, s, c):
    _r(slide, x, y + s*0.36, s*0.30, s*0.30, c, 0.2)
    _r(slide, x + s*0.70, y + s*0.36, s*0.30, s*0.30, c, 0.2)
    _r(slide, x + s*0.26, y + s*0.42, s*0.50, s*0.22, c, 0.4)
    _o(slide, x + s*0.40, y + s*0.36, s*0.22, c)


def _ic_lightning(slide, x, y, s, c):
    shp(slide, MSO_SHAPE.LIGHTNING_BOLT, x + s*0.2, y, s*0.6, s, fill=c)


def _ic_lifecycle(slide, x, y, s, c):
    shp(slide, MSO_SHAPE.BLOCK_ARC, x, y, s, s, fill=c, adj=[300.0/360, 230.0/360, 0.18])
    _tri(slide, x + s*0.55, y - s*0.04, s*0.34, s*0.30, c, rot=120)


def _ic_layers(slide, x, y, s, c):
    _tri(slide, x, y, s, s*0.4, c); 
    shp(slide, MSO_SHAPE.DIAMOND, x + s*0.1, y, s*0.8, s*0.4, fill=c)
    shp(slide, MSO_SHAPE.DIAMOND, x + s*0.1, y + s*0.28, s*0.8, s*0.4, fill=c)
    shp(slide, MSO_SHAPE.DIAMOND, x + s*0.1, y + s*0.56, s*0.8, s*0.4, fill=c)


def _ic_scale(slide, x, y, s, c):
    _ln(slide, x + s*0.5, y + s*0.06, x + s*0.5, y + s*0.9, c, 2.0)
    _ln(slide, x + s*0.12, y + s*0.2, x + s*0.88, y + s*0.2, c, 2.0)
    _tri(slide, x + s*0.02, y + s*0.2, s*0.34, s*0.30, c, rot=180)
    _tri(slide, x + s*0.64, y + s*0.2, s*0.34, s*0.30, c, rot=180)
    _r(slide, x + s*0.35, y + s*0.86, s*0.30, s*0.10, c, 0.3)


_ICONS = {
    "clock": _ic_clock, "users": _ic_users, "pin": _ic_pin, "headset": _ic_headset,
    "phone": _ic_phone, "chat": _ic_chat, "mail": _ic_mail, "whatsapp": _ic_whatsapp,
    "social": _ic_social, "sms": _ic_sms, "gear": _ic_gear, "store": _ic_store,
    "globe": _ic_globe, "ai": _ic_ai, "analytics": _ic_analytics, "chart": _ic_chart,
    "dashboard": _ic_dashboard, "shield": _ic_shield, "check": _ic_check,
    "cart": _ic_cart, "truck": _ic_truck, "return": _ic_return, "refund": _ic_refund,
    "heart": _ic_heart, "search": _ic_search, "box": _ic_box, "card": _ic_card,
    "megaphone": _ic_megaphone, "star": _ic_star, "smiley": _ic_smiley,
    "rocket": _ic_rocket, "target": _ic_target, "uparrow": _ic_uparrow,
    "route": _ic_route, "doc": _ic_doc, "soundwave": _ic_soundwave,
    "calendar": _ic_calendar, "beaker": _ic_beaker, "handshake": _ic_handshake,
    "lightning": _ic_lightning, "lifecycle": _ic_lifecycle, "layers": _ic_layers,
    "scale": _ic_scale,
}
