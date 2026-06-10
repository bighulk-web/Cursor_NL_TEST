"""
build_deck.py — Generates the Netlink E-Commerce CX executive sales deck.

Run:  python build_deck.py
Out:  Netlink_Ecommerce_CX_Executive_Deck.pptx
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

from deckkit import (
    NAVY, INK, INDIGO, BLUE, TEAL, CYAN, CORAL, AMBER, GREEN, PURPLE, PINK,
    LIGHT, CARD, SOFT, LINE, GRAY, MUTED, WHITE, DARKTXT,
    TITLE_FONT, HEAD_FONT, BODY_FONT,
    set_bg, shp, oval, rect, rrect, line, card, text, page_header, footer,
    chevron, kpi_card, badge, draw_icon, _tint,
)

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]


def new_slide(bg=LIGHT):
    s = prs.slides.add_slide(BLANK)
    set_bg(s, bg)
    return s


def notes(slide, txt):
    slide.notes_slide.notes_text_frame.text = txt.strip()


def deco_corner(slide, color=TEAL):
    """Subtle brand decoration: faint circles top-right."""
    oval(slide, 11.6, -1.3, 3.0, _tint(color, 0.90))
    oval(slide, 12.5, 0.2, 1.6, _tint(color, 0.82))


def section_label(slide, x, y, w, txt, color):
    text(slide, x, y, w, 0.3, txt.upper(), size=12, color=color, bold=True,
         font=BODY_FONT, space_after=0)


# =========================================================================== #
# SLIDE 1 — Why Netlink for E-Commerce CX
# =========================================================================== #
def slide1():
    s = new_slide(LIGHT)
    deco_corner(s, TEAL)
    page_header(
        s, "Why Netlink", "Why Netlink for E-Commerce CX", 1, accent=TEAL,
        sub="A scalable customer experience partner built to support growing e-commerce businesses.",
    )

    # KPI band -------------------------------------------------------------
    kx, ky, kw, kh, gap = 0.62, 1.78, 2.86, 1.30, 0.20
    kpis = [
        ("15+", "Years of BPO &\ncustomer service experience", BLUE, "clock"),
        ("3,500+", "Customer experience\nprofessionals", TEAL, "users"),
        ("24×7", "Always-on support\noperations", CORAL, "headset"),
        ("Multi", "Location delivery —\nonsite · offshore · hybrid", PURPLE, "pin"),
    ]
    for i, (v, lab, col, ic) in enumerate(kpis):
        kpi_card(s, kx + i*(kw+gap), ky, kw, kh, v, lab, accent=col, icon=ic,
                 value_size=30)

    # Capability strip -----------------------------------------------------
    cy = 3.46
    section_label(s, 0.62, cy, 8, "End-to-end CX capability across every channel", INK)
    caps = [
        ("Voice", "phone", BLUE), ("Live Chat", "chat", TEAL),
        ("Email", "mail", INDIGO), ("Social", "social", PINK),
        ("Back-Office", "doc", AMBER), ("AI Analytics", "ai", PURPLE),
    ]
    cw, cgap = 1.92, 0.13
    cx0 = 0.62
    cyy = cy + 0.40
    for i, (lab, ic, col) in enumerate(caps):
        x = cx0 + i*(cw+cgap)
        card(s, x, cyy, cw, 1.06, fill=CARD, line_c=LINE, radius=0.12)
        badge(s, x + cw/2 - 0.32, cyy + 0.16, 0.64, col, ic)
        text(s, x, cyy + 0.82, cw, 0.3, lab, size=11.5, color=INK, bold=True,
             align=PP_ALIGN.CENTER, font=BODY_FONT, space_after=0)

    # Delivery model + key message ----------------------------------------
    my = 4.96
    # left: delivery models
    card(s, 0.62, my, 6.05, 1.62, fill=WHITE, line_c=LINE, radius=0.08)
    text(s, 0.86, my + 0.18, 5.6, 0.3, "FLEXIBLE DELIVERY MODELS", size=11,
         color=TEAL, bold=True, space_after=0)
    models = [("Onsite", "store", BLUE), ("Offshore", "globe", TEAL),
              ("Hybrid", "gear", PURPLE)]
    mw = 1.86
    for i, (lab, ic, col) in enumerate(models):
        x = 0.86 + i*(mw + 0.04)
        badge(s, x + 0.10, my + 0.62, 0.56, col, ic)
        text(s, x + 0.78, my + 0.66, mw - 0.7, 0.6,
             [{"text": lab, "size": 14, "color": INK, "bold": True, "space_after": 0}],
             space_after=0)
        text(s, x + 0.78, my + 0.96, mw - 0.7, 0.4,
             "Tailored to scale", size=9.5, color=MUTED, space_after=0)

    # right: key message
    box = rrect(s, 6.86, my, 5.85, 1.62, fill=INK, radius=0.07)
    rrect(s, 6.86, my, 0.10, 1.62, fill=TEAL, radius=0.0)
    text(s, 7.18, my + 0.22, 5.3, 0.3, "KEY MESSAGE", size=10.5, color=CYAN,
         bold=True, space_after=0)
    text(s, 7.18, my + 0.52, 5.35, 1.0,
         "\u201CA scalable customer experience partner built to support growing e-commerce businesses.\u201D",
         size=16, color=WHITE, bold=True, font=TITLE_FONT, spacing=1.04,
         space_after=0)

    footer(s, TEAL)
    notes(s, """
Opening slide — set the frame: Netlink is not just a vendor, but a strategic CX partner for e-commerce growth.

Talking points:
• We bring 15+ years of BPO and customer-service experience and a 3,500+ strong team, so you are partnering with proven scale, not a start-up experiment.
• We run 24x7 operations across multiple delivery locations, which matters for e-commerce where customers shop and need help around the clock.
• We cover the full channel mix your shoppers already use — voice, live chat, email, social and back-office — all unified, plus AI-enabled reporting and analytics.
• Our onsite / offshore / hybrid models let us flex cost and proximity to your needs.

Land the key message: a scalable CX partner built specifically to support growing e-commerce businesses. Everything that follows shows how.
""")


# =========================================================================== #
# SLIDE 2 — E-Commerce Customer Journey Support
# =========================================================================== #
def slide2():
    s = new_slide(LIGHT)
    page_header(
        s, "Customer Lifecycle", "E-Commerce Customer Journey Support", 2,
        accent=BLUE,
        sub="Netlink supports every moment of the shopper journey — from first question to lifelong loyalty.",
    )

    stages = [
        ("Customer\nInquiry", "search", BLUE, "24×7 first response across every channel"),
        ("Product\nQuestions", "box", TEAL, "Guided selling, specs & availability"),
        ("Order\nPlacement", "cart", INDIGO, "Assisted checkout & order capture"),
        ("Payment\nSupport", "card", PURPLE, "Failed-payment recovery & fraud checks"),
        ("Order\nTracking", "route", AMBER, "Proactive updates, WISMO deflection"),
        ("Delivery\nSupport", "truck", CORAL, "Carrier coordination & rescheduling"),
        ("Returns &\nExchanges", "return", GREEN, "Easy returns & reverse pickup"),
        ("Refund\nProcessing", "refund", PINK, "Refund validation & status updates"),
        ("Loyalty &\nRetention", "heart", BLUE, "Win-back, NPS follow-up & loyalty"),
    ]

    # Two snaking rows: 5 on top, 4 on bottom
    top = stages[:5]
    bot = stages[5:]
    cw, ch, gap = 2.28, 1.78, 0.10
    x0 = 0.62
    yt = 1.70
    yb = 4.30

    def stage_card(x, y, item, idx):
        title, ic, col, cap = item
        card(s, x, y, cw, ch, fill=CARD, line_c=LINE, radius=0.10)
        rrect(s, x, y, cw, 0.09, fill=col, radius=0.0)
        # step number chip
        oval(s, x + cw - 0.46, y + 0.16, 0.34, _tint(col, 0.84))
        text(s, x + cw - 0.46, y + 0.205, 0.34, 0.3, str(idx), size=11,
             color=col, bold=True, align=PP_ALIGN.CENTER, space_after=0)
        badge(s, x + 0.20, y + 0.22, 0.62, col, ic)
        text(s, x + 0.20, y + 0.92, cw - 0.4, 0.5,
             [{"text": title.replace("\n", " "), "size": 13.5, "color": INK,
               "bold": True, "space_after": 0, "spacing": 0.98}], space_after=0)
        text(s, x + 0.20, y + 1.30, cw - 0.36, 0.5, cap, size=9.8, color=GRAY,
             spacing=0.98, space_after=0)

    for i, item in enumerate(top):
        x = x0 + i*(cw+gap)
        stage_card(x, yt, item, i+1)
        if i < 4:
            ax = x + cw + gap/2
            shp(s, MSO_SHAPE.CHEVRON, ax - 0.16, yt + ch/2 - 0.16, 0.30, 0.32,
                fill=_tint(BLUE, 0.55), adj=[0.5])
    # connector down from stage 5 to stage 6 region
    for i, item in enumerate(bot):
        x = x0 + i*(cw+gap)
        stage_card(x, yb, item, i+6)
        if i < 3:
            ax = x + cw + gap/2
            shp(s, MSO_SHAPE.CHEVRON, ax - 0.16, yb + ch/2 - 0.16, 0.30, 0.32,
                fill=_tint(GREEN, 0.55), adj=[0.5])

    # Summary callout in the empty space to the right of the bottom row
    last_right = x0 + 3*(cw+gap) + cw  # right edge of bottom-row's last card
    cx = last_right + 0.30
    cwid = 12.71 - cx
    rrect(s, cx, yb, cwid, ch, fill=INK, radius=0.10)
    rrect(s, cx, yb, cwid, 0.09, fill=TEAL, radius=0.0)
    badge(s, cx + cwid/2 - 0.31, yb + 0.22, 0.62, TEAL, "lifecycle")
    text(s, cx + 0.12, yb + 0.92, cwid - 0.24, 0.5,
         [{"text": "One Partner.", "size": 14, "color": WHITE, "bold": True,
           "align": PP_ALIGN.CENTER, "font": TITLE_FONT, "space_after": 0}],
         space_after=0)
    text(s, cx + 0.12, yb + 1.20, cwid - 0.24, 0.5,
         "Every stage of the journey", size=10, color=_tint(INDIGO, 0.6),
         align=PP_ALIGN.CENTER, spacing=0.98, space_after=0)
    footer(s, BLUE)
    notes(s, """
This is the heart of the pitch: we map our capabilities directly onto YOUR customer's journey, so leadership sees we understand e-commerce, not generic call-center work.

Walk left-to-right, top row then bottom row:
1. Inquiry — instant, 24x7 first response on the channel the shopper chose.
2. Product questions — trained product experts do guided selling, lifting conversion.
3. Order placement — assisted checkout reduces drop-off at the critical moment.
4. Payment support — we recover failed payments and screen fraud, protecting revenue.
5. Order tracking — proactive status updates cut "Where Is My Order" contacts.
6. Delivery support — carrier coordination, address fixes, rescheduling.
7. Returns & exchanges — frictionless returns build trust and repeat purchase.
8. Refund processing — fast validation and clear status reduce escalations.
9. Loyalty & retention — win-back, NPS-driven follow-up, loyalty enrolment.

Key message: one partner owns the entire lifecycle, so the experience is consistent and every stage is an opportunity to protect or grow revenue.
""")


# =========================================================================== #
# SLIDE 3 — Omnichannel Customer Support
# =========================================================================== #
def slide3():
    s = new_slide(LIGHT)
    page_header(
        s, "Omnichannel", "Omnichannel Customer Support", 3, accent=TEAL,
        sub="Meet shoppers on the channel they prefer — with one unified, connected conversation.",
    )

    channels = [
        ("Voice", "phone", BLUE, "Inbound & outbound calls"),
        ("Live Chat", "chat", TEAL, "Real-time website chat"),
        ("Email", "mail", INDIGO, "Managed ticket queues"),
        ("WhatsApp", "whatsapp", GREEN, "Conversational messaging"),
        ("Social Media", "social", PINK, "Comments, DMs & reviews"),
        ("SMS", "sms", AMBER, "Alerts & two-way texting"),
        ("Self-Service", "gear", PURPLE, "Bots, FAQ & deflection"),
        ("Marketplace", "store", CORAL, "Amazon / marketplace queues"),
    ]
    cols, rows = 4, 2
    cw, ch, gx, gy = 2.92, 1.52, 0.13, 0.18
    x0, y0 = 0.62, 1.72
    for i, (lab, ic, col, sub) in enumerate(channels):
        r, c = divmod(i, cols)
        x = x0 + c*(cw+gx)
        y = y0 + r*(ch+gy)
        card(s, x, y, cw, ch, fill=CARD, line_c=LINE, radius=0.10, bar=col,
             bar_w=0.09)
        badge(s, x + 0.26, y + 0.26, 0.66, col, ic)
        text(s, x + 1.06, y + 0.30, cw - 1.2, 0.4,
             [{"text": lab, "size": 14.5, "color": INK, "bold": True, "space_after": 0}],
             space_after=0)
        text(s, x + 1.06, y + 0.72, cw - 1.16, 0.6, sub, size=10.5, color=GRAY,
             spacing=0.98, space_after=0)

    # highlight bar
    hy = 4.98
    rrect(s, 0.62, hy, 12.09, 1.42, fill=INK, radius=0.06)
    text(s, 0.88, hy + 0.16, 6, 0.3, "BUILT FOR RESOLUTION", size=11,
         color=CYAN, bold=True, space_after=0)
    highs = [
        ("24×7", "Availability", "clock", CYAN),
        ("Multilingual", "Support", "globe", TEAL),
        ("Skill-Based", "Routing", "route", AMBER),
        ("First Contact", "Resolution focus", "check", GREEN),
    ]
    hw = 2.95
    for i, (v, lab, ic, col) in enumerate(highs):
        x = 0.96 + i*hw
        badge(s, x, hy + 0.56, 0.62, col, ic)
        text(s, x + 0.76, hy + 0.55, hw - 0.85, 0.4,
             [{"text": v, "size": 15, "color": WHITE, "bold": True, "space_after": 0}],
             space_after=0)
        text(s, x + 0.76, hy + 0.88, hw - 0.85, 0.4, lab, size=10.5,
             color=_tint(INDIGO, 0.55), space_after=0)
        if i < 3:
            line(s, x + hw - 0.30, hy + 0.32, x + hw - 0.30, hy + 1.12,
                 _tint(INK, 0.30), 0.75)

    footer(s, TEAL)
    notes(s, """
Today's shoppers move fluidly between channels and expect continuity. We support all eight major channels and connect them so context follows the customer.

Talking points:
• Voice, live chat, email, WhatsApp, social, SMS, self-service and marketplace queues — covered under one roof and one quality standard.
• Self-service and bots deflect the simple, repetitive contacts so live agents focus on high-value interactions, which controls cost.
• Marketplace support (e.g. Amazon and other platforms) is included — important if you sell beyond your own storefront.

Then anchor on the four operating principles in the dark bar:
• 24x7 availability, multilingual support, skill-based routing to the right agent, and a relentless First Contact Resolution focus — because FCR is the metric that drives both CSAT and cost-to-serve.
""")


# =========================================================================== #
# SLIDE 4 — Revenue Growth & Customer Retention
# =========================================================================== #
def slide4():
    s = new_slide(LIGHT)
    page_header(
        s, "Revenue & Retention", "Revenue Growth & Customer Retention", 4,
        accent=CORAL,
        sub="Turn the contact center from a cost line into a measurable revenue and retention engine.",
    )

    caps = [
        ("Cart Abandonment Recovery", "cart", BLUE),
        ("Upselling & Cross-Selling", "uparrow", TEAL),
        ("Customer Win-Back Campaigns", "return", PURPLE),
        ("Loyalty Program Support", "heart", PINK),
        ("Customer Surveys", "doc", AMBER),
        ("NPS & CSAT Programs", "smiley", GREEN),
        ("Proactive Outbound Engagement", "megaphone", CORAL),
    ]
    # left column list (7 items) in 2 columns
    x0, y0 = 0.62, 1.74
    cw, ch, gx, gy = 4.18, 0.84, 0.16, 0.14
    for i, (lab, ic, col) in enumerate(caps):
        r, c = divmod(i, 2)
        if i == 6:
            r, c = 3, 0
        x = x0 + c*(cw+gx)
        y = y0 + r*(ch+gy)
        w = cw if i != 6 else (cw*2 + gx)
        card(s, x, y, w, ch, fill=CARD, line_c=LINE, radius=0.12, bar=col, bar_w=0.08)
        badge(s, x + 0.20, y + 0.13, 0.58, col, ic)
        text(s, x + 0.92, y + 0.0, w - 1.05, ch,
             [{"text": lab, "size": 13.5, "color": INK, "bold": True, "space_after": 0}],
             anchor=MSO_ANCHOR.MIDDLE, space_after=0)

    # right impact panel
    px = 9.34
    rrect(s, px, 1.74, 3.37, 4.66, fill=INK, radius=0.06)
    rrect(s, px, 1.74, 3.37, 0.10, fill=CORAL, radius=0.0)
    text(s, px + 0.28, 1.98, 2.9, 0.3, "BUSINESS IMPACT", size=11.5,
         color=CORAL, bold=True, space_after=0)
    impacts = [
        ("Higher", "conversion rates", "target", CYAN),
        ("Higher", "customer retention", "heart", GREEN),
        ("Increased", "customer lifetime value", "uparrow", AMBER),
    ]
    iy = 2.46
    for i, (big, lab, ic, col) in enumerate(impacts):
        y = iy + i*1.28
        badge(s, px + 0.30, y, 0.72, col, ic)
        text(s, px + 1.18, y - 0.02, 2.1, 0.4,
             [{"text": big, "size": 18, "color": WHITE, "bold": True,
               "font": TITLE_FONT, "space_after": 0}], space_after=0)
        text(s, px + 1.18, y + 0.36, 2.1, 0.5, lab, size=12,
             color=_tint(INDIGO, 0.6), spacing=0.98, space_after=0)
        if i < 2:
            line(s, px + 0.30, y + 1.02, px + 3.07, y + 1.02, _tint(INK, 0.25), 0.75)

    footer(s, CORAL)
    notes(s, """
This slide reframes support as a profit center. E-commerce leaders care about conversion, retention and lifetime value — so we tie every capability to those numbers.

Talking points (left side):
• Cart abandonment recovery — proactive outreach recovers otherwise-lost orders.
• Upsell and cross-sell during service interactions raises average order value.
• Win-back campaigns re-activate lapsed customers at far lower cost than acquisition.
• Loyalty program support drives enrolment and repeat purchase.
• Surveys plus structured NPS & CSAT programs give you the voice of the customer.
• Proactive outbound engagement keeps you ahead of issues and demand spikes.

Right side — the outcomes that matter to the boardroom:
• Higher conversion, higher retention, and increased customer lifetime value.

Bottom line: the same team that resolves issues also actively grows revenue.
""")


# =========================================================================== #
# SLIDE 5 — Back Office + AI Powered Operations
# =========================================================================== #
def slide5():
    s = new_slide(LIGHT)
    page_header(
        s, "Operations & Intelligence", "Back Office + AI-Powered Operations", 5,
        accent=PURPLE,
        sub="Operational efficiency supported by actionable, real-time business intelligence.",
    )

    # Left panel: Back office
    lx, ly, lw, lh = 0.62, 1.74, 5.95, 3.55
    card(s, lx, ly, lw, lh, fill=CARD, line_c=LINE, radius=0.06)
    rrect(s, lx, ly, lw, 0.62, fill=INDIGO, radius=0.06)
    rect(s, lx, ly + 0.40, lw, 0.22, fill=INDIGO)
    badge(s, lx + 0.24, ly + 0.12, 0.40, _tint(INDIGO, 0.18), "doc", glyph=WHITE)
    text(s, lx + 0.78, ly + 0.15, lw - 1, 0.4, "BACK OFFICE SERVICES", size=14,
         color=WHITE, bold=True, space_after=0)
    bo = [
        ("Order Processing", "cart", BLUE),
        ("Returns Management", "return", GREEN),
        ("Refund Validation", "refund", PINK),
        ("Account Management", "users", TEAL),
        ("Documentation Support", "doc", AMBER),
    ]
    for i, (lab, ic, col) in enumerate(bo):
        y = ly + 0.86 + i*0.525
        badge(s, lx + 0.30, y, 0.42, col, ic)
        text(s, lx + 0.92, y + 0.02, lw - 1.2, 0.4,
             [{"text": lab, "size": 13, "color": INK, "bold": True, "space_after": 0}],
             anchor=MSO_ANCHOR.MIDDLE, space_after=0)

    # Right panel: Technology / AI
    rx, ry, rw, rh = 6.78, 1.74, 5.93, 3.55
    card(s, rx, ry, rw, rh, fill=CARD, line_c=LINE, radius=0.06)
    rrect(s, rx, ry, rw, 0.62, fill=PURPLE, radius=0.06)
    rect(s, rx, ry + 0.40, rw, 0.22, fill=PURPLE)
    badge(s, rx + 0.24, ry + 0.12, 0.40, _tint(PURPLE, 0.18), "ai", glyph=WHITE)
    text(s, rx + 0.78, ry + 0.15, rw - 1, 0.4, "TECHNOLOGY & AI", size=14,
         color=WHITE, bold=True, space_after=0)
    tech = [
        ("Lumenore Analytics", "analytics", PURPLE),
        ("AI Dashboards", "dashboard", BLUE),
        ("Speech Analytics", "soundwave", TEAL),
        ("Sentiment Analysis", "smiley", PINK),
        ("Workflow Automation", "gear", AMBER),
        ("Real-Time Reporting", "chart", GREEN),
    ]
    tw = (rw - 0.6) / 2
    for i, (lab, ic, col) in enumerate(tech):
        r, c = divmod(i, 2)
        x = rx + 0.30 + c*tw
        y = ry + 0.92 + r*0.85
        badge(s, x, y, 0.50, col, ic)
        text(s, x + 0.64, y - 0.02, tw - 0.7, 0.6,
             [{"text": lab, "size": 12, "color": INK, "bold": True, "space_after": 0,
               "spacing": 0.96}], anchor=MSO_ANCHOR.MIDDLE, space_after=0)

    # bottom key message banner
    by = 5.52
    rrect(s, 0.62, by, 12.09, 0.92, fill=INK, radius=0.10)
    rrect(s, 0.62, by, 0.10, 0.92, fill=PURPLE, radius=0.0)
    badge(s, 0.92, by + 0.18, 0.56, PURPLE, "ai")
    text(s, 1.66, by + 0.16, 11, 0.7,
         [{"text": "\u201COperational efficiency supported by actionable business intelligence.\u201D",
           "size": 15.5, "color": WHITE, "bold": True, "font": TITLE_FONT,
           "space_after": 0}], anchor=MSO_ANCHOR.MIDDLE, space_after=0)

    footer(s, PURPLE)
    notes(s, """
Two messages here: we handle the unglamorous back-office work that keeps orders flowing, and we run it on a modern analytics and AI stack.

Back office (left):
• Order processing, returns management, refund validation, account management and documentation support — the operational backbone behind a smooth customer experience.

Technology & AI (right):
• Lumenore, our analytics platform, gives leadership self-serve dashboards and insight.
• AI dashboards and real-time reporting mean decisions are made on live data, not week-old spreadsheets.
• Speech analytics and sentiment analysis surface why customers are contacting you and how they feel — fuelling root-cause fixes.
• Workflow automation removes manual handoffs, cutting handling time and error rates.

Key message to land: efficiency AND intelligence together — we don't just process volume, we turn every interaction into actionable insight.
""")


# =========================================================================== #
# SLIDE 6 — Quality, Compliance & Scalability
# =========================================================================== #
def slide6():
    s = new_slide(LIGHT)
    page_header(
        s, "Trust & Scale", "Quality, Compliance & Scalability", 6, accent=GREEN,
        sub="Consistent quality, enterprise-grade security, and the ability to scale on demand.",
    )

    cols = [
        ("QUALITY ASSURANCE", "check", GREEN,
         ["Structured QA framework", "Call audits", "Training audits",
          "Continuous coaching", "Performance dashboards"]),
        ("SECURITY & COMPLIANCE", "shield", BLUE,
         ["ISO-aligned standards", "Data security controls", "Access management",
          "Business continuity planning", "Privacy-first handling"]),
        ("SCALABILITY", "rocket", CORAL,
         ["Peak sale events", "Festival seasons", "Flash sales",
          "Rapid team ramp-up", "Elastic capacity on demand"]),
    ]
    cw, gap = 3.92, 0.16
    x0, y0, ch = 0.62, 1.78, 4.50
    for i, (title, ic, col, items) in enumerate(cols):
        x = x0 + i*(cw+gap)
        card(s, x, y0, cw, ch, fill=CARD, line_c=LINE, radius=0.06)
        rrect(s, x, y0, cw, 1.02, fill=col, radius=0.06)
        rect(s, x, y0 + 0.6, cw, 0.42, fill=col)
        badge(s, x + 0.30, y0 + 0.22, 0.60, _tint(col, 0.22), ic, glyph=WHITE)
        text(s, x + 1.04, y0 + 0.30, cw - 1.2, 0.6,
             [{"text": title, "size": 13.5, "color": WHITE, "bold": True,
               "spacing": 0.96, "space_after": 0}], anchor=MSO_ANCHOR.MIDDLE,
             space_after=0)
        for j, it in enumerate(items):
            y = y0 + 1.28 + j*0.62
            oval(s, x + 0.34, y + 0.04, 0.24, _tint(col, 0.80))
            draw_icon(s, "check", x + 0.34, y + 0.04, 0.24, col)
            text(s, x + 0.74, y, cw - 0.95, 0.5,
                 [{"text": it, "size": 12.5, "color": DARKTXT, "space_after": 0}],
                 anchor=MSO_ANCHOR.MIDDLE, space_after=0)

    footer(s, GREEN)
    notes(s, """
This slide de-risks the decision. Leaders need confidence that quality holds, data is safe, and we can handle their biggest days.

Quality assurance:
• A structured QA framework with call and training audits, continuous coaching, and performance dashboards keeps every interaction on-brand and improving.

Security & compliance:
• ISO-aligned standards, data security controls, strict access management and business continuity planning protect customer data and ensure operations keep running.

Scalability — the e-commerce clincher:
• Peak sale events, festival seasons and flash sales create huge, spiky volume. We ramp teams rapidly and flex elastic capacity so wait times stay low exactly when revenue is highest, then scale back down so you don't pay for idle capacity.

Net: quality you can trust, security you can audit, and scale you can count on during your biggest moments.
""")


# =========================================================================== #
# SLIDE 7 — Delivery Model & Governance
# =========================================================================== #
def slide7():
    s = new_slide(LIGHT)
    page_header(
        s, "Operating Model", "Delivery Model & Governance", 7, accent=INDIGO,
        sub="A clear operating model with built-in governance and full transparency for your team.",
    )

    # Left: vertical pipeline
    steps = [
        ("Customer", "users", BLUE),
        ("Omnichannel Support Team", "headset", TEAL),
        ("QA Team", "check", GREEN),
        ("Back Office Team", "doc", AMBER),
        ("Analytics & Reporting", "analytics", PURPLE),
        ("Client Governance Dashboard", "dashboard", CORAL),
    ]
    px, pw = 0.90, 5.7
    y = 1.74
    sh = 0.70
    vgap = 0.158
    for i, (lab, ic, col) in enumerate(steps):
        is_last = (i == len(steps) - 1)
        fill = INK if is_last else CARD
        tcol = WHITE if is_last else INK
        card(s, px, y, pw, sh, fill=fill, line_c=(col if is_last else LINE),
             radius=0.12, bar=col, bar_w=0.10)
        badge(s, px + 0.22, y + 0.10, 0.50, col, ic)
        text(s, px + 0.92, y, pw - 1.1, sh,
             [{"text": lab, "size": 14.5, "color": tcol, "bold": True, "space_after": 0}],
             anchor=MSO_ANCHOR.MIDDLE, space_after=0)
        if not is_last:
            shp(s, MSO_SHAPE.DOWN_ARROW, px + 0.40, y + sh + 0.005, 0.30, vgap + 0.02,
                fill=_tint(INDIGO, 0.5))
        y += sh + vgap

    # Right: governance highlights
    gx, gw = 7.05, 5.66
    text(s, gx, 1.70, gw, 0.3, "GOVERNANCE & PARTNERSHIP CADENCE", size=12,
         color=INDIGO, bold=True, space_after=0)
    gov = [
        ("Dedicated Account Management", "Single point of ownership & accountability", "handshake", BLUE),
        ("Weekly Reviews", "Operational performance & quick course-correction", "calendar", TEAL),
        ("Monthly Business Reviews", "Strategic outcomes, trends & roadmap", "chart", PURPLE),
        ("Real-Time KPI Reporting", "Live dashboards — full transparency, no surprises", "dashboard", CORAL),
    ]
    gy = 2.12
    gh = 1.02
    for i, (t, d, ic, col) in enumerate(gov):
        yy = gy + i*(gh + 0.14)
        card(s, gx, yy, gw, gh, fill=CARD, line_c=LINE, radius=0.08, bar=col, bar_w=0.09)
        badge(s, gx + 0.26, yy + 0.24, 0.56, col, ic)
        text(s, gx + 1.04, yy + 0.18, gw - 1.25, 0.4,
             [{"text": t, "size": 14, "color": INK, "bold": True, "space_after": 0}],
             space_after=0)
        text(s, gx + 1.04, yy + 0.55, gw - 1.25, 0.4, d, size=11, color=GRAY,
             space_after=0)

    footer(s, INDIGO)
    notes(s, """
Show exactly how the engagement runs day to day, so leadership sees a managed, transparent operation — not a black box.

The operating model (left, top to bottom):
• The customer reaches our omnichannel support team, every interaction is checked by QA, the back-office team completes any fulfilment tasks, analytics & reporting turn it all into insight, and everything rolls up into a client governance dashboard you can see live.

Governance cadence (right):
• A dedicated account manager owns the relationship and is accountable for results.
• Weekly reviews keep operations tight and let us course-correct fast.
• Monthly business reviews focus on strategic outcomes, trends and the roadmap.
• Real-time KPI reporting means you always know how we're performing — full transparency, no surprises.

Message: you get a partner with clear ownership and visibility at every level.
""")


# =========================================================================== #
# SLIDE 8 — Why Partner With Netlink
# =========================================================================== #
def slide8():
    s = new_slide(NAVY)
    # decorative
    oval(s, 11.4, -1.6, 3.4, _tint(NAVY, 0.10))
    oval(s, -1.1, 5.4, 3.2, _tint(NAVY, 0.08))
    rrect(s, 0.62, 0.46, 0.07, 0.62, fill=TEAL, radius=0.5)
    text(s, 0.84, 0.42, 10, 0.3, "THE PARTNERSHIP", size=11, color=CYAN,
         bold=True, space_after=0)
    text(s, 0.84, 0.68, 11.5, 0.6, "Why Partner With Netlink", size=27,
         color=WHITE, bold=True, font=TITLE_FONT, space_after=0)
    text(s, 11.7, 0.50, 1.0, 0.3,
         [{"text": "08", "size": 22, "color": CYAN, "bold": True, "align": PP_ALIGN.RIGHT},
          {"text": "/ 10", "size": 10, "color": MUTED, "align": PP_ALIGN.RIGHT,
           "space_after": 0}], space_after=0)

    reasons = [
        ("Proven Contact Center Expertise", "headset", BLUE),
        ("End-to-End Lifecycle Management", "lifecycle", TEAL),
        ("Omnichannel Engagement", "chat", PURPLE),
        ("AI-Powered Insights", "ai", AMBER),
        ("Flexible Scaling Capability", "rocket", CORAL),
        ("Strong Quality & Compliance", "shield", GREEN),
    ]
    cw, ch, gx, gy = 3.92, 1.16, 0.16, 0.18
    x0, y0 = 0.62, 1.58
    for i, (lab, ic, col) in enumerate(reasons):
        r, c = divmod(i, 3)
        x = x0 + c*(cw+gx)
        y = y0 + r*(ch+gy)
        card(s, x, y, cw, ch, fill=_tint(NAVY, 0.07), line_c=_tint(NAVY, 0.18),
             radius=0.10)
        badge(s, x + 0.24, y + 0.30, 0.58, col, ic)
        text(s, x + 0.98, y, cw - 1.15, ch,
             [{"text": lab, "size": 13.5, "color": WHITE, "bold": True,
               "spacing": 0.98, "space_after": 0}], anchor=MSO_ANCHOR.MIDDLE,
             space_after=0)

    # closing statement
    cy = 4.40
    rrect(s, 0.62, cy, 12.09, 0.96, fill=TEAL, radius=0.10)
    text(s, 0.62, cy, 12.09, 0.96,
         [{"text": "\u201CHelping e-commerce brands deliver exceptional customer experiences while reducing operational complexity and cost.\u201D",
           "size": 16, "color": WHITE, "bold": True, "font": TITLE_FONT,
           "align": PP_ALIGN.CENTER, "spacing": 1.0, "space_after": 0}],
         anchor=MSO_ANCHOR.MIDDLE, space_after=0)

    # roadmap chevrons
    text(s, 0.62, 5.62, 10, 0.3, "YOUR PATH TO GO-LIVE", size=11.5, color=CYAN,
         bold=True, space_after=0)
    steps = [("Discovery\nWorkshop", "search", BLUE),
             ("Pilot\nProgram", "beaker", TEAL),
             ("Solution\nDesign", "gear", PURPLE),
             ("Go-Live", "rocket", CORAL)]
    sw, sgap = 3.0, 0.06
    sx, syy, shh = 0.62, 5.98, 1.0
    for i, (lab, ic, col) in enumerate(steps):
        x = sx + i*(sw+sgap)
        first = (i == 0)
        c = chevron(s, x, syy, sw + 0.5, shh, fill=col, first=first)
        # icon + label inside
        badge(s, x + (0.55 if first else 0.78), syy + 0.24, 0.52, _tint(col, 0.18), ic)
        text(s, x + (1.18 if first else 1.40), syy, sw - 1.0, shh,
             [{"text": lab.replace("\n", " "), "size": 13.5, "color": WHITE,
               "bold": True, "spacing": 0.95, "space_after": 0}],
             anchor=MSO_ANCHOR.MIDDLE, space_after=0)

    text(s, 0.62, 7.12, 12, 0.3,
         "NETLINK  ·  Customer Experience Solutions for E-Commerce      |      Let's design your CX roadmap together.",
         size=9, color=_tint(NAVY, 0.55), space_after=0)
    notes(s, """
Close strong and make the next step obvious.

Recap the six reasons to choose Netlink (the cards):
• Proven contact-center expertise; end-to-end lifecycle management; true omnichannel engagement; AI-powered insights; flexible scaling for your peaks; and a strong quality & compliance framework.

Deliver the closing statement with conviction:
• "Helping e-commerce brands deliver exceptional customer experiences while reducing operational complexity and cost." That is the dual promise — better experience AND lower cost/complexity.

Then drive to action with the engagement path:
• Discovery Workshop to understand your journey and pain points.
• Pilot Program to prove value on a defined scope, with agreed KPIs.
• Solution Design to finalise the operating model, channels and staffing.
• Go-Live with governance and reporting from day one.

Ask for the discovery workshop as the immediate next step — low commitment, high insight.
""")


def bullet_list(slide, x, y, w, items, color, size=10.5, gap=0.345,
                dot=0.085, txt_color=DARKTXT, spacing=0.96):
    """Render a vertical list with small coloured dots."""
    for i, it in enumerate(items):
        yy = y + i*gap
        oval(slide, x, yy + 0.055, dot, color)
        text(slide, x + dot + 0.14, yy - 0.03, w - dot - 0.18, gap,
             [{"text": it, "size": size, "color": txt_color, "spacing": spacing,
               "space_after": 0}], space_after=0)


def value_check(slide, x, y, w, label, color=GREEN, size=11.5, txt=WHITE):
    oval(slide, x, y + 0.02, 0.26, color)
    draw_icon(slide, "check", x, y + 0.02, 0.26, WHITE)
    text(slide, x + 0.40, y - 0.04, w - 0.45, 0.4,
         [{"text": label, "size": size, "color": txt, "bold": True,
           "spacing": 0.96, "space_after": 0}], anchor=MSO_ANCHOR.MIDDLE,
         space_after=0)


# =========================================================================== #
# SLIDE 9 — Talent Acquisition & Workforce Readiness
# =========================================================================== #
def slide9():
    s = new_slide(LIGHT)
    page_header(
        s, "Talent Acquisition & Workforce Readiness",
        "Building High-Performance Customer Experience Teams", 9, accent=TEAL,
        sub="The right people, hired fast and continuously developed — the foundation of great CX.",
    )

    pillars = [
        ("Scalable Recruitment Engine", "megaphone", BLUE, [
            "Dedicated in-house recruitment teams with proven ramp-up",
            "University & campus hiring, referrals, job portals & drives",
            "Rapid scaling for seasonal peaks & growth phases",
        ]),
        ("Rigorous Selection Process", "search", PURPLE, [
            "Communication & customer-service aptitude assessments",
            "Technical & process competency evaluation",
            "Operational & behavioral interviews",
            "Background verification & compliance checks",
        ]),
        ("Customer-Centric Workforce", "headset", CORAL, [
            "Trained for voice, chat, email, social & back-office",
            "Multilingual support capabilities",
            "Empathy, problem-solving & CX excellence focus",
        ]),
        ("Continuous Learning Culture", "beaker", GREEN, [
            "Structured onboarding & certification programs",
            "Regular refresher training & coaching",
            "Ongoing performance monitoring & skill enhancement",
        ]),
    ]
    cw, ch, gx, gy = 5.97, 1.93, 0.15, 0.14
    x0, y0 = 0.62, 1.62
    for i, (title, ic, col, items) in enumerate(pillars):
        r, c = divmod(i, 2)
        x = x0 + c*(cw+gx)
        y = y0 + r*(ch+gy)
        card(s, x, y, cw, ch, fill=CARD, line_c=LINE, radius=0.06)
        rrect(s, x, y, cw, 0.62, fill=col, radius=0.06)
        rect(s, x, y + 0.40, cw, 0.22, fill=col)
        badge(s, x + 0.24, y + 0.12, 0.40, _tint(col, 0.20), ic, glyph=WHITE)
        text(s, x + 0.78, y + 0.15, cw - 1.0, 0.4,
             [{"text": title, "size": 13.5, "color": WHITE, "bold": True,
               "space_after": 0}], anchor=MSO_ANCHOR.MIDDLE, space_after=0)
        bullet_list(s, x + 0.30, y + 0.80, cw - 0.55, items, col, size=10.3,
                    gap=0.275 if len(items) == 4 else 0.33)

    # Business value ribbon
    by = 5.78
    rrect(s, 0.62, by, 12.09, 0.92, fill=INK, radius=0.08)
    rrect(s, 0.62, by, 0.10, 0.92, fill=TEAL, radius=0.0)
    text(s, 0.92, by + 0.10, 2.2, 0.7,
         [{"text": "BUSINESS", "size": 11, "color": CYAN, "bold": True,
           "space_after": 0},
          {"text": "VALUE", "size": 11, "color": CYAN, "bold": True,
           "space_after": 0}], anchor=MSO_ANCHOR.MIDDLE, space_after=0)
    vals = ["Faster ramp-up of support teams", "Consistent service quality",
            "Reduced attrition risk", "Improved CSAT & brand representation"]
    vw = 2.42
    for i, v in enumerate(vals):
        value_check(s, 2.86 + i*vw, by + 0.30, vw, v, color=GREEN, size=10.5,
                    txt=WHITE)

    footer(s, TEAL)
    notes(s, """
Great CX starts with great people. This slide shows that Netlink can hire the right talent at scale, select rigorously, and keep developing the team.

Four pillars:
• Scalable recruitment engine — dedicated in-house recruiters plus multiple sourcing channels (university partnerships, campus hiring, referrals, job portals, drives) let us ramp quickly for seasonal peaks and growth.
• Rigorous selection — aptitude, technical/process competency, behavioral interviews, and background/compliance checks ensure quality and trust from day one.
• Customer-centric workforce — agents are cross-trained across voice, chat, email, social and back-office, offer multilingual support, and are selected for empathy and problem-solving.
• Continuous learning — structured onboarding and certification, refresher coaching, and ongoing performance monitoring keep skills sharp.

Tie it to business value: faster ramp-up, consistent quality, lower attrition risk, and better customer satisfaction and brand representation. In short — a workforce engineered for e-commerce CX.
""")


# =========================================================================== #
# SLIDE 10 — Transition & Go-Live Methodology
# =========================================================================== #
def slide10():
    s = new_slide(LIGHT)
    page_header(
        s, "Transition & Go-Live Methodology",
        "Proven Transition Framework for Seamless Service Launch", 10,
        accent=BLUE,
        sub="A structured, low-risk path from kick-off to steady-state operations in ~6 weeks.",
    )

    phases = [
        ("Discovery &\nSolution Design", "WEEK 1", "search", BLUE, [
            "Business requirement workshops",
            "Process mapping & knowledge transfer",
            "KPI & SLA alignment",
            "Technology & integration assessment",
        ]),
        ("Recruitment\n& Training", "WEEKS 2-3", "users", TEAL, [
            "Team hiring & onboarding",
            "Product, process & platform training",
            "Knowledge assessments & certifications",
            "Mock transactions & simulations",
        ]),
        ("Pilot &\nNesting", "WEEK 4", "beaker", PURPLE, [
            "Controlled pilot launch",
            "Close supervision & coaching",
            "QA monitoring & calibration",
            "Process refinement & optimization",
        ]),
        ("Go-Live &\nHypercare", "WEEKS 5-6", "rocket", CORAL, [
            "Full production deployment",
            "Daily operational governance",
            "Real-time reporting & analytics",
            "Continuous improvement initiatives",
        ]),
    ]
    cw, gx, x0 = 2.92, 0.13, 0.62
    ytop = 1.66
    chh = 3.18
    # timeline spine
    spine_y = ytop + 0.30
    line(s, x0 + 0.3, spine_y, x0 + 4*cw + 3*gx - 0.3, spine_y, _tint(BLUE, 0.55), 2.0)
    for i, (title, wk, ic, col, items) in enumerate(phases):
        x = x0 + i*(cw+gx)
        # phase number node on spine
        oval(s, x + cw/2 - 0.22, spine_y - 0.22, 0.44, col)
        text(s, x + cw/2 - 0.22, spine_y - 0.205, 0.44, 0.4, f"P{i+1}",
             size=13, color=WHITE, bold=True, align=PP_ALIGN.CENTER, space_after=0)
        cy = spine_y + 0.40
        card(s, x, cy, cw, chh, fill=CARD, line_c=LINE, radius=0.07)
        rrect(s, x, cy, cw, 0.86, fill=col, radius=0.07)
        rect(s, x, cy + 0.5, cw, 0.36, fill=col)
        badge(s, x + 0.22, cy + 0.16, 0.52, _tint(col, 0.20), ic, glyph=WHITE)
        text(s, x + 0.84, cy + 0.10, cw - 0.95, 0.7,
             [{"text": wk, "size": 9, "color": _tint(col, 0.7), "bold": True,
               "space_after": 0},
              {"text": title, "size": 12.5, "color": WHITE, "bold": True,
               "spacing": 0.92, "space_after": 0}], space_after=0)
        bullet_list(s, x + 0.24, cy + 1.04, cw - 0.42, items, col, size=9.6,
                    gap=0.40, dot=0.08)
        if i < 3:
            shp(s, MSO_SHAPE.CHEVRON, x + cw + gx/2 - 0.12, spine_y - 0.13,
                0.26, 0.28, fill=_tint(BLUE, 0.45), adj=[0.5])

    # bottom band: risk mitigation + business value
    bb = 5.42
    bh = 1.46
    # left: risk mitigation
    lw = 7.05
    card(s, 0.62, bb, lw, bh, fill=WHITE, line_c=LINE, radius=0.06)
    rrect(s, 0.62, bb, 0.09, bh, fill=AMBER, radius=0.0)
    badge(s, 0.86, bb + 0.16, 0.42, AMBER, "shield")
    text(s, 1.42, bb + 0.19, lw - 1.0, 0.3, "RISK MITIGATION MEASURES",
         size=11.5, color=INK, bold=True, space_after=0)
    risks = ["Dedicated transition manager",
             "Business continuity & disaster recovery readiness",
             "Workforce backup planning",
             "Governance reviews & stakeholder checkpoints"]
    for i, rk in enumerate(risks):
        r, c = divmod(i, 2)
        rx = 0.96 + c*3.45
        ry = bb + 0.66 + r*0.38
        oval(s, rx, ry + 0.04, 0.16, AMBER)
        text(s, rx + 0.28, ry - 0.02, 3.15, 0.35,
             [{"text": rk, "size": 10, "color": DARKTXT, "spacing": 0.94,
               "space_after": 0}], anchor=MSO_ANCHOR.MIDDLE, space_after=0)

    # right: business value
    rx0 = 7.86
    rw = 4.85
    rrect(s, rx0, bb, rw, bh, fill=INK, radius=0.06)
    rrect(s, rx0, bb, 0.09, bh, fill=GREEN, radius=0.0)
    text(s, rx0 + 0.30, bb + 0.16, rw - 0.5, 0.3, "BUSINESS VALUE", size=11.5,
         color=GREEN, bold=True, space_after=0)
    vals = ["Faster time-to-value", "Minimal operational disruption",
            "Controlled risk during transition", "Accelerated path to SLA achievement"]
    for i, v in enumerate(vals):
        r, c = divmod(i, 2)
        vx = rx0 + 0.30 + c*2.30
        vy = bb + 0.62 + r*0.40
        oval(s, vx, vy + 0.02, 0.20, GREEN)
        draw_icon(s, "check", vx, vy + 0.02, 0.20, WHITE)
        text(s, vx + 0.30, vy - 0.04, 2.05, 0.35,
             [{"text": v, "size": 9.5, "color": WHITE, "spacing": 0.92,
               "space_after": 0}], anchor=MSO_ANCHOR.MIDDLE, space_after=0)

    footer(s, BLUE)
    notes(s, """
Close any "how risky is switching providers?" concern. We run a proven, phased transition that gets you to value fast while controlling risk.

Walk the timeline left to right (~6 weeks):
• Phase 1 — Discovery & Solution Design (Week 1): requirement workshops, process mapping and knowledge transfer, KPI/SLA alignment, and a technology & integration assessment.
• Phase 2 — Recruitment & Training (Weeks 2-3): hire and onboard the team, deliver product/process/platform training, run knowledge assessments and certifications, and practice with mock transactions and simulations.
• Phase 3 — Pilot & Nesting (Week 4): a controlled pilot under close supervision and coaching, with QA monitoring, performance calibration, and process refinement.
• Phase 4 — Go-Live & Hypercare (Weeks 5-6): full production deployment with daily operational governance, real-time reporting, and continuous improvement.

Risk mitigation runs throughout: a dedicated transition manager, business continuity / disaster recovery readiness, workforce backup planning, and regular governance reviews and stakeholder checkpoints.

Business value: faster time-to-value, minimal disruption, controlled risk, and an accelerated path to hitting SLAs.
""")


slide1(); slide2(); slide3(); slide4(); slide5(); slide6(); slide7(); slide8()
slide9(); slide10()

OUT = "Netlink_Ecommerce_CX_Executive_Deck.pptx"
prs.save(OUT)
print("Saved", OUT, "with", len(prs.slides._sldIdLst), "slides")
