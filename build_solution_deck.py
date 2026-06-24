"""
build_solution_deck.py — Stellantis Factory Booster Day 2026
Challenge #106 solution presentation (Lumenore AI / Netlink branded).

Mirrors the client `Presentation1.pptx` template layouts, re-populated for the
manufacturing data-unification challenge.

Run:  python build_solution_deck.py
Out:  Solution_Presentation_Challenge106.pptx
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

from deckkit import (
    set_bg, shp, oval, rect, rrect, line, text, draw_icon, badge, _tint,
    BODY_FONT, TITLE_FONT,
)
import lumenore_kit as lk
from lumenore_kit import (
    LBLUE, CYAN, NAVY, INK, SLATE, GRAYLAB, SOFT, SOFT2, LINE, TEAL, WHITE,
    GREEN, AMBER, ORANGE, PURPLE, BRONZE, SILVER, GOLD, RISK_DARK, RISK_MID,
    LIGHTBG, grad, grad_rrect, lumenore_logo, netlink_mark, brand_footer,
    slide_title, kpi_stat, panel,
)

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]


def new_slide(bg=WHITE):
    s = prs.slides.add_slide(BLANK)
    set_bg(s, bg)
    return s


def notes(slide, txt):
    slide.notes_slide.notes_text_frame.text = txt.strip()


def chip(slide, x, y, w, h, name, tag, color, desc=None, name_size=11.5):
    rrect(slide, x, y, w, h, fill=SOFT, radius=0.10)
    rrect(slide, x, y, 0.08, h, fill=color, radius=0.0)
    text(slide, x + 0.20, y + 0.10, w - 0.3, 0.3,
         [{"text": name, "size": name_size, "color": NAVY, "bold": True,
           "space_after": 0}], space_after=0)
    text(slide, x + 0.20, y + 0.10 + 0.27, w - 0.3, 0.25,
         [{"text": tag, "size": 8.5, "color": color, "bold": True,
           "space_after": 0}], space_after=0)
    if desc:
        text(slide, x + 0.20, y + 0.10 + 0.52, w - 0.34, h - 0.6,
             [{"text": desc, "size": 8.7, "color": SLATE, "spacing": 0.96,
               "space_after": 0}], space_after=0)


def pill_tag(slide, x, y, w, h, label, color, icon=None):
    rrect(slide, x, y, w, h, fill=color, radius=0.5)
    tx = x
    if icon:
        badge(slide, x + 0.14, y + (h - (h*0.66))/2, h*0.66, _tint(color, 0.20),
              icon)
        tx = x + 0.5
    text(slide, tx, y, w - (tx - x) - 0.1, h,
         [{"text": label, "size": 12.5, "color": WHITE, "bold": True,
           "align": PP_ALIGN.CENTER if not icon else PP_ALIGN.LEFT,
           "space_after": 0}], anchor=MSO_ANCHOR.MIDDLE, space_after=0)


def decorative_motif(slide):
    """Soft-blue rounded-pill cluster on the right (cover / divider)."""
    c1 = lk.RGBColor(0xC4, 0xDA, 0xF0)
    c2 = lk.RGBColor(0x9D, 0xBE, 0xE4)
    # vertical pill
    grad_rrect(slide, 7.45, -0.25, 1.18, 3.85, c2, c1, angle=90, radius=0.5)
    # horizontal pill
    grad_rrect(slide, 5.75, 3.42, 3.7, 1.05, c1, c2, angle=0, radius=0.5)
    # circle
    s = shp(slide, MSO_SHAPE.OVAL, Inches(9.62), Inches(3.42), Inches(1.05),
            Inches(1.05), fill=c2)
    grad(s, c2, c1, 45)
    # far pill
    grad_rrect(slide, 10.95, 3.42, 1.85, 1.05, c1, c2, angle=0, radius=0.5)
    # faint reflections
    r1 = lk.RGBColor(0xDD, 0xE9, 0xF6)
    r2 = lk.RGBColor(0xEC, 0xF3, 0xFB)
    grad_rrect(slide, 5.95, 4.70, 3.3, 0.55, r1, r2, angle=0, radius=0.5)
    grad_rrect(slide, 11.1, 4.70, 1.5, 0.55, r1, r2, angle=0, radius=0.5)


# =========================================================================== #
# 1. COVER
# =========================================================================== #
def cover():
    s = new_slide(WHITE)
    bgr = shp(s, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333),
              Inches(7.5), fill=WHITE)
    grad(bgr, WHITE, lk.RGBColor(0xEE, 0xF1, 0xFB), 120)
    decorative_motif(s)
    lumenore_logo(s, 0.6, 0.5, 0.46)

    rrect(s, 0.62, 2.16, 1.55, 0.16, fill=lk.RGBColor(0xD6, 0xE4, 0xF6),
          radius=0.5)
    text(s, 0.6, 2.46, 6.6, 1.9,
         [{"text": "Unified Data Ecosystem for", "size": 38, "color": GRAYLAB,
           "bold": True, "font": TITLE_FONT, "space_after": 0, "spacing": 1.0},
          {"text": "Real-Time, AI-Driven", "size": 38, "color": GRAYLAB,
           "bold": True, "font": TITLE_FONT, "space_after": 0, "spacing": 1.0},
          {"text": "Manufacturing Insights", "size": 38, "color": LBLUE,
           "bold": True, "font": TITLE_FONT, "space_after": 0, "spacing": 1.0}],
         space_after=0)
    text(s, 0.62, 5.35, 7.0, 0.5,
         [{"text": "STELLANTIS  ·  FACTORY BOOSTER DAY 2026  ·  DETROIT",
           "size": 12.5, "color": CYAN, "bold": True, "space_after": 2},
          {"text": "Challenge #106  —  Solution Proposal", "size": 14,
           "color": NAVY, "bold": True, "space_after": 0}], space_after=0)
    brand_footer(s, on_dark=False)
    notes(s, """
Cover. Open by naming the prize: a single, unified data ecosystem that turns today's isolated manufacturing systems into real-time, AI-driven insight.

Say: "Challenge #106 asks how AI can consolidate multiple isolated data sources into one ecosystem. This is our proposed solution — built on Netlink's delivery experience and the Lumenore AI decision-intelligence platform."

Keep it short; move to the challenge understanding.
""")


# =========================================================================== #
# 2. CHALLENGE UNDERSTANDING
# =========================================================================== #
def challenge_understanding():
    s = new_slide(WHITE)
    slide_title(s, "Challenge #106 \u2014 Understanding the Problem")

    # question band
    by = 1.16
    rr = rrect(s, 0.6, by, 12.17, 0.86, fill=NAVY, radius=0.10)
    rrect(s, 0.6, by, 0.10, 0.86, fill=TEAL, radius=0.0)
    text(s, 0.92, by, 11.7, 0.86,
         [{"text": "\u201CHow can we consolidate multiple isolated data sources into a unified ecosystem that enables real-time, AI-driven insights?\u201D",
           "size": 15.5, "color": WHITE, "bold": True, "font": TITLE_FONT,
           "spacing": 1.0, "space_after": 0}], anchor=MSO_ANCHOR.MIDDLE,
         space_after=0)

    # system chips row
    text(s, 0.6, 2.18, 12, 0.3,
         [{"text": "TODAY: FIVE+ SYSTEMS THAT DO NOT SPEAK TO EACH OTHER",
           "size": 11, "color": CYAN, "bold": True, "space_after": 0}],
         space_after=0)
    systems = [
        ("Plant Intel", "DATACAST", "Faults, cycle counts, downtime", LBLUE),
        ("TMS", "MAINTENANCE", "Work tickets, PM, root cause", TEAL),
        ("Iconics", "SCADA", "Serial # & part parameters", PURPLE),
        ("Tool Room DB", "IN-HOUSE", "Tool repair records", AMBER),
        ("DRL", "MANUAL ENTRY", "Downtime & line losses", ORANGE),
    ]
    cw, gx = 2.34, 0.13
    for i, (n, t, d, c) in enumerate(systems):
        chip(s, 0.6 + i*(cw+gx), 2.50, cw, 0.96, n, t, c, d, name_size=12)

    # two panels
    py = 3.70
    panel(s, 0.6, py, 5.98, 1.78, "Where We Are Today", [
        "Several databases that operate largely in isolation",
        "Limited integration \u2014 systems don\u2019t talk to each other",
        "Manual entry & manual calculations (e.g., DRL line losses)",
        "Root-cause & downtime data fragmented across tools",
        "No unified, holistic, real-time view of operations",
    ], accent=LBLUE, body=11, space_after=4)
    panel(s, 6.79, py, 5.98, 1.78, "The Opportunity", [
        "Establish a single source of truth for production, quality, maintenance & energy",
        "On-demand, AI-supported calculations \u2014 no manual feeding",
        "Faster, consistent, accurate operational reporting",
        "Increased efficiency & support for continuous improvement",
    ], accent=GREEN, fill=lk.RGBColor(0xEA, 0xF7, 0xF0), body=11, space_after=4)

    # metrics impacted
    text(s, 0.6, 5.62, 4, 0.3,
         [{"text": "KEY METRICS IMPACTED", "size": 11, "color": GRAYLAB,
           "bold": True, "space_after": 0}], space_after=0)
    mets = [("OEE", LBLUE, "target"), ("Machine Breakdown", ORANGE, "gear"),
            ("Quality", GREEN, "check")]
    mx = 3.0
    for i, (m, c, ic) in enumerate(mets):
        pill_tag(s, mx + i*3.1, 5.55, 2.9, 0.5, m, c, icon=ic)

    brand_footer(s, page=2)
    notes(s, """
Frame the problem in the client's own words (the quote is from the challenge brief).

Walk the five named systems — Plant Intel (Datacast: faults, cycle counts, downtime), TMS (maintenance work tickets, PM, root cause), Iconics (serial numbers / part parameters), the Tool Room repair database, and DRL (manual downtime & line-loss tracking). Note the brief says "there are many more" — so the design must be extensible.

"Where we are today" vs "the opportunity" sets up the value case. Close on the three KPIs the client explicitly called out — OEE, machine breakdown, and quality — these are how we will measure success.
""")


# =========================================================================== #
# 3. SCOPE UNDERSTANDING
# =========================================================================== #
def scope_understanding():
    s = new_slide(WHITE)
    slide_title(s, "Scope Understanding")
    kx, kw, gap = 0.6, 2.93, 0.16
    ky, kh = 1.30, 1.30
    cards = [
        ("Source Systems", "5+", "Plant Intel · TMS · Iconics ·\nTool Room · DRL", TEAL),
        ("Legacy Footprint", "10+ yrs", "In-house, machine-tied\nsystems", LBLUE),
        ("Impacted KPIs", "3", "OEE · Machine Breakdown ·\nQuality", NAVY),
        ("Target State", "1", "Unified source of truth\nfor all operations", TEAL),
    ]
    for i, (lab, val, sub, top) in enumerate(cards):
        kpi_stat(s, kx + i*(kw+gap), ky, kw, kh, lab, val, sub, top=top)

    py = 3.05
    panel(s, 0.6, py, 5.98, 3.35, "Key Requirements", [
        "Single source of truth for production, quality, maintenance & energy data",
        "On-demand, AI-supported calculations & insights \u2014 no manual data feeding",
        "Real-time / near-real-time unified operational view",
        "Faster, consistent and accurate operational reporting",
        "AI to interpret & correlate data across all systems",
        "Measurable improvement in OEE, breakdown and quality",
    ], accent=CYAN, top_line=CYAN, body=12, space_after=9)
    panel(s, 6.79, py, 5.98, 3.35, "The Data Gap Today", [
        "5+ systems operate in isolation with limited integration",
        "Systems don\u2019t speak to each other \u2014 no unified view",
        "Manual entry & manual calculations (e.g., DRL downtime & line losses)",
        "Root-cause & downtime data fragmented across multiple tools",
        "Reporting is slow, inconsistent and effort-intensive",
        "No AI layer to surface real-time, holistic insights",
    ], accent=CYAN, top_line=CYAN, body=12, space_after=9)

    brand_footer(s, page=3)
    notes(s, """
Scope the engagement. The KPI cards summarise the landscape: 5+ source systems, a 10+ year legacy footprint of in-house machine-tied systems, three impacted KPIs, and the target of ONE unified source of truth.

(Exact data volumes, machine counts and refresh rates will be confirmed during the discovery workshop — they are intentionally framed as scope dimensions, not assumed figures.)

Then contrast Key Requirements (what good looks like) against the Data Gap Today (why it doesn't exist yet). This justifies the architecture that follows.
""")


# =========================================================================== #
# 4. CORE FUNCTIONAL REQUIREMENTS
# =========================================================================== #
def core_functional_requirements():
    s = new_slide(WHITE)
    slide_title(s, "Core Functional Requirements")
    cols = [
        ("Unified Data & Visualization", LBLUE, [
            "Single integrated view across all source systems",
            "Real-time OEE, availability, performance & quality dashboards",
            "Downtime / loss Pareto, MTBF & MTTR, breakdown trends",
            "Plant \u2192 line \u2192 cell \u2192 machine drill-down",
            "Shift, daily, weekly, monthly & yearly trend analysis",
            "Self-service dashboards for operations & leadership",
        ]),
        ("AI & Predictive Insights", CYAN, [
            "Natural-language Q&A (\u201CAsk Lumenore\u201D) over unified data",
            "Predictive maintenance & machine-breakdown prediction",
            "Anomaly detection on faults, cycle counts & quality",
            "AI-assisted root-cause & downtime correlation",
            "On-demand AI calculations \u2014 no manual feeding",
            "Quality-defect prediction & early-warning alerts",
        ]),
        ("Integration & Governance", NAVY, [
            "Connect Plant Intel, TMS, Iconics, Tool Room, DRL (+ more)",
            "Standardized asset / machine / part master data",
            "Automated ingestion with data-quality validation",
            "Single source of truth in a governed lakehouse",
            "Role-based access, SSO & secure OT/IT connectivity",
            "Scalable to add new systems, lines & plants",
        ]),
    ]
    cw, gx, x0 = 3.93, 0.18, 0.6
    cy, ch = 1.30, 5.05
    for i, (hd, accent, items) in enumerate(cols):
        x = x0 + i*(cw+gx)
        panel(s, x, cy, cw, ch, hd, items, accent=accent, top_line=accent,
              body=12, hsize=15, space_after=12, header_y=0.18, body_top=0.66)

    brand_footer(s, page=4)
    notes(s, """
The functional requirements, grouped into three pillars that map straight to the solution.

• Unified Data & Visualization — one integrated view, real-time OEE and quality dashboards, downtime Pareto, and drill-down from plant to individual machine.
• AI & Predictive Insights — this is the "AI help" the brief asks for: natural-language Q&A with Lumenore, predictive maintenance and breakdown prediction, anomaly detection, and AI-assisted root cause — all on-demand, no manual data feeding.
• Integration & Governance — connect the five named systems (and more), standardise master data, automate ingestion with quality checks, and govern it all with role-based access and OT/IT-secure connectivity.
""")


# =========================================================================== #
# 5. DATA INTEGRATION & INFRASTRUCTURE
# =========================================================================== #
def data_integration_infrastructure():
    s = new_slide(WHITE)
    slide_title(s, "Data Integration & Infrastructure")
    sources = [
        ("Plant Intel", "DB / OPC", "Faults, cycle counts, downtime", LBLUE),
        ("TMS", "DB / API", "Work tickets, PM, root cause", TEAL),
        ("Iconics", "OPC-UA / SCADA", "Serial # & part parameters", PURPLE),
        ("Tool Room DB", "File / DB", "Tool repair records", AMBER),
        ("DRL", "File / Manual", "Downtime & line losses", ORANGE),
    ]
    cw, gx, x0 = 2.34, 0.13, 0.6
    sy, sh = 1.28, 1.18
    for i, (n, api, d, c) in enumerate(sources):
        x = x0 + i*(cw+gx)
        rrect(s, x, sy, cw, sh, fill=WHITE, radius=0.08)
        rect(s, x, sy, cw, 0.045, fill=c)
        text(s, x + 0.16, sy + 0.13, cw - 0.3, 0.3,
             [{"text": n, "size": 12.5, "color": c, "bold": True,
               "font": TITLE_FONT, "space_after": 0}], space_after=0)
        text(s, x + 0.16, sy + 0.43, cw - 0.3, 0.25,
             [{"text": api, "size": 8.8, "color": NAVY, "bold": True,
               "space_after": 0}], space_after=0)
        text(s, x + 0.16, sy + 0.66, cw - 0.30, 0.45,
             [{"text": d, "size": 8.8, "color": GRAYLAB, "spacing": 0.95,
               "space_after": 0}], space_after=0)
        # bottom border
        line(s, x, sy + sh, x + cw, sy + sh, LINE, 1.0)

    py = 2.86
    panel(s, 0.6, py, 5.98, 3.55, "Infrastructure & Security", [
        "Deploy in Stellantis-controlled cloud (Azure) or fully on-prem",
        "Flexible deployment: on-prem, cloud or SaaS accepted",
        "Meets Stellantis data-security & access-control standards",
        "SSO integration with role-based access control",
        "Secure OT/IT connectivity with network segregation",
        "Stellantis-provided infrastructure where required",
    ], accent=CYAN, top_line=CYAN, body=12, space_after=11)
    panel(s, 6.79, py, 5.98, 3.55, "Data Pipeline Architecture", [
        "5+ source systems feeding one unified analytics layer",
        "Scheduled batch refresh first; roadmap to near-real-time streaming",
        "OPC-UA, database, REST/API and file connectors",
        "Governed lakehouse (medallion) for unified, trusted access",
        "Standardized machine / asset / part data model",
        "Automated end-to-end \u2014 eliminates manual data feeding",
    ], accent=CYAN, top_line=CYAN, body=12, space_after=11)

    brand_footer(s, page=5)
    notes(s, """
How we connect to the source systems and where the platform runs.

Top row: each of the five named systems with the integration method and the data it holds — Plant Intel (DB/OPC), TMS (DB/API), Iconics (OPC-UA/SCADA), Tool Room DB (file/DB), and DRL (manual/file). The connector strategy covers OPC-UA for shop-floor/OT systems through to APIs and file exports for corporate systems.

Infrastructure & Security: deployable in Stellantis' own cloud or on-prem, SSO, role-based access, and secure OT/IT segregation — meeting Stellantis standards.

Data Pipeline: start with scheduled batch (matching today's reality), with a clear roadmap to near-real-time streaming, all landing in a governed medallion lakehouse so the manual feeding goes away.
""")


# =========================================================================== #
# 6. ARCHITECTURE DIVIDER
# =========================================================================== #
def architecture_divider():
    s = new_slide(WHITE)
    bgr = shp(s, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333),
              Inches(7.5), fill=WHITE)
    grad(bgr, WHITE, lk.RGBColor(0xEE, 0xF1, 0xFB), 120)
    decorative_motif(s)
    lumenore_logo(s, 0.6, 0.5, 0.46)
    rrect(s, 0.62, 2.46, 1.55, 0.16, fill=lk.RGBColor(0xD6, 0xE4, 0xF6),
          radius=0.5)
    text(s, 0.6, 2.74, 6.8, 1.6,
         [{"text": "Proposed Solution", "size": 46, "color": GRAYLAB,
           "bold": True, "font": TITLE_FONT, "space_after": 0},
          {"text": "Architecture", "size": 46, "color": GRAYLAB, "bold": True,
           "font": TITLE_FONT, "space_after": 0}], space_after=0)
    brand_footer(s, on_dark=False)
    notes(s, """
Section divider — this matches the client template's "Proposed Solution Architecture" slide. Transition line: "Here is how we bring it all together into one architecture."
""")


# =========================================================================== #
# 7. SOLUTION ARCHITECTURE (MAIN — MEDALLION)
# =========================================================================== #
def solution_architecture():
    s = new_slide(WHITE)
    slide_title(s, "Solution Architecture", size=27,
                sub="Unified lakehouse (medallion) with AI-driven insights \u2014 deployed in the Stellantis-controlled cloud.")

    top = 1.62
    # ---- column headers
    def col_header(x, w, label, color):
        rrect(s, x, top, w, 0.40, fill=color, radius=0.12)
        text(s, x, top, w, 0.40,
             [{"text": label, "size": 11.5, "color": WHITE, "bold": True,
               "align": PP_ALIGN.CENTER, "space_after": 0}],
             anchor=MSO_ANCHOR.MIDDLE, space_after=0)

    # Left: data sources
    lx, lw = 0.6, 2.15
    col_header(lx, lw, "DATA SOURCES", NAVY)
    srcs = [("Plant Intel", LBLUE), ("TMS", TEAL), ("Iconics", PURPLE),
            ("Tool Room DB", AMBER), ("DRL", ORANGE), ("+ More Systems", GRAYLAB)]
    sy = top + 0.52
    sh = 0.46
    for i, (n, c) in enumerate(srcs):
        y = sy + i*(sh + 0.075)
        rrect(s, lx, y, lw, sh, fill=SOFT, radius=0.14)
        oval(s, lx + 0.16, y + sh/2 - 0.05, 0.10, c)
        text(s, lx + 0.40, y, lw - 0.5, sh,
             [{"text": n, "size": 10.5, "color": NAVY, "bold": True,
               "space_after": 0}], anchor=MSO_ANCHOR.MIDDLE, space_after=0)

    # arrow sources -> medallion
    shp(s, MSO_SHAPE.RIGHT_ARROW, lx + lw + 0.04, top + 1.7, 0.34, 0.5,
        fill=_tint(LBLUE, 0.4))

    # Middle: medallion
    mx, mw = 3.18, 6.25
    col_header(mx, mw, "MEDALLION LAKEHOUSE  ·  STELLANTIS-CONTROLLED CLOUD", NAVY)
    layers = [
        ("BRONZE", "Raw Landing", BRONZE, [
            "Ingest all sources as-is", "Preserve original format",
            "Batch & (future) streaming", "Full history retained"]),
        ("SILVER", "Cleansed & Conformed", SILVER, [
            "Data-quality checks & scoring", "Standardize & deduplicate",
            "Unify machine/part master", "Conformed dimensions"]),
        ("GOLD", "Business-Ready", GOLD, [
            "OEE, downtime & quality marts", "Daily/shift aggregates",
            "Breakdown & root-cause views", "AI / ML feature sets"]),
    ]
    lwid = (mw - 0.4) / 3
    ly = top + 0.52
    lh = 2.78
    for i, (nm, sub, c, items) in enumerate(layers):
        x = mx + 0.1 + i*(lwid + 0.1)
        rrect(s, x, ly, lwid, lh, fill=_tint(c, 0.86), radius=0.06)
        rrect(s, x, ly, lwid, 0.62, fill=c, radius=0.06)
        rect(s, x, ly + 0.4, lwid, 0.22, fill=c)
        text(s, x, ly + 0.07, lwid, 0.3,
             [{"text": nm, "size": 12.5, "color": WHITE, "bold": True,
               "align": PP_ALIGN.CENTER, "font": TITLE_FONT, "space_after": 0}],
             space_after=0)
        text(s, x, ly + 0.35, lwid, 0.25,
             [{"text": sub, "size": 8.5, "color": WHITE, "align": PP_ALIGN.CENTER,
               "space_after": 0}], space_after=0)
        tb = s.shapes.add_textbox(Inches(x + 0.14), Inches(ly + 0.72),
                                  Inches(lwid - 0.24), Inches(lh - 0.8))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.margin_left = 0; tf.margin_right = 0; tf.margin_top = 0
        for j, it in enumerate(items):
            p = tf.paragraphs[0] if j == 0 else tf.add_paragraph()
            p.space_after = Pt(5)
            rb = p.add_run(); rb.text = "\u2022 "; rb.font.size = Pt(9)
            rb.font.bold = True; rb.font.color.rgb = c; rb.font.name = BODY_FONT
            rt = p.add_run(); rt.text = it; rt.font.size = Pt(9)
            rt.font.color.rgb = INK; rt.font.name = BODY_FONT
        if i < 2:
            shp(s, MSO_SHAPE.CHEVRON, x + lwid - 0.02, ly + lh/2 - 0.14, 0.20,
                0.30, fill=_tint(c, 0.3), adj=[0.5])
    # data magnet bar
    dm = grad_rrect(s, mx + 0.1, ly + lh + 0.10, mw - 0.2, 0.46,
                    lk.RGBColor(0x3E, 0x8F, 0xE0), TEAL, angle=0, radius=0.5)
    text(s, mx, ly + lh + 0.10, mw, 0.46,
         [{"text": "LUMENORE DATA MAGNET  \u2014  automated orchestration & movement across layers",
           "size": 10.5, "color": WHITE, "bold": True, "align": PP_ALIGN.CENTER,
           "space_after": 0}], anchor=MSO_ANCHOR.MIDDLE, space_after=0)

    # arrow medallion -> analytics
    shp(s, MSO_SHAPE.RIGHT_ARROW, mx + mw + 0.04, top + 1.7, 0.34, 0.5,
        fill=_tint(GOLD, 0.3))

    # Right: analytics & insights
    rx, rw = 9.85, 2.92
    col_header(rx, rw, "ANALYTICS & INSIGHTS", NAVY)
    ay = top + 0.52
    # Power BI panel
    rrect(s, rx, ay, rw, 1.32, fill=SOFT, radius=0.08)
    text(s, rx + 0.18, ay + 0.10, rw - 0.3, 0.3,
         [{"text": "Microsoft Power BI", "size": 12, "color": AMBER,
           "bold": True, "font": TITLE_FONT, "space_after": 0}], space_after=0)
    for j, it in enumerate(["OEE / downtime / quality dashboards",
                            "Scheduled & governed reports", "Self-service drill-down"]):
        text(s, rx + 0.2, ay + 0.42 + j*0.28, rw - 0.36, 0.26,
             [{"text": "\u2022 " + it, "size": 9, "color": INK, "space_after": 0}],
             space_after=0)
    # Lumenore panel
    ly2 = ay + 1.44
    rrect(s, rx, ly2, rw, 1.32, fill=_tint(PURPLE, 0.88), radius=0.08)
    text(s, rx + 0.18, ly2 + 0.10, rw - 0.3, 0.3,
         [{"text": "Lumenore AI \u00b7 NLQ", "size": 12, "color": PURPLE,
           "bold": True, "font": TITLE_FONT, "space_after": 0}], space_after=0)
    for j, it in enumerate(["\u201CAsk Lumenore\u201D natural-language Q&A",
                            "Predictive maintenance & anomalies",
                            "AI root-cause & forecasting"]):
        text(s, rx + 0.2, ly2 + 0.42 + j*0.28, rw - 0.36, 0.26,
             [{"text": "\u2022 " + it, "size": 9, "color": INK, "space_after": 0}],
             space_after=0)

    # bottom cross-cutting strip
    by = top + 3.95
    rrect(s, 0.6, by, 12.17, 0.62, fill=NAVY, radius=0.10)
    text(s, 0.85, by, 3.2, 0.62,
         [{"text": "CROSS-CUTTING", "size": 9.5, "color": TEAL, "bold": True,
           "space_after": 0},
          {"text": "FOUNDATION", "size": 9.5, "color": TEAL, "bold": True,
           "space_after": 0}], anchor=MSO_ANCHOR.MIDDLE, space_after=0)
    cc = [("Orchestration", "gear"), ("Security", "shield"),
          ("Governance", "check"), ("Monitoring", "dashboard"),
          ("Compliance", "doc")]
    ccx = 3.0
    ccw = 1.92
    for i, (lab, ic) in enumerate(cc):
        x = ccx + i*ccw
        badge(s, x, by + 0.13, 0.36, TEAL, ic)
        text(s, x + 0.44, by, ccw - 0.5, 0.62,
             [{"text": lab, "size": 9.5, "color": WHITE, "bold": True,
               "space_after": 0}], anchor=MSO_ANCHOR.MIDDLE, space_after=0)

    brand_footer(s, page=6)
    notes(s, """
The core of the proposal — read it left to right.

1. DATA SOURCES: the five named systems plus headroom for "+ more", because the brief says there are many more.
2. MEDALLION LAKEHOUSE in the Stellantis-controlled cloud: Bronze lands everything raw with full history; Silver cleanses, standardises and unifies the machine/part master and runs data-quality checks; Gold publishes business-ready marts for OEE, downtime, quality and root cause, plus AI/ML feature sets. The Lumenore Data Magnet automates movement across the layers — no manual feeding.
3. ANALYTICS & INSIGHTS: a dual-platform path — Microsoft Power BI for governed dashboards and reports, and Lumenore AI for natural-language Q&A ("Ask Lumenore"), predictive maintenance, anomaly detection and AI root cause.
4. A CROSS-CUTTING FOUNDATION of orchestration, security, governance, monitoring and compliance underpins everything.

This directly answers the challenge: isolated systems → one governed source of truth → real-time, AI-driven insight on OEE, breakdown and quality.
""")


# =========================================================================== #
# 8. BUSINESS VALUE & OUTCOMES
# =========================================================================== #
def business_value():
    s = new_slide(WHITE)
    slide_title(s, "Business Value & Expected Outcomes")
    outcomes = [
        ("Single Source of Truth", "One unified, governed view across all systems", "layers", LBLUE),
        ("Real-Time AI Insights", "On-demand answers without manual data feeding", "ai", PURPLE),
        ("Higher OEE", "Faster issue detection & data-driven decisions", "target", TEAL),
        ("Fewer Breakdowns", "Predictive maintenance & anomaly detection", "gear", ORANGE),
        ("Better Quality", "Defect prediction & early-warning alerts", "check", GREEN),
        ("Less Manual Effort", "Automated pipelines replace manual calculations", "rocket", AMBER),
    ]
    cw, ch, gx, gy = 3.93, 1.55, 0.18, 0.20
    x0, y0 = 0.6, 1.35
    for i, (t, d, ic, c) in enumerate(outcomes):
        r, col = divmod(i, 3)
        x = x0 + col*(cw+gx)
        y = y0 + r*(ch+gy)
        rrect(s, x, y, cw, ch, fill=SOFT, radius=0.08)
        rrect(s, x, y, cw, 0.07, fill=c, radius=0.0)
        badge(s, x + 0.26, y + 0.32, 0.66, c, ic)
        text(s, x + 1.12, y + 0.26, cw - 1.25, 0.4,
             [{"text": t, "size": 14, "color": NAVY, "bold": True,
               "font": TITLE_FONT, "space_after": 0}], space_after=0)
        text(s, x + 1.12, y + 0.66, cw - 1.25, 0.7,
             [{"text": d, "size": 10.5, "color": SLATE, "spacing": 0.98,
               "space_after": 0}], space_after=0)

    # impact strip
    by = 4.95
    rrect(s, 0.6, by, 12.17, 1.15, fill=NAVY, radius=0.08)
    rrect(s, 0.6, by, 0.10, 1.15, fill=TEAL, radius=0.0)
    text(s, 0.9, by + 0.14, 4, 0.3,
         [{"text": "TARGETED KPI IMPACT", "size": 11, "color": TEAL,
           "bold": True, "space_after": 0}], space_after=0)
    imp = [("OEE", "\u2191", GREEN), ("Machine Breakdown", "\u2193", ORANGE),
           ("Quality", "\u2191", GREEN), ("Manual Effort", "\u2193", TEAL)]
    iw = 2.95
    for i, (lab, arr, c) in enumerate(imp):
        x = 0.95 + i*iw
        text(s, x, by + 0.5, 0.6, 0.5,
             [{"text": arr, "size": 28, "color": c, "bold": True,
               "space_after": 0}], space_after=0)
        text(s, x + 0.55, by + 0.52, iw - 0.6, 0.5,
             [{"text": lab, "size": 12.5, "color": WHITE, "bold": True,
               "space_after": 0}], anchor=MSO_ANCHOR.MIDDLE, space_after=0)

    brand_footer(s, page=7)
    notes(s, """
Translate the architecture into outcomes leadership cares about: a single source of truth, real-time AI insight with no manual feeding, higher OEE, fewer breakdowns, better quality, and far less manual effort.

The bottom strip ties straight back to the client's own success metrics: OEE up, machine breakdown down, quality up, manual effort down. These become the KPIs we baseline in discovery and track post go-live.
""")


# =========================================================================== #
# 9. RISKS, IMPACT & MITIGATION
# =========================================================================== #
def risks_mitigation():
    s = new_slide(WHITE)
    slide_title(s, "Risks, Impact & Mitigation",
                sub="We have identified the key risks and built concrete mitigation actions into the work plan, testing approach and governance model.")
    cols = ["RISK CATEGORY", "POTENTIAL IMPACT", "SUGGESTED MITIGATION ACTION"]
    cw = [3.0, 4.3, 4.87]
    x0, ty = 0.6, 1.66
    # header
    hx = x0
    for i, c in enumerate(cols):
        rrect(s, hx, ty, cw[i] - 0.06, 0.46, fill=SILVER, radius=0.06)
        text(s, hx, ty, cw[i] - 0.06, 0.46,
             [{"text": c, "size": 11, "color": WHITE, "bold": True,
               "align": PP_ALIGN.CENTER, "space_after": 0}],
             anchor=MSO_ANCHOR.MIDDLE, space_after=0)
        hx += cw[i]
    rows = [
        ("Data & SME Availability",
         "Schedule slippage and reduced confidence in OEE & insights.",
         "Phase-1 data profiling, source-to-target mapping, and scheduled SME working sessions."),
        ("Legacy & OT Connectivity\n(Plant Intel, Iconics)",
         "Integration delays and missing real-time shop-floor data.",
         "Early connectivity proof-of-concept; OPC-UA / DB connectors with file-export fallback."),
        ("Data Quality\n(manual DRL entry)",
         "Unreliable OEE, downtime and root-cause analytics.",
         "Data-quality scoring & validation rules; automated capture; exception alerts."),
        ("Real-Time vs Batch\nExpectations",
         "Expectation mismatch and slower adoption.",
         "Phased roadmap (batch \u2192 near-real-time); clear scope and go/no-go criteria."),
        ("User Adoption",
         "Teams revert to spreadsheets; limited value realization.",
         "Role-based training, Lumenore NLQ self-service, concise guides & change management."),
    ]
    ry = ty + 0.52
    rh = 0.80
    for r, (a, b, c) in enumerate(rows):
        fill = RISK_DARK if r % 2 == 0 else RISK_MID
        hx = x0
        vals = [a, b, c]
        for i, v in enumerate(vals):
            rrect(s, hx, ry, cw[i] - 0.06, rh - 0.06, fill=fill, radius=0.05)
            bold = (i == 0)
            text(s, hx + 0.18, ry, cw[i] - 0.4, rh - 0.06,
                 [{"text": v, "size": 10 if i else 10.5, "color": WHITE,
                   "bold": bold, "spacing": 0.95, "space_after": 0}],
                 anchor=MSO_ANCHOR.MIDDLE, space_after=0)
            hx += cw[i]
        ry += rh

    brand_footer(s, page=8)
    notes(s, """
Show we have thought about delivery risk and have concrete mitigations baked into the plan.

The two manufacturing-specific risks to emphasise: (1) Legacy & OT connectivity — Plant Intel and Iconics are old, machine-tied systems, so we de-risk with an early connectivity proof-of-concept and OPC-UA/DB connectors with a file-export fallback; and (2) Data quality — DRL is manual entry, which can distort OEE, so we add data-quality scoring, validation and a path to automated capture.

The rest — SME availability, real-time-vs-batch expectations, and user adoption — are standard but real; each has a clear mitigation tied to the work plan and governance.
""")


# =========================================================================== #
# 10. CRITICAL SUCCESS FACTORS
# =========================================================================== #
def critical_success_factors():
    s = new_slide(WHITE)
    slide_title(s, "Critical Success Factors",
                sub="The most critical client enablers are timely system access / connectivity and data availability & quality from the source systems.")
    # two highlight bars
    bars = ["System Access & OT/IT Connectivity (Plant Intel, Iconics, TMS)",
            "Data Availability & Quality from Source Systems"]
    for i, b in enumerate(bars):
        y = 1.78 + i*0.56
        rrect(s, 0.6, y, 0.30, 0.40, fill=LBLUE, radius=0.18)
        text(s, 1.04, y - 0.02, 11.5, 0.44,
             [{"text": b, "size": 14.5, "color": LBLUE, "bold": True,
               "font": TITLE_FONT, "space_after": 0}],
             anchor=MSO_ANCHOR.MIDDLE, space_after=0)

    cy = 3.10
    # why this matters
    badge(s, 0.6, cy, 0.42, AMBER, "target")
    text(s, 1.12, cy + 0.02, 5.4, 0.35,
         [{"text": "Why This Matters", "size": 14, "color": NAVY, "bold": True,
           "font": TITLE_FONT, "space_after": 0}], space_after=0)
    why = [
        "Connectivity to legacy/OT systems underpins the real-time data layer",
        "MDM, SME input clarifies complex machine rules & transformations",
        "Source data access & quality drive most schedule risk at scale",
    ]
    for j, w in enumerate(why):
        y = cy + 0.55 + j*0.62
        oval(s, 0.7, y + 0.02, 0.24, LBLUE)
        draw_icon(s, "check", 0.7, y + 0.02, 0.24, WHITE)
        text(s, 1.06, y - 0.04, 5.4, 0.55,
             [{"text": w, "size": 11, "color": SLATE, "spacing": 0.96,
               "space_after": 0}], anchor=MSO_ANCHOR.MIDDLE, space_after=0)

    # how we de-risk
    hx = 6.95
    badge(s, hx, cy, 0.42, GREEN, "shield")
    text(s, hx + 0.52, cy + 0.02, 5.4, 0.35,
         [{"text": "How We De-risk It Together", "size": 14, "color": NAVY,
           "bold": True, "font": TITLE_FONT, "space_after": 0}], space_after=0)
    how = [
        "Specify & confirm required environment / connectivity in phase 1",
        "Joint profiling: collaborative sign-off on data quality & mappings",
        "Clear RACI & calendar for SME input across build, test and UAT",
    ]
    for j, h in enumerate(how):
        y = cy + 0.55 + j*0.62
        oval(s, hx + 0.10, y + 0.02, 0.24, GREEN)
        text(s, hx + 0.16, y, 0.14, 0.24, [{"text": "", "space_after": 0}],
             space_after=0)
        draw_icon(s, "check", hx + 0.10, y + 0.02, 0.24, WHITE)
        text(s, hx + 0.46, y - 0.04, 5.4, 0.55,
             [{"text": h, "size": 11, "color": SLATE, "spacing": 0.96,
               "space_after": 0}], anchor=MSO_ANCHOR.MIDDLE, space_after=0)

    # governance callout
    gy = 5.55
    rrect(s, 0.6, gy, 12.17, 0.86, fill=SOFT, radius=0.06)
    rrect(s, 0.6, gy, 0.10, 0.86, fill=LBLUE, radius=0.0)
    text(s, 0.92, gy + 0.12, 11.6, 0.3,
         [{"text": "Governance", "size": 12.5, "color": LBLUE, "bold": True,
           "space_after": 0}], space_after=0)
    text(s, 0.92, gy + 0.40, 11.6, 0.4,
         [{"text": "Transparent tracking of environment readiness and data dependencies as a core part of project reporting.",
           "size": 11, "color": SLATE, "space_after": 0}], space_after=0)

    brand_footer(s, page=9)
    notes(s, """
Make the partnership explicit: success depends on two client-side enablers — timely system access/connectivity, and data availability & quality from the source systems.

"Why this matters" lays out the dependency; "How we de-risk it together" shows we own the plan with the client — confirming environment/connectivity early, jointly profiling and signing off on data quality and mappings, and running a clear RACI with an SME calendar across build, test and UAT.

The governance box commits us to transparent tracking of these dependencies in project reporting — no surprises.
""")


# =========================================================================== #
# 11. NEXT STEPS
# =========================================================================== #
def next_steps():
    s = new_slide(WHITE)
    bgr = shp(s, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333),
              Inches(7.5), fill=WHITE)
    grad(bgr, WHITE, lk.RGBColor(0xEE, 0xF1, 0xFB), 120)
    lumenore_logo(s, 0.6, 0.5, 0.44)
    slide_title(s, "Next Steps", y=1.5)

    steps = [("Discovery\nWorkshop", "search", LBLUE),
             ("Data Profiling\n& Connectivity PoC", "beaker", TEAL),
             ("Solution Build\n& Pilot", "gear", PURPLE),
             ("Go-Live\n& Scale", "rocket", ORANGE)]
    sw, sgap, sx, syy, shh = 2.95, 0.06, 0.6, 2.45, 1.05
    for i, (lab, ic, c) in enumerate(steps):
        x = sx + i*(sw+sgap)
        first = (i == 0)
        mso = MSO_SHAPE.PENTAGON if first else MSO_SHAPE.CHEVRON
        sh2 = shp(s, mso, x, syy, sw + 0.5, shh, fill=c, adj=[0.5])
        sh2.text_frame.paragraphs[0].text = ""
        badge(s, x + (0.55 if first else 0.78), syy + 0.27, 0.5,
              _tint(c, 0.18), ic)
        text(s, x + (1.16 if first else 1.40), syy, sw - 1.0, shh,
             [{"text": lab.replace("\n", " "), "size": 13, "color": WHITE,
               "bold": True, "spacing": 0.95, "space_after": 0}],
             anchor=MSO_ANCHOR.MIDDLE, space_after=0)

    rrect(s, 0.6, 4.15, 12.17, 0.95, fill=NAVY, radius=0.08)
    text(s, 0.6, 4.15, 12.17, 0.95,
         [{"text": "\u201CFrom isolated systems to one intelligent, real-time view of the factory \u2014 powered by Lumenore AI and delivered by Netlink.\u201D",
           "size": 15, "color": WHITE, "bold": True, "font": TITLE_FONT,
           "align": PP_ALIGN.CENTER, "space_after": 0}],
         anchor=MSO_ANCHOR.MIDDLE, space_after=0)

    text(s, 0.6, 5.45, 12.17, 0.5,
         [{"text": "Thank You", "size": 26, "color": LBLUE, "bold": True,
           "font": TITLE_FONT, "align": PP_ALIGN.CENTER, "space_after": 0}],
         space_after=0)
    text(s, 0.6, 6.05, 12.17, 0.4,
         [{"text": "Let\u2019s start with a discovery workshop to baseline OEE, breakdown and quality, and map the path to your unified data ecosystem.",
           "size": 12, "color": SLATE, "align": PP_ALIGN.CENTER,
           "space_after": 0}], space_after=0)
    brand_footer(s, on_dark=False)
    notes(s, """
Drive to action. Recap the engagement path: a Discovery Workshop, then Data Profiling & a Connectivity PoC (de-risking the legacy/OT systems early), then Solution Build & Pilot, then Go-Live & Scale to more lines and plants.

Close on the vision line and ask for the immediate next step — a discovery workshop to baseline OEE, breakdown and quality and lock the roadmap.
""")


cover()
challenge_understanding()
scope_understanding()
core_functional_requirements()
data_integration_infrastructure()
architecture_divider()
solution_architecture()
business_value()
risks_mitigation()
critical_success_factors()
next_steps()

OUT = "Solution_Presentation_Challenge106.pptx"
prs.save(OUT)
print("Saved", OUT, "with", len(prs.slides._sldIdLst), "slides")
