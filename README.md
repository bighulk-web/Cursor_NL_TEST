# Netlink — E-Commerce CX Executive Sales Deck

A professional, 10-slide executive sales presentation positioning **Netlink** as a
strategic **Customer Experience (CX) partner** for e-commerce companies evaluating
customer-support and contact-center outsourcing partners.

The deck is generated programmatically with [`python-pptx`](https://python-pptx.readthedocs.io/),
so it is fully editable in PowerPoint / Google Slides / Keynote and renders identically
on any machine (all icons are hand-built vector shapes — **no external images or fonts
are required**).

## Deliverables

| File | Description |
| --- | --- |
| `Netlink_Ecommerce_CX_Executive_Deck.pptx` | The editable presentation (16:9, 10 slides, speaker notes on every slide). |
| `Netlink_Ecommerce_CX_Executive_Deck.pdf`  | A ready-to-view PDF render of the deck. |
| `build_deck.py` | Slide-by-slide content and layout. |
| `deckkit.py`    | Reusable design system: colour palette, shape helpers, KPI cards, chevron flows, and the vector icon library. |

## The 8 slides

1. **Why Netlink for E-Commerce CX** — credentials & KPI band (15+ yrs, 3,500+ staff, 24×7, multi-location), capability strip, delivery models, key message.
2. **E-Commerce Customer Journey Support** — a 9-stage shopper-journey diagram (Inquiry → Loyalty) with Netlink's support at each stage.
3. **Omnichannel Customer Support** — Voice, Live Chat, Email, WhatsApp, Social, SMS, Self-Service, Marketplace + 24×7 / multilingual / skill-based routing / FCR.
4. **Revenue Growth & Customer Retention** — cart recovery, upsell/cross-sell, win-back, loyalty, surveys, NPS/CSAT, proactive outbound → conversion, retention, CLV.
5. **Back Office + AI-Powered Operations** — back-office services + Lumenore analytics, AI dashboards, speech & sentiment analytics, automation, real-time reporting.
6. **Quality, Compliance & Scalability** — QA framework, ISO-aligned security & BCP, and elastic ramp-up for peak/festival/flash-sale events.
7. **Delivery Model & Governance** — the operating-model pipeline (Customer → Support → QA → Back Office → Analytics → Governance Dashboard) + governance cadence.
8. **Why Partner With Netlink** — six reasons to partner, closing statement, and the engagement path: Discovery Workshop → Pilot → Solution Design → Go-Live.
9. **Talent Acquisition & Workforce Readiness** — scalable recruitment, rigorous selection, customer-centric workforce, continuous learning, and the business value.
10. **Transition & Go-Live Methodology** — a 4-phase (~6-week) transition timeline with risk-mitigation measures and business value.

> **Source material note:** The uploaded Netlink capability documents, call-center
> capability deck, and technical proposal were not present in this repository's
> workspace. The deck was therefore built from the detailed brief (which already
> contains the key extracted facts and figures) and tailored specifically to an
> e-commerce audience. Drop the source files in and re-run if you want to fold in
> any additional verbatim statistics.

## Regenerating the deck

```bash
pip install --user python-pptx
python build_deck.py
```

To export a PDF (requires LibreOffice):

```bash
soffice --headless --convert-to pdf Netlink_Ecommerce_CX_Executive_Deck.pptx
```
