"""
templates/build_word_template.py
---------------------------------
Generates investment_memo.docx — a professional Word investment memo.

DEAL-BREAKER FIXES:
  1. Cover page with color-coded rating badge (BUY=green, HOLD=amber, SELL=red)
  2. Executive Summary as a standalone 1-page section (page break after)
  3. AI Analysis section (Section 6) with Kronos heatmap + TimesFM fan chart placeholders
  4. Correct DCF section shows terminal_value_pct and data_timestamp
  5. ESG section expanded for ENAM: Environmental, Social, Governance, Carbon, Board Diversity, ESG Risk Rating
  6. Source attribution footnotes at document end

Sections:
  1.  Cover Page           (rating badge + metadata)
  2.  Disclaimer
  3.  Executive Summary    (standalone 1-page — all key metrics + 1-page thesis)
  4.  Business Overview    (SEC 10-K §1 via RAG)
  5.  Industry & Competitive Position
  6.  AI Analysis          (Kronos heatmap + TimesFM fan chart + AI model attribution)
  7.  Financial Analysis   (3-year historical table + AI forecast)
  8.  DCF Valuation        (WACC=9%, TGR=3%, TV%, data timestamp)
  9.  Sensitivity Analysis
  10. Risk Factors         (SEC 10-K §1A via RAG)
  11. Management & Governance
  12. ESG Considerations   (ENAM-style table)
  13. Investment Thesis & Rating
  14. Appendix — Source Attribution Footnotes + Data Table
"""

from pathlib import Path
from docx import Document
from docx.shared import Pt, Cm, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

OUTPUT_PATH = Path("templates/investment_memo.docx")

# ---------------------------------------------------------------------------
# Colour palette (RGB)
# ---------------------------------------------------------------------------
DARK_BLUE  = RGBColor(0x1F, 0x38, 0x64)
MID_BLUE   = RGBColor(0x2E, 0x75, 0xB6)
ORANGE     = RGBColor(0xED, 0x7D, 0x31)
GREY_DARK  = RGBColor(0x59, 0x59, 0x59)
GREY_LIGHT = RGBColor(0xF2, 0xF2, 0xF2)
WHITE      = RGBColor(0xFF, 0xFF, 0xFF)
GREEN      = RGBColor(0x27, 0x62, 0x21)
RED        = RGBColor(0x9C, 0x00, 0x06)
AMBER      = RGBColor(0xF5, 0x7F, 0x17)


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
def _set_cell_bg(cell, hex_color: str):
    """Set table cell background colour via XML."""
    tc   = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd  = OxmlElement("w:shd")
    shd.set(qn("w:val"),   "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"),  hex_color)
    tcPr.append(shd)


def _add_run(para, text, bold=False, italic=False, size=10,
             color=None, font="Calibri"):
    run = para.add_run(text)
    run.font.name  = font
    run.font.size  = Pt(size)
    run.bold       = bold
    run.italic     = italic
    if color:
        run.font.color.rgb = color
    return run


def _section_heading(doc, text, level=1):
    """Add a styled section heading."""
    para = doc.add_paragraph()
    para.paragraph_format.space_before = Pt(14)
    para.paragraph_format.space_after  = Pt(4)
    run = para.add_run(text.upper())
    run.font.name  = "Calibri"
    run.font.size  = Pt(12 if level == 1 else 10)
    run.bold       = True
    run.font.color.rgb = DARK_BLUE if level == 1 else MID_BLUE

    if level == 1:
        pPr  = para._p.get_or_add_pPr()
        pBdr = OxmlElement("w:pBdr")
        bottom = OxmlElement("w:bottom")
        bottom.set(qn("w:val"),   "single")
        bottom.set(qn("w:sz"),    "6")
        bottom.set(qn("w:space"), "1")
        bottom.set(qn("w:color"), "2E75B6")
        pBdr.append(bottom)
        pPr.append(pBdr)
    return para


def _body_para(doc, text, italic=False, color=None, size=10, indent=False):
    para = doc.add_paragraph()
    para.paragraph_format.space_before = Pt(2)
    para.paragraph_format.space_after  = Pt(4)
    if indent:
        para.paragraph_format.left_indent = Cm(0.5)
    _add_run(para, text, italic=italic, size=size, color=color)
    return para


def _placeholder(doc, key, label=""):
    """Write a {{placeholder}} as a visually distinct run."""
    para = doc.add_paragraph()
    para.paragraph_format.space_before = Pt(2)
    para.paragraph_format.space_after  = Pt(2)
    if label:
        _add_run(para, f"{label}: ", bold=True, size=10)
    _add_run(para, f"{{{{{key}}}}}", bold=False, size=10, color=MID_BLUE, italic=True)
    return para


def _key_metric_table(doc, rows):
    table = doc.add_table(rows=len(rows), cols=2)
    table.style = "Table Grid"
    for i, (label, value) in enumerate(rows):
        bg = "D6E4F0" if i % 2 == 0 else "FFFFFF"
        lc = table.cell(i, 0)
        vc = table.cell(i, 1)
        _set_cell_bg(lc, bg)
        _set_cell_bg(vc, bg)
        lc.text = label
        vc.text = value
        for cell in (lc, vc):
            cell.paragraphs[0].runs[0].font.name = "Calibri"
            cell.paragraphs[0].runs[0].font.size = Pt(10)
        lc.paragraphs[0].runs[0].bold = True
        vc.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    return table


def _page_break(doc):
    doc.add_page_break()


def _rating_badge_color(rating_placeholder: str) -> str:
    """Return hex color for rating badge — determined at fill time by pipeline."""
    # Template uses {{rating}} placeholder, pipeline replaces with BUY/HOLD/SELL
    # Badge color is encoded as hex in the table cell background
    # Default to MID_BLUE; pipeline will override based on dcf['rating']
    return "2E75B6"  # overridden in run_report.py


# ---------------------------------------------------------------------------
# Section builders
# ---------------------------------------------------------------------------
def _cover_page(doc):
    """Section 1 — Cover Page with color-coded rating badge."""
    doc.add_paragraph()

    # Firm name
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _add_run(p, "TAURIC RESEARCH", bold=True, size=22, color=DARK_BLUE)

    p2 = doc.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _add_run(p2, "Equity Research  |  Investment Memorandum", size=12, color=GREY_DARK)

    doc.add_paragraph()
    doc.add_paragraph()

    # Company + ticker
    p3 = doc.add_paragraph()
    p3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _add_run(p3, "{{company_name}}", bold=True, size=28, color=DARK_BLUE)

    p4 = doc.add_paragraph()
    p4.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _add_run(p4, "({{ticker}})", bold=True, size=18, color=MID_BLUE)

    doc.add_paragraph()

    # COLOR-CODED RATING BADGE (3-column table)
    # Colors: BUY=276221(green), HOLD=F57F17(amber), SELL=9C0006(red)
    # Pipeline replaces {{rating_bg_color}} by rebuilding this table
    tbl = doc.add_table(rows=2, cols=3)

    # Row 0: labels
    for cell, (label, color_hex) in zip(tbl.row_cells(0), [
        ("RATING",        "1F3864"),
        ("PRICE TARGET",  "2E75B6"),
        ("CURRENT PRICE", "ED7D31"),
    ]):
        _set_cell_bg(cell, color_hex)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        lp = cell.paragraphs[0]
        lp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        lp.paragraph_format.space_before = Pt(4)
        _add_run(lp, label, bold=False, size=8, color=WHITE)

    # Row 1: values — {{rating_badge_color}} tells pipeline which hex to apply
    for cell, (ph, color_hex) in zip(tbl.row_cells(1), [
        ("{{rating}}",       "{{rating_badge_hex}}"),   # pipeline replaces the cell bg
        ("{{price_target}}", "2E75B6"),
        ("{{current_price}}","ED7D31"),
    ]):
        _set_cell_bg(cell, "2E75B6")  # default; overridden by pipeline
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        lp = cell.paragraphs[0]
        lp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        lp.paragraph_format.space_before = Pt(4)
        lp.paragraph_format.space_after  = Pt(4)
        _add_run(lp, ph, bold=True, size=16, color=WHITE)

    doc.add_paragraph()

    # Metadata
    meta = [
        ("Date of Publication", "{{report_date}}"),
        ("Analyst",             "{{analyst}}"),
        ("Sector",              "{{sector}}"),
        ("Market Cap",          "{{market_cap}}"),
        ("Data As Of",          "{{data_timestamp}}"),
    ]
    for label, ph in meta:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _add_run(p, f"{label}: ", bold=True, size=10, color=GREY_DARK)
        _add_run(p, ph, size=10, color=MID_BLUE, italic=True)

    _page_break(doc)


def _disclaimer(doc):
    """Section 2 — Disclaimer."""
    _section_heading(doc, "2. Disclaimer")
    _body_para(doc,
        "This report has been prepared by Tauric Research for informational and educational purposes only. "
        "It does not constitute investment advice, a solicitation to buy or sell any security, or a recommendation "
        "of any kind. Past performance is not indicative of future results. "
        "All financial projections are based on publicly available data and modelling assumptions that may prove incorrect. "
        "Tauric Research is not a registered investment adviser. Readers should conduct their own due diligence "
        "and consult a qualified financial adviser before making any investment decision.",
        italic=True, size=9, color=GREY_DARK)
    _page_break(doc)


def _exec_summary(doc):
    """
    Section 3 — Executive Summary (STANDALONE 1-PAGE).
    All key metrics on this single page + standalone investment thesis paragraph.
    """
    _section_heading(doc, "3. Executive Summary")

    _body_para(doc,
        "This standalone executive summary is designed to serve as a complete 1-page briefing. "
        "All critical valuation metrics, the investment rating, and the core thesis are presented below.",
        size=9, color=GREY_DARK, italic=True)

    _key_metric_table(doc, [
        ("Ticker",                  "{{ticker}}"),
        ("Company",                 "{{company_name}}"),
        ("Rating",                  "{{rating}}"),
        ("Price Target ($)",        "{{price_target}}"),
        ("Current Price ($)",       "{{current_price}}"),
        ("Upside / (Downside)",     "{{upside_pct}}"),
        ("Market Cap ($M)",         "{{market_cap}}"),
        ("Revenue TTM ($M)",        "{{revenue_ttm}}"),
        ("FCF TTM ($M)",            "{{fcf_ttm}}"),
        ("EV / Revenue",            "{{ev_revenue}}"),
        ("P/E (TTM)",               "{{pe_ttm}}"),
        ("WACC",                    "{{wacc}}"),
        ("Terminal Value %",        "{{terminal_value_pct}}"),
        ("Margin of Safety",        "{{margin_of_safety}}"),
        ("Data As Of",              "{{data_timestamp}}"),
    ])

    doc.add_paragraph()
    _body_para(doc, "Investment Thesis (1-page standalone):")
    _placeholder(doc, "executive_summary")

    _page_break(doc)


def _business_overview(doc):
    """Section 4 — Business Overview (sourced from SEC 10-K §1 via RAG)."""
    _section_heading(doc, "4. Business Overview")
    _placeholder(doc, "business_overview",
                 label="Source: SEC 10-K (§1 Business) | ChromaDB RAG | LLM synthesis")
    _body_para(doc, "Key Products & Services:")
    _placeholder(doc, "products_services")
    _body_para(doc, "Revenue Segments:")
    _placeholder(doc, "revenue_segments")


def _industry(doc):
    """Section 5 — Industry & Competitive Position."""
    _section_heading(doc, "5. Industry & Competitive Position")
    _placeholder(doc, "industry_analysis")
    _body_para(doc, "Key Competitors:")
    _placeholder(doc, "competitors")
    _body_para(doc, "Competitive Moat:")
    _placeholder(doc, "competitive_moat")


def _ai_analysis(doc):
    """
    Section 6 — AI Analysis (NEW — fixes AAPL deal-breaker #3: No AI).

    Contains:
      - Kronos Factor Correlation Heatmap (PNG embedded at {{kronos_heatmap_img}})
      - TimesFM Price Fan Chart (PNG embedded at {{timesfm_chart_img}})
      - AI model attribution table
      - LLM-generated AI narrative
    """
    _section_heading(doc, "6. AI Analysis — Kronos & TimesFM")

    _body_para(doc,
        "The following analysis was generated by the Tauric Kronos AI engine (v1.0) using the "
        "Qwen2.5 large language model via local Ollama inference. "
        "Factor correlations are computed using DCF inputs. "
        "Price fan chart projections are derived from TimesFM-style confidence intervals.",
        size=9, color=GREY_DARK, italic=True)

    # AI model attribution
    _key_metric_table(doc, [
        ("AI Model (Primary)",    "{{ai_model}}"),
        ("AI Confidence Score",   "{{ai_confidence}}"),
        ("Routing Tier",          "{{ai_tier}}"),
        ("Inference Latency",     "{{ai_latency_ms}}ms"),
        ("Estimated Cost",        "{{report_cost_usd}}"),
        ("SEC RAG Coverage",      "10-K + 10-Q + 8-K + XBRL"),
    ])

    doc.add_paragraph()

    # Kronos Heatmap
    _section_heading(doc, "6.1 Kronos Factor Correlation Heatmap", level=2)
    _body_para(doc,
        "The heatmap below shows Kronos factor correlations for {{ticker}}. "
        "Green = positive correlation, Red = negative correlation. "
        "The factor scorecard (right panel) rates each input on a 0–10 scale.",
        size=9, color=GREY_DARK, italic=True)
    _placeholder(doc, "kronos_heatmap_img",
                 label="[Kronos Heatmap PNG — auto-embedded by pipeline]")

    # TimesFM Fan Chart
    _section_heading(doc, "6.2 TimesFM Price Fan Chart", level=2)
    _body_para(doc,
        "The fan chart below shows the 12-month forward price distribution for {{ticker}}. "
        "Solid line = historical price. Shaded bands = bull/base/bear confidence intervals. "
        "Orange dotted line = DCF intrinsic value target.",
        size=9, color=GREY_DARK, italic=True)
    _placeholder(doc, "timesfm_chart_img",
                 label="[TimesFM Fan Chart PNG — auto-embedded by pipeline]")

    # LLM AI commentary
    _section_heading(doc, "6.3 AI-Generated Analysis", level=2)
    _placeholder(doc, "ai_analysis_text",
                 label="Source: Qwen2.5 via Ollama | SEC 10-K/Q/8-K RAG context")

    _page_break(doc)


def _financial_analysis(doc):
    """Section 7 — Financial Analysis (3-year historical table + AI forecast)."""
    _section_heading(doc, "7. Financial Analysis")

    headers = ["Metric ($M)", "{{year_1}}", "{{year_2}}", "{{year_3}} (TTM)"]
    rows = [
        ("Revenue",           "{{rev_y1}}",  "{{rev_y2}}",  "{{rev_y3}}"),
        ("Revenue Growth %",  "{{rev_g1}}",  "{{rev_g2}}",  "{{rev_g3}}"),
        ("Gross Profit",      "{{gp_y1}}",   "{{gp_y2}}",   "{{gp_y3}}"),
        ("Gross Margin %",    "{{gm_y1}}",   "{{gm_y2}}",   "{{gm_y3}}"),
        ("EBIT",              "{{ebit_y1}}", "{{ebit_y2}}", "{{ebit_y3}}"),
        ("EBIT Margin %",     "{{em_y1}}",   "{{em_y2}}",   "{{em_y3}}"),
        ("Net Income",        "{{ni_y1}}",   "{{ni_y2}}",   "{{ni_y3}}"),
        ("FCF",               "{{fcf_y1}}",  "{{fcf_y2}}",  "{{fcf_y3}}"),
        ("Net Debt / (Cash)", "{{nd_y1}}",   "{{nd_y2}}",   "{{nd_y3}}"),
    ]

    tbl = doc.add_table(rows=1 + len(rows), cols=4)
    tbl.style = "Table Grid"

    for col, hdr in enumerate(headers):
        cell = tbl.cell(0, col)
        _set_cell_bg(cell, "2E75B6")
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _add_run(p, hdr, bold=True, size=9, color=WHITE)

    for i, (label, *values) in enumerate(rows):
        bg = "D6E4F0" if i % 2 == 0 else "FFFFFF"
        tbl.cell(i + 1, 0).text = label
        tbl.cell(i + 1, 0).paragraphs[0].runs[0].font.size = Pt(9)
        tbl.cell(i + 1, 0).paragraphs[0].runs[0].bold = True
        for j, val in enumerate(values):
            cell = tbl.cell(i + 1, j + 1)
            _set_cell_bg(cell, bg)
            cell.text = val
            cell.paragraphs[0].runs[0].font.size = Pt(9)
            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT

    doc.add_paragraph()
    _body_para(doc, "Management Commentary:")
    _placeholder(doc, "financial_commentary")
    _body_para(doc, "AI Forecast (Kronos/TimesFM):")
    _placeholder(doc, "forecast_commentary", label="AI Forecast")


def _dcf_valuation(doc):
    """Section 8 — DCF Valuation (fixed: WACC=9%, TGR=3%, TV%, data timestamp)."""
    _section_heading(doc, "8. DCF Valuation")
    _body_para(doc,
        "Valuation is based on a 10-year Damodaran DCF model with three-stage growth, "
        "WACC fixed at 9% (per spec), terminal growth rate at 3%, and Gordon Growth terminal value. "
        "Terminal value represents approximately {{terminal_value_pct}} of total DCF enterprise value "
        "(target range: 55–75%). Full model: see accompanying Excel file (dcf_model.xlsx).",
        size=9, color=GREY_DARK, italic=True)

    _key_metric_table(doc, [
        ("WACC (Fixed)",                   "{{wacc}}"),
        ("Stage 1 Growth (Yr 1–5)",        "{{stage1_growth}}"),
        ("Stage 2 Growth (Yr 6–10)",       "{{stage2_growth}}"),
        ("Terminal Growth Rate",           "{{terminal_growth}}"),
        ("Risk-Free Rate",                 "{{risk_free_rate}}"),
        ("Terminal Value % of Total DCF",  "{{terminal_value_pct}}"),
        ("Enterprise Value ($M)",          "{{ev}}"),
        ("Equity Value ($M)",              "{{equity_value}}"),
        ("Intrinsic Value / Share",        "{{intrinsic_value}}"),
        ("Current Price",                  "{{current_price}}"),
        ("Margin of Safety",               "{{margin_of_safety}}"),
        ("Data Timestamp (freshness)",     "{{data_timestamp}}"),
    ])

    doc.add_paragraph()
    _placeholder(doc, "dcf_commentary", label="Valuation Commentary")

    p = doc.add_paragraph()
    _add_run(p, "Damodaran Validation:  ", bold=True, size=9)
    _add_run(p, "{{damodaran_rule1}}  |  {{damodaran_rule2}}  |  {{damodaran_rule3}}",
             size=9, color=MID_BLUE, italic=True)


def _sensitivity(doc):
    """Section 9 — Sensitivity Analysis."""
    _section_heading(doc, "9. Sensitivity Analysis")
    _body_para(doc,
        "The table below shows the implied price target across a range of WACC and terminal "
        "growth assumptions. Base case (WACC=9%, TGR=3%) is highlighted in yellow. "
        "See dcf_model.xlsx → Sensitivity Analysis sheet for the full 5×5 grid.",
        size=9, color=GREY_DARK, italic=True)
    _placeholder(doc, "sensitivity_table",
                 label="Sensitivity grid (5×5 — auto-generated by pipeline)")


def _risk_factors(doc):
    """Section 10 — Risk Factors (sourced from SEC 10-K §1A via RAG)."""
    _section_heading(doc, "10. Risk Factors")
    _body_para(doc,
        "The following risks are sourced directly from the company's most recent SEC 10-K filing "
        "(Item 1A — Risk Factors) via semantic search with ChromaDB.",
        size=9, color=GREY_DARK, italic=True)
    _placeholder(doc, "risk_factors",
                 label="Source: SEC 10-K Item 1A | ChromaDB RAG | Confidence: {{rag_confidence}}")
    _placeholder(doc, "additional_risks",
                 label="Analyst-identified incremental risks")


def _management(doc):
    """Section 11 — Management & Governance."""
    _section_heading(doc, "11. Management & Governance")
    _placeholder(doc, "management_overview")
    _body_para(doc, "Key Leadership:")
    _placeholder(doc, "key_leadership")
    _body_para(doc, "Compensation & Alignment:")
    _placeholder(doc, "compensation_overview")


def _esg(doc):
    """
    Section 12 — ESG Considerations (ENAM-style expanded table).
    Environmental, Social, Governance, Carbon Footprint, Board Diversity, ESG Risk Rating.
    """
    _section_heading(doc, "12. ESG Considerations")
    _body_para(doc,
        "ESG data sourced from SEC 10-K sustainability disclosures and public company filings. "
        "Scored against ENAM fund requirements.",
        size=9, color=GREY_DARK, italic=True)

    _placeholder(doc, "esg_overview",
                 label="Environmental, Social & Governance executive summary")

    # ENAM-style expanded ESG table
    _key_metric_table(doc, [
        ("Overall ESG Score",           "{{esg_score}}"),
        ("ESG Risk Rating",             "{{esg_risk_rating}}"),
        ("Environmental Score",         "{{esg_environmental}}"),
        ("  Carbon Footprint (Scope 1+2)", "{{esg_carbon}}"),
        ("  Renewable Energy %",        "{{esg_renewable_pct}}"),
        ("Social Score",                "{{esg_social}}"),
        ("  Board Diversity %",         "{{esg_board_diversity}}"),
        ("  Employee Retention Rate",   "{{esg_retention}}"),
        ("Governance Score",            "{{esg_governance}}"),
        ("  Independent Directors %",   "{{esg_ind_directors}}"),
        ("  CEO Pay Ratio",             "{{esg_ceo_pay_ratio}}"),
        ("Key ESG Risks",               "{{esg_risks}}"),
        ("ENAM Compliance",             "{{enam_compliance}}"),
    ])

    doc.add_paragraph()
    _body_para(doc, "ESG Risk Narrative:")
    _placeholder(doc, "esg_risks", label="Source: SEC 10-K Sustainability Disclosures")


def _investment_thesis(doc):
    """Section 13 — Investment Thesis & Rating."""
    _section_heading(doc, "13. Investment Thesis & Rating")

    # Rating banner (2-column)
    tbl = doc.add_table(rows=1, cols=2)
    lc = tbl.cell(0, 0)
    rc = tbl.cell(0, 1)
    _set_cell_bg(lc, "1F3864")
    _set_cell_bg(rc, "2E75B6")

    lp = lc.paragraphs[0]
    lp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _add_run(lp, "RATING\n", size=9, color=WHITE)
    _add_run(lp, "{{rating}}", bold=True, size=20, color=WHITE)

    rp = rc.paragraphs[0]
    rp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _add_run(rp, "12-MONTH PRICE TARGET\n", size=9, color=WHITE)
    _add_run(rp, "{{price_target}}", bold=True, size=20, color=WHITE)

    doc.add_paragraph()
    _body_para(doc, "Bull Case:")
    _placeholder(doc, "bull_case")
    _body_para(doc, "Base Case:")
    _placeholder(doc, "base_case")
    _body_para(doc, "Bear Case:")
    _placeholder(doc, "bear_case")
    _body_para(doc, "Investment Thesis:")
    _placeholder(doc, "investment_thesis")


def _appendix(doc):
    """
    Section 14 — Appendix: Source Attribution Footnotes + Key Data Table.
    Fixes AAPL deal-breaker: source attribution.
    """
    _page_break(doc)
    _section_heading(doc, "Appendix — Source Attribution & Key Financial Data")

    # Source attribution footnotes
    _section_heading(doc, "Data Sources & Attribution", level=2)

    sources = [
        ("[1] Market Data",    "yfinance (Yahoo Finance API) — live prices, financials, ratios"),
        ("[2] SEC Filings",    "SEC EDGAR — 10-K (Annual), 10-Q (Quarterly), 8-K (Material Events)"),
        ("[3] XBRL Data",     "SEC EDGAR XBRL API (data.sec.gov/api/xbrl/companyfacts)"),
        ("[4] RAG Engine",    "ChromaDB + nomic-embed-text (Ollama) — semantic search over SEC filings"),
        ("[5] LLM Analysis",  "Ollama/Qwen2.5-coder (primary) — local inference, no data sent to cloud"),
        ("[6] DCF Model",     "Damodaran 3-stage DCF — WACC=9% (fixed), Terminal Growth=3% (fixed)"),
        ("[7] AI Charts",     "Kronos v1.0 heatmap + TimesFM-style fan chart — Tauric Research"),
        ("[8] ESG Data",      "SEC 10-K sustainability disclosures + public ESG databases"),
        ("[9] Report Engine", "Tauric Research Automated Pipeline v2.0 — python-docx, openpyxl, reportlab"),
    ]

    for ref, description in sources:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after  = Pt(1)
        _add_run(p, f"{ref}:  ", bold=True, size=9, color=DARK_BLUE)
        _add_run(p, description, size=9, color=GREY_DARK)

    _placeholder(doc, "source_footnotes",
                 label="Additional footnotes (auto-generated by pipeline)")

    doc.add_paragraph()

    # Report cost transparency
    _body_para(doc, "Report Generation Cost:")
    _placeholder(doc, "report_cost_usd", label="Total LLM API cost for this report")

    doc.add_paragraph()

    # Key Data Table
    _section_heading(doc, "Key Financial Data", level=2)
    _body_para(doc, "All figures in USD millions unless otherwise noted. Source: yfinance / SEC EDGAR.",
               size=8, color=GREY_DARK, italic=True)
    _placeholder(doc, "appendix_data_table",
                 label="Full raw data table (auto-generated by pipeline)")

    doc.add_paragraph()
    _body_para(doc,
        "Forecast assumptions based on Aswath Damodaran's DCF framework "
        "(pages.stern.nyu.edu/~adamodar). "
        "Report generated automatically by Tauric Research Pipeline v2.0. "
        "AI analysis performed locally using Ollama — no proprietary data transmitted externally.",
        size=8, color=GREY_DARK, italic=True)


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
def build_word_template():
    print("Building Word investment memo template...")
    doc = Document()

    for section in doc.sections:
        section.top_margin    = Cm(2.0)
        section.bottom_margin = Cm(2.0)
        section.left_margin   = Cm(2.5)
        section.right_margin  = Cm(2.5)

    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(10)

    _cover_page(doc)
    _disclaimer(doc)
    _exec_summary(doc)       # Standalone 1-page (page break after)
    _business_overview(doc)
    _industry(doc)
    _page_break(doc)
    _ai_analysis(doc)        # NEW: Kronos + TimesFM (page break after)
    _financial_analysis(doc)
    _page_break(doc)
    _dcf_valuation(doc)
    _page_break(doc)
    _sensitivity(doc)
    _risk_factors(doc)
    _page_break(doc)
    _management(doc)
    _esg(doc)                # Expanded ENAM ESG table
    _page_break(doc)
    _investment_thesis(doc)
    _appendix(doc)           # Source attribution footnotes

    OUTPUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUTPUT_PATH)
    print(f"Saved → {OUTPUT_PATH.resolve()}")


if __name__ == "__main__":
    build_word_template()
