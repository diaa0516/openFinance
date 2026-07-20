"""
templates/build_word_template.py
---------------------------------
Generates investment_memo.docx — a 10-section professional Word investment memo.

All company-specific data is written as {{placeholder}} tokens.
Step 5's pipeline will find-and-replace these with real values.

Sections:
  1.  Cover Page
  2.  Disclaimer
  3.  Executive Summary
  4.  Business Overview
  5.  Industry & Competitive Position
  6.  Financial Analysis  (3-year historical table)
  7.  DCF Valuation
  8.  Sensitivity Analysis
  9.  Risk Factors         (populated from SEC RAG in Step 4)
  10. Management & Governance
  11. ESG Considerations
  12. Investment Thesis & Rating
  13. Appendix — Key Data Table

Run:  .\\venv\\Scripts\\python templates\\build_word_template.py
"""

from pathlib import Path
from docx import Document
from docx.shared import Pt, Cm, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import copy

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


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
def _set_cell_bg(cell, hex_color: str):
    """Set table cell background colour via XML."""
    tc   = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd  = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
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
    """Add a styled section heading (not using built-in Heading styles to keep it portable)."""
    para = doc.add_paragraph()
    para.paragraph_format.space_before = Pt(14)
    para.paragraph_format.space_after  = Pt(4)
    run = para.add_run(text.upper())
    run.font.name  = "Calibri"
    run.font.size  = Pt(12 if level == 1 else 10)
    run.bold       = True
    run.font.color.rgb = DARK_BLUE if level == 1 else MID_BLUE

    # Bottom border for level-1 headings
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
    """Write a {{placeholder}} as a visually distinct run so it's easy to find."""
    para = doc.add_paragraph()
    para.paragraph_format.space_before = Pt(2)
    para.paragraph_format.space_after  = Pt(2)
    if label:
        _add_run(para, f"{label}: ", bold=True, size=10)
    _add_run(para, f"{{{{{key}}}}}", bold=False, size=10, color=MID_BLUE, italic=True)
    return para


def _key_metric_table(doc, rows):
    """
    Build a two-column key metrics table.
    rows = [("Label", "{{placeholder}}"), ...]
    """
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


# ---------------------------------------------------------------------------
# Section builders
# ---------------------------------------------------------------------------
def _cover_page(doc):
    """Section 1 — Cover Page."""
    doc.add_paragraph()  # top spacing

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

    # Rating box (table for visual styling)
    tbl = doc.add_table(rows=1, cols=3)
    for cell, (label, ph, color_hex) in zip(tbl.row_cells(0), [
        ("RATING",       "{{rating}}",       "1F3864"),
        ("PRICE TARGET", "{{price_target}}", "2E75B6"),
        ("CURRENT PRICE","{{current_price}}","ED7D31"),
    ]):
        _set_cell_bg(cell, color_hex)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        lp = cell.paragraphs[0]
        lp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        lp.paragraph_format.space_before = Pt(6)
        _add_run(lp, f"{label}\n", bold=False, size=8, color=WHITE)
        _add_run(lp, ph, bold=True, size=16, color=WHITE)
        lp.paragraph_format.space_after = Pt(6)

    doc.add_paragraph()

    # Metadata
    meta = [
        ("Date of Publication", "{{report_date}}"),
        ("Analyst",             "{{analyst}}"),
        ("Sector",              "{{sector}}"),
        ("Market Cap",          "{{market_cap}}"),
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
    """Section 3 — Executive Summary."""
    _section_heading(doc, "3. Executive Summary")

    _key_metric_table(doc, [
        ("Ticker",           "{{ticker}}"),
        ("Rating",           "{{rating}}"),
        ("Price Target ($)", "{{price_target}}"),
        ("Current Price ($)","{{current_price}}"),
        ("Upside / (Downside)", "{{upside_pct}}"),
        ("Market Cap ($M)",  "{{market_cap}}"),
        ("Revenue TTM ($M)", "{{revenue_ttm}}"),
        ("FCF TTM ($M)",     "{{fcf_ttm}}"),
        ("EV / Revenue",     "{{ev_revenue}}"),
        ("P/E (TTM)",        "{{pe_ttm}}"),
    ])

    doc.add_paragraph()
    _body_para(doc, "Investment Thesis Summary:")
    _placeholder(doc, "executive_summary")


def _business_overview(doc):
    """Section 4 — Business Overview."""
    _section_heading(doc, "4. Business Overview")
    _placeholder(doc, "business_overview",
                 label="Source: SEC 10-K (§1 Business) via RAG + LLM synthesis")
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


def _financial_analysis(doc):
    """Section 6 — Financial Analysis (3-year historical table)."""
    _section_heading(doc, "6. Financial Analysis")

    # Historical table
    headers = ["Metric ($M)", "{{year_1}}", "{{year_2}}", "{{year_3}} (TTM)"]
    rows = [
        ("Revenue",           "{{rev_y1}}",  "{{rev_y2}}",  "{{rev_y3}}"),
        ("Revenue Growth %",  "{{rev_g1}}", "{{rev_g2}}", "{{rev_g3}}"),
        ("Gross Profit",      "{{gp_y1}}",   "{{gp_y2}}",   "{{gp_y3}}"),
        ("Gross Margin %",    "{{gm_y1}}",  "{{gm_y2}}",  "{{gm_y3}}"),
        ("EBIT",              "{{ebit_y1}}", "{{ebit_y2}}", "{{ebit_y3}}"),
        ("EBIT Margin %",     "{{em_y1}}",  "{{em_y2}}",  "{{em_y3}}"),
        ("Net Income",        "{{ni_y1}}",   "{{ni_y2}}",   "{{ni_y3}}"),
        ("FCF",               "{{fcf_y1}}",  "{{fcf_y2}}",  "{{fcf_y3}}"),
        ("Net Debt / (Cash)", "{{nd_y1}}",   "{{nd_y2}}",   "{{nd_y3}}"),
    ]

    tbl = doc.add_table(rows=1 + len(rows), cols=4)
    tbl.style = "Table Grid"

    # Header row
    for col, hdr in enumerate(headers):
        cell = tbl.cell(0, col)
        _set_cell_bg(cell, "2E75B6")
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _add_run(p, hdr, bold=True, size=9, color=WHITE)

    # Data rows
    for i, (label, *values) in enumerate(rows):
        bg = "D6E4F0" if i % 2 == 0 else "FFFFFF"
        tbl.cell(i+1, 0).text = label
        tbl.cell(i+1, 0).paragraphs[0].runs[0].font.size = Pt(9)
        tbl.cell(i+1, 0).paragraphs[0].runs[0].bold = True
        for j, val in enumerate(values):
            cell = tbl.cell(i+1, j+1)
            _set_cell_bg(cell, bg)
            cell.text = val
            cell.paragraphs[0].runs[0].font.size = Pt(9)
            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT

    doc.add_paragraph()
    _body_para(doc, "Management Commentary on Financials:")
    _placeholder(doc, "financial_commentary")
    _body_para(doc, "AI Forecast (Kronos/TimesFM):")
    _placeholder(doc, "forecast_commentary", label="Step 6 Placeholder")


def _dcf_valuation(doc):
    """Section 7 — DCF Valuation."""
    _section_heading(doc, "7. DCF Valuation")
    _body_para(doc,
        "Valuation is based on a 10-year discounted cash flow model using Damodaran's methodology "
        "(three-stage growth, CAPM-derived cost of equity, Gordon Growth terminal value). "
        "Full model available in the accompanying Excel file (dcf_model.xlsx).",
        size=9, color=GREY_DARK, italic=True)

    _key_metric_table(doc, [
        ("WACC",                   "{{wacc}}"),
        ("Stage 1 Growth (Yr 1–5)","{{stage1_growth}}"),
        ("Stage 2 Growth (Yr 6–10)","{{stage2_growth}}"),
        ("Terminal Growth Rate",   "{{terminal_growth}}"),
        ("Risk-Free Rate",         "{{risk_free_rate}}"),
        ("Enterprise Value ($M)",  "{{ev}}"),
        ("Equity Value ($M)",      "{{equity_value}}"),
        ("Intrinsic Value / Share","{{intrinsic_value}}"),
        ("Current Price",          "{{current_price}}"),
        ("Margin of Safety",       "{{margin_of_safety}}"),
    ])

    doc.add_paragraph()
    _placeholder(doc, "dcf_commentary",
                 label="Valuation Commentary")

    # Damodaran rules flag
    p = doc.add_paragraph()
    _add_run(p, "Validation Checks (Damodaran Rules):  ", bold=True, size=9)
    _add_run(p, "{{damodaran_rule1}}  |  {{damodaran_rule2}}  |  {{damodaran_rule3}}",
             size=9, color=MID_BLUE, italic=True)


def _sensitivity(doc):
    """Section 8 — Sensitivity Analysis."""
    _section_heading(doc, "8. Sensitivity Analysis")
    _body_para(doc,
        "The table below shows the implied price target across a range of WACC and terminal growth assumptions. "
        "Base case highlighted. See dcf_model.xlsx → Sensitivity sheet for full grid.",
        size=9, color=GREY_DARK, italic=True)
    _placeholder(doc, "sensitivity_table",
                 label="Sensitivity grid (5×5 — auto-generated by pipeline)")


def _risk_factors(doc):
    """Section 9 — Risk Factors (sourced from SEC 10-K via RAG)."""
    _section_heading(doc, "9. Risk Factors")
    _body_para(doc,
        "The following risks are sourced directly from the company's most recent SEC 10-K filing "
        "(Item 1A — Risk Factors) via semantic search.",
        size=9, color=GREY_DARK, italic=True)
    _placeholder(doc, "risk_factors",
                 label="Source: SEC 10-K Item 1A via ChromaDB RAG")
    _placeholder(doc, "additional_risks",
                 label="Analyst-identified incremental risks")


def _management(doc):
    """Section 10 — Management & Governance."""
    _section_heading(doc, "10. Management & Governance")
    _placeholder(doc, "management_overview")
    _body_para(doc, "Key Leadership:")
    _placeholder(doc, "key_leadership")
    _body_para(doc, "Compensation & Alignment:")
    _placeholder(doc, "compensation_overview")


def _esg(doc):
    """Section 11 — ESG Considerations."""
    _section_heading(doc, "11. ESG Considerations")
    _placeholder(doc, "esg_overview",
                 label="Environmental, Social & Governance summary")
    _key_metric_table(doc, [
        ("ESG Score",        "{{esg_score}}"),
        ("Environmental",    "{{esg_environmental}}"),
        ("Social",           "{{esg_social}}"),
        ("Governance",       "{{esg_governance}}"),
        ("Key ESG Risks",    "{{esg_risks}}"),
    ])


def _investment_thesis(doc):
    """Section 12 — Investment Thesis & Rating."""
    _section_heading(doc, "12. Investment Thesis & Rating")

    # Rating banner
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
    """Section 13 — Appendix: Key Data Table."""
    _page_break(doc)
    _section_heading(doc, "Appendix — Key Financial Data")
    _body_para(doc, "All figures in USD millions unless otherwise noted. Source: yfinance / SEC EDGAR.",
               size=8, color=GREY_DARK, italic=True)
    _placeholder(doc, "appendix_data_table",
                 label="Full raw data table (auto-generated by pipeline)")

    doc.add_paragraph()
    _body_para(doc,
        "Forecast assumptions based on Aswath Damodaran's DCF framework "
        "(pages.stern.nyu.edu/~adamodar). "
        "Report generated automatically by Tauric Research pipeline v1.0.",
        size=8, color=GREY_DARK, italic=True)


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
def build_word_template():
    print("Building Word investment memo template...")
    doc = Document()

    # Page margins
    for section in doc.sections:
        section.top_margin    = Cm(2.0)
        section.bottom_margin = Cm(2.0)
        section.left_margin   = Cm(2.5)
        section.right_margin  = Cm(2.5)

    # Set default font
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(10)

    _cover_page(doc)
    _disclaimer(doc)
    _exec_summary(doc)
    _page_break(doc)
    _business_overview(doc)
    _industry(doc)
    _page_break(doc)
    _financial_analysis(doc)
    _page_break(doc)
    _dcf_valuation(doc)
    _page_break(doc)
    _sensitivity(doc)
    _risk_factors(doc)
    _page_break(doc)
    _management(doc)
    _esg(doc)
    _page_break(doc)
    _investment_thesis(doc)
    _appendix(doc)

    OUTPUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUTPUT_PATH)
    print(f"Saved -> {OUTPUT_PATH.resolve()}")

    # Count sections as a quick sanity check
    sections = [p.text for p in doc.paragraphs if p.text.isupper() and len(p.text) > 3]
    print(f"Section headings found: {len(sections)}")


if __name__ == "__main__":
    build_word_template()
