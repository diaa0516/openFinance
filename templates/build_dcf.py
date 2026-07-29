"""
templates/build_dcf.py
----------------------
Generates dcf_model.xlsx — a 7-sheet professional Excel DCF model.

Sheet layout (matching spec):
  1. Dashboard          — KPI tiles: EV, intrinsic value, MOS, rating badge
  2. Assumptions        — ALL blue-highlighted user-input cells (WACC, growth, tax rate)
  3. Income Statement   — 4-year historical + 5-year forecast
  4. Balance Sheet      — key balance sheet items (4 years)
  5. Cash Flow          — FCF bridge (4 years)
  6. DCF Valuation      — Gordon growth, TV calculation, equity bridge, price target
  7. Sensitivity Analysis — 5×5 WACC × Terminal Growth Rate grid

Colour coding:
  Blue fill  = user input cell (editable)
  Grey fill  = formula / calculated cell (read-only)
  Dark blue  = section headers (white text)

Run:  .\\venv\\Scripts\\python templates\\build_dcf.py
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side,
)
from openpyxl.formatting.rule import FormulaRule
from openpyxl.utils import get_column_letter

OUTPUT_PATH = Path("templates/dcf_model.xlsx")

# ---------------------------------------------------------------------------
# Colour palette
# ---------------------------------------------------------------------------
C_DARK_BLUE   = "1F3864"   # section headers
C_MID_BLUE    = "2E75B6"   # column headers
C_INPUT_BLUE  = "BDD7EE"   # user-input cell fill (light blue)
C_INPUT_FONT  = "1F3864"   # user-input cell font (dark blue)
C_LIGHT_BLUE  = "D6E4F0"   # alternating row tint
C_ORANGE      = "ED7D31"   # validation section
C_GREEN_FILL  = "C6EFCE"
C_GREEN_FONT  = "276221"
C_RED_FILL    = "FFC7CE"
C_RED_FONT    = "9C0006"
C_WHITE       = "FFFFFF"
C_LIGHT_GREY  = "F2F2F2"
C_CALC_FILL   = "EFEFEF"   # formula / calculated cells


# ---------------------------------------------------------------------------
# Style helpers
# ---------------------------------------------------------------------------
def _fill(hex_color: str) -> PatternFill:
    return PatternFill(start_color=hex_color, end_color=hex_color, fill_type="solid")

def _border(style: str = "thin") -> Border:
    s = Side(border_style=style, color="BFBFBF")
    return Border(left=s, right=s, top=s, bottom=s)

def _hdr_font(bold: bool = True, size: int = 11, color: str = C_WHITE) -> Font:
    return Font(name="Calibri", bold=bold, size=size, color=color)

def _body_font(bold: bool = False, size: int = 10, color: str = "000000") -> Font:
    return Font(name="Calibri", bold=bold, size=size, color=color)

def _input_font() -> Font:
    return Font(name="Calibri", bold=False, size=10, color=C_INPUT_FONT)

def _title_row(ws, row: int, text: str, merge_to_col: str = "G"):
    cell = ws.cell(row=row, column=1, value=text)
    cell.font = Font(name="Calibri", bold=True, size=11, color=C_WHITE)
    cell.fill = _fill(C_DARK_BLUE)
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 18
    last_col = openpyxl.utils.column_index_from_string(merge_to_col)
    ws.merge_cells(
        start_row=row, start_column=1, end_row=row, end_column=last_col
    )

def _col_header(ws, row: int, col: int, text: str):
    cell = ws.cell(row=row, column=col, value=text)
    cell.font = Font(name="Calibri", bold=True, size=10, color=C_WHITE)
    cell.fill = _fill(C_MID_BLUE)
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.border = _border()
    return cell

def _input_row(ws, row: int, label: str, value, note: str = "", tint: bool = False,
               fmt: str = "", col_count: int = 3):
    """Blue-highlighted input row."""
    bg = _fill(C_INPUT_BLUE)
    label_bg = _fill(C_LIGHT_GREY) if tint else None

    la = ws.cell(row=row, column=1, value=label)
    la.font = _body_font(bold=True)
    la.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    la.border = _border()
    if label_bg:
        la.fill = label_bg

    va = ws.cell(row=row, column=2, value=value)
    va.font = _input_font()
    va.fill = bg
    va.alignment = Alignment(horizontal="right", vertical="center")
    va.border = _border()
    if fmt:
        va.number_format = fmt

    if col_count >= 3:
        na = ws.cell(row=row, column=3, value=note)
        na.font = _body_font(size=9, color="595959")
        na.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        na.border = _border()

    ws.row_dimensions[row].height = 16
    return va

def _calc_row(ws, row: int, label: str, formula: str, note: str = "", tint: bool = False,
              fmt: str = "", col_count: int = 3):
    """Greyed formula / calculated row."""
    bg = _fill(C_CALC_FILL) if tint else None

    la = ws.cell(row=row, column=1, value=label)
    la.font = _body_font(bold=True)
    la.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    la.border = _border()
    if bg:
        la.fill = bg

    va = ws.cell(row=row, column=2, value=formula)
    va.font = _body_font()
    va.alignment = Alignment(horizontal="right", vertical="center")
    va.border = _border()
    if bg:
        va.fill = bg
    if fmt:
        va.number_format = fmt

    if col_count >= 3:
        na = ws.cell(row=row, column=3, value=note)
        na.font = _body_font(size=9, color="595959")
        na.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        na.border = _border()
        if bg:
            na.fill = bg

    ws.row_dimensions[row].height = 16
    return va

def _data_cell(ws, row: int, col: int, value, fmt: str = "", bold: bool = False,
               bg: str = None, align: str = "right"):
    cell = ws.cell(row=row, column=col, value=value)
    cell.font = Font(name="Calibri", bold=bold, size=10)
    cell.alignment = Alignment(horizontal=align, vertical="center")
    cell.border = _border()
    if fmt:
        cell.number_format = fmt
    if bg:
        cell.fill = _fill(bg)
    ws.row_dimensions[row].height = 16
    return cell


# ---------------------------------------------------------------------------
# Sheet 1: Dashboard
# ---------------------------------------------------------------------------
def build_dashboard(wb):
    ws = wb.create_sheet("Dashboard", 0)
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 30
    ws.column_dimensions["C"].width = 22
    ws.column_dimensions["D"].width = 2
    ws.column_dimensions["E"].width = 30
    ws.column_dimensions["F"].width = 22

    # Header
    ws.row_dimensions[1].height = 10
    ws.row_dimensions[2].height = 32
    hdr = ws.cell(row=2, column=2, value="TAURIC RESEARCH  |  DCF MODEL DASHBOARD")
    hdr.font = Font(name="Calibri", bold=True, size=16, color=C_WHITE)
    hdr.fill = _fill(C_DARK_BLUE)
    hdr.alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells("B2:F2")

    # Subtitle (ticker + company — filled by pipeline)
    ws.row_dimensions[3].height = 18
    sub = ws.cell(row=3, column=2, value="{{company_name}} ({{ticker}})  |  {{report_date}}")
    sub.font = Font(name="Calibri", size=11, color=C_WHITE)
    sub.fill = _fill(C_MID_BLUE)
    sub.alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells("B3:F3")

    ws.row_dimensions[4].height = 10

    # KPI tile builder
    def _kpi_tile(row_start: int, col_start: int, label: str, placeholder: str,
                  bg_color: str = C_MID_BLUE, merge_cols: int = 1):
        end_col = col_start + merge_cols - 1
        ws.row_dimensions[row_start].height = 20
        ws.row_dimensions[row_start + 1].height = 30

        lbl = ws.cell(row=row_start, column=col_start, value=label)
        lbl.font = Font(name="Calibri", size=8, bold=True, color=C_WHITE)
        lbl.fill = _fill(C_DARK_BLUE)
        lbl.alignment = Alignment(horizontal="center", vertical="center")
        if merge_cols > 1:
            ws.merge_cells(start_row=row_start, start_column=col_start,
                           end_row=row_start, end_column=end_col)

        val = ws.cell(row=row_start + 1, column=col_start, value=placeholder)
        val.font = Font(name="Calibri", size=16, bold=True, color=C_WHITE)
        val.fill = _fill(bg_color)
        val.alignment = Alignment(horizontal="center", vertical="center")
        if merge_cols > 1:
            ws.merge_cells(start_row=row_start + 1, start_column=col_start,
                           end_row=row_start + 1, end_column=end_col)

    # Row 5-6: Top KPIs
    _kpi_tile(5, 2, "RATING",               "{{rating}}",         C_DARK_BLUE)
    _kpi_tile(5, 3, "INTRINSIC VALUE",       "{{intrinsic_value}}",C_MID_BLUE)
    _kpi_tile(5, 5, "CURRENT PRICE",         "{{current_price}}",  "ED7D31")
    _kpi_tile(5, 6, "MARGIN OF SAFETY",      "{{upside_pct}}",     "276221")

    ws.row_dimensions[7].height = 8

    # Row 8-9: Second row KPIs
    _kpi_tile(8, 2, "ENTERPRISE VALUE ($M)",  "{{ev}}",             "2E7D32")
    _kpi_tile(8, 3, "EQUITY VALUE ($M)",      "{{equity_value}}",   C_MID_BLUE)
    _kpi_tile(8, 5, "WACC",                   "{{wacc}}",           C_DARK_BLUE)
    _kpi_tile(8, 6, "TERMINAL VALUE %",       "{{tv_pct}}",         "5D4037")

    ws.row_dimensions[10].height = 8

    # Row 11-12: Third row
    _kpi_tile(11, 2, "REVENUE TTM ($M)",      "{{revenue_ttm}}",    C_MID_BLUE)
    _kpi_tile(11, 3, "FCF TTM ($M)",          "{{fcf_ttm}}",        "1B5E20")
    _kpi_tile(11, 5, "STAGE 1 GROWTH",        "{{stage1_growth}}",  "E65100")
    _kpi_tile(11, 6, "TERMINAL GROWTH",       "{{terminal_growth}}","4A148C")

    ws.row_dimensions[13].height = 8

    # Navigation note
    nav = ws.cell(row=14, column=2, value=(
        "Navigate:  Assumptions → Income Statement → Balance Sheet → "
        "Cash Flow → DCF Valuation → Sensitivity Analysis"
    ))
    nav.font = Font(name="Calibri", size=9, italic=True, color="595959")
    ws.merge_cells("B14:F14")

    # Data timestamp
    ws.row_dimensions[15].height = 14
    ts = ws.cell(row=15, column=2, value="Data as of:  {{data_timestamp}}")
    ts.font = Font(name="Calibri", size=8, italic=True, color="888888")
    ws.merge_cells("B15:F15")


# ---------------------------------------------------------------------------
# Sheet 2: Assumptions
# ---------------------------------------------------------------------------
def build_assumptions(wb):
    ws = wb.create_sheet("Assumptions")
    ws.column_dimensions["A"].width = 42
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 35

    # Workbook title
    ws.row_dimensions[1].height = 28
    t = ws.cell(row=1, column=1, value="TAURIC RESEARCH  |  DCF MODEL — ASSUMPTIONS")
    t.font = Font(name="Calibri", bold=True, size=14, color=C_WHITE)
    t.fill = _fill(C_DARK_BLUE)
    t.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.merge_cells("A1:C1")

    # Blue = user input note
    note = ws.cell(row=2, column=1, value="ℹ  Blue cells are user inputs. Grey cells are calculated.")
    note.font = Font(name="Calibri", size=9, italic=True, color=C_INPUT_FONT)
    note.fill = _fill(C_INPUT_BLUE)
    ws.merge_cells("A2:C2")

    # Company Information
    _title_row(ws, 3, "COMPANY INFORMATION", merge_to_col="C")
    _input_row(ws, 4,  "Company Name",            "{{company_name}}", tint=False)
    _input_row(ws, 5,  "Ticker",                  "{{ticker}}",       tint=True)
    _input_row(ws, 6,  "Report Date",             "{{report_date}}",  tint=False)
    _input_row(ws, 7,  "Analyst",                 "AI Agent",         tint=True)

    # Market Data
    _title_row(ws, 9, "MARKET DATA (TTM — auto-filled by pipeline)", merge_to_col="C")
    _input_row(ws, 10, "Current Stock Price ($)",        0.00, fmt='"$"#,##0.00',  tint=False)
    _input_row(ws, 11, "Shares Outstanding (M)",         0.00, fmt="#,##0.0",       tint=True)
    _input_row(ws, 12, "Net Debt / (Cash) ($M)",         0.00, fmt="#,##0.0",       note="+ = net debt",  tint=False)
    _input_row(ws, 13, "Revenue TTM ($M)",               0.00, fmt="#,##0.0",       tint=True)
    _input_row(ws, 14, "EBIT TTM ($M)",                  0.00, fmt="#,##0.0",       tint=False)
    _input_row(ws, 15, "Free Cash Flow TTM ($M)",        0.00, fmt="#,##0.0",       tint=True)
    _input_row(ws, 16, "Beta (levered)",                 1.20, fmt="0.00",          tint=False)

    # DCF Assumptions — all blue (user inputs)
    _title_row(ws, 18, "DCF ASSUMPTIONS  ◀  EDIT THESE", merge_to_col="C")
    ws.cell(row=18, column=1).fill = _fill(C_INPUT_BLUE)
    ws.cell(row=18, column=1).font = Font(name="Calibri", bold=True, size=11, color=C_INPUT_FONT)

    _input_row(ws, 19, "Risk-Free Rate (10-yr Treasury)",  0.045, "~4.5% (live from ^TNX)", fmt="0.00%", tint=False)
    _input_row(ws, 20, "Equity Risk Premium (ERP)",        0.055, "Damodaran implied ERP",   fmt="0.00%", tint=True)
    _input_row(ws, 21, "WACC (override — 9% for AAPL)",    0.090, "Fixed at 9% per spec",    fmt="0.00%", tint=False)
    _input_row(ws, 22, "Pre-tax Cost of Debt",             0.050,                             fmt="0.00%", tint=True)
    _input_row(ws, 23, "Effective Tax Rate",               0.210,                             fmt="0.00%", tint=False)
    _input_row(ws, 24, "Stage 1 Revenue Growth (Yr 1–5)",  0.080, "Replace with consensus",  fmt="0.00%", tint=True)
    _input_row(ws, 25, "Stage 2 Revenue Growth (Yr 6–10)", 0.040,                             fmt="0.00%", tint=False)
    _input_row(ws, 26, "Terminal Growth Rate",             0.030, "Must be ≤ Risk-Free Rate", fmt="0.00%", tint=True)
    _input_row(ws, 27, "EBIT Margin (%)",                  0.300,                             fmt="0.00%", tint=False)
    _input_row(ws, 28, "CapEx as % of Revenue",            0.040,                             fmt="0.00%", tint=True)
    _input_row(ws, 29, "Δ Working Capital as % Revenue",   0.010,                             fmt="0.00%", tint=False)

    # Damodaran Validation (calculated)
    ws.row_dimensions[31].height = 18
    vh = ws.cell(row=31, column=1, value="VALIDATION — DAMODARAN RULES (auto-computed)")
    vh.font = Font(name="Calibri", bold=True, size=11, color=C_WHITE)
    vh.fill = _fill(C_ORANGE)
    vh.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.merge_cells("A31:C31")

    _calc_row(ws, 32, "Rule 1: Terminal Growth ≤ Risk-Free Rate",
              '=IF(B26<=B19,"✓ OK","⚠ VIOLATION")',
              '=TEXT(B26,"0.0%")&" vs "&TEXT(B19,"0.0%")&" ceiling"',
              tint=False)
    _calc_row(ws, 33, "Rule 2: WACC − Terminal Growth ≥ 3.0%",
              '=IF((B21-B26)>=0.03,"✓ OK","⚠ VIOLATION")',
              '=TEXT(B21-B26,"0.0%")&" spread (min 3.0%)"',
              tint=True)
    _calc_row(ws, 34, "Rule 3: Terminal Value < 90% of Total DCF",
              '=IF(\'DCF Valuation\'!B28<0.9,"✓ OK","⚠ VIOLATION")',
              '="TV is "&TEXT(\'DCF Valuation\'!B28,"0.0%")&" of total DCF"',
              tint=False)

    # Conditional formatting for Rule cells
    green_rule = FormulaRule(formula=['B32="✓ OK"'],
                             fill=_fill(C_GREEN_FILL),
                             font=Font(color=C_GREEN_FONT))
    red_rule   = FormulaRule(formula=['B32="⚠ VIOLATION"'],
                             fill=_fill(C_RED_FILL),
                             font=Font(color=C_RED_FONT))
    for row_ref in ["B32", "B33", "B34"]:
        ws.conditional_formatting.add(row_ref,
            FormulaRule(formula=[f'{row_ref}="✓ OK"'],
                        fill=_fill(C_GREEN_FILL),
                        font=Font(color=C_GREEN_FONT)))
        ws.conditional_formatting.add(row_ref,
            FormulaRule(formula=[f'{row_ref}="⚠ VIOLATION"'],
                        fill=_fill(C_RED_FILL),
                        font=Font(color=C_RED_FONT)))


# ---------------------------------------------------------------------------
# Sheet 3: Income Statement
# ---------------------------------------------------------------------------
def build_income_statement(wb):
    ws = wb.create_sheet("Income Statement")
    ws.column_dimensions["A"].width = 36
    for col in range(2, 10):
        ws.column_dimensions[get_column_letter(col)].width = 14

    ws.row_dimensions[1].height = 28
    t = ws.cell(row=1, column=1, value="INCOME STATEMENT  |  USD Millions")
    t.font = Font(name="Calibri", bold=True, size=13, color=C_WHITE)
    t.fill = _fill(C_DARK_BLUE)
    t.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.merge_cells("A1:I1")

    # Year headers — 4 historical + 5 forecast
    years_hist = ["Y-3", "Y-2", "Y-1", "TTM"]
    years_fore = ["Y+1E", "Y+2E", "Y+3E", "Y+4E", "Y+5E"]
    _col_header(ws, 2, 1, "Metric ($M)")
    for i, yr in enumerate(years_hist, 2):
        _col_header(ws, 2, i, yr)
    for i, yr in enumerate(years_fore, 6):
        _col_header(ws, 2, i, yr)

    # Historical section header
    ws.row_dimensions[3].height = 14
    h_hdr = ws.cell(row=3, column=2, value="◀  Historical  ▶")
    h_hdr.font = Font(name="Calibri", size=8, italic=True, color="595959")
    h_hdr.alignment = Alignment(horizontal="center")
    ws.merge_cells("B3:E3")
    f_hdr = ws.cell(row=3, column=6, value="◀  Forecast (from Assumptions)  ▶")
    f_hdr.font = Font(name="Calibri", size=8, italic=True, color=C_MID_BLUE)
    f_hdr.alignment = Alignment(horizontal="center")
    ws.merge_cells("F3:J3")

    metrics = [
        ("Revenue",          "#,##0.0"),
        ("Revenue Growth %", "0.0%"),
        ("Gross Profit",     "#,##0.0"),
        ("Gross Margin %",   "0.0%"),
        ("EBIT",             "#,##0.0"),
        ("EBIT Margin %",    "0.0%"),
        ("Net Income",       "#,##0.0"),
        ("Net Margin %",     "0.0%"),
    ]

    for i, (label, fmt) in enumerate(metrics):
        row = i + 4
        bg = C_LIGHT_BLUE if i % 2 == 0 else C_WHITE
        _data_cell(ws, row, 1, label, bold=True, bg=bg, align="left")
        # Historical placeholders
        for col in range(2, 6):
            _data_cell(ws, row, col, 0.0, fmt=fmt, bg=bg)
        # Forecast formulas (simple growth from TTM)
        for j, col in enumerate(range(6, 11)):
            _data_cell(ws, row, col, 0.0, fmt=fmt, bg=C_INPUT_BLUE)


# ---------------------------------------------------------------------------
# Sheet 4: Balance Sheet
# ---------------------------------------------------------------------------
def build_balance_sheet(wb):
    ws = wb.create_sheet("Balance Sheet")
    ws.column_dimensions["A"].width = 36
    for col in range(2, 6):
        ws.column_dimensions[get_column_letter(col)].width = 16

    ws.row_dimensions[1].height = 28
    t = ws.cell(row=1, column=1, value="BALANCE SHEET  |  USD Millions")
    t.font = Font(name="Calibri", bold=True, size=13, color=C_WHITE)
    t.fill = _fill(C_DARK_BLUE)
    t.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.merge_cells("A1:E1")

    years = ["Y-3", "Y-2", "Y-1", "TTM"]
    _col_header(ws, 2, 1, "Metric ($M)")
    for i, yr in enumerate(years, 2):
        _col_header(ws, 2, i, yr)

    # ASSETS
    _title_row(ws, 3, "ASSETS", merge_to_col="E")
    assets = [
        "Cash & Equivalents",
        "Total Current Assets",
        "Total Assets",
    ]
    for i, label in enumerate(assets):
        row = i + 4
        bg = C_LIGHT_BLUE if i % 2 == 0 else C_WHITE
        _data_cell(ws, row, 1, label, bold=True, bg=bg, align="left")
        for col in range(2, 6):
            _data_cell(ws, row, col, 0.0, fmt="#,##0.0", bg=bg)

    # LIABILITIES
    _title_row(ws, 8, "LIABILITIES", merge_to_col="E")
    liabs = [
        "Total Current Liabilities",
        "Total Debt (Short + Long Term)",
        "Total Liabilities",
    ]
    for i, label in enumerate(liabs):
        row = i + 9
        bg = C_LIGHT_BLUE if i % 2 == 0 else C_WHITE
        _data_cell(ws, row, 1, label, bold=True, bg=bg, align="left")
        for col in range(2, 6):
            _data_cell(ws, row, col, 0.0, fmt="#,##0.0", bg=bg)

    # EQUITY
    _title_row(ws, 13, "EQUITY", merge_to_col="E")
    equity = [
        "Stockholders' Equity",
        "Net Debt / (Cash)",
        "Debt / Equity Ratio",
    ]
    for i, label in enumerate(equity):
        row = i + 14
        bg = C_LIGHT_BLUE if i % 2 == 0 else C_WHITE
        fmt = "#,##0.0" if i < 2 else "0.00x"
        _data_cell(ws, row, 1, label, bold=True, bg=bg, align="left")
        for col in range(2, 6):
            _data_cell(ws, row, col, 0.0, fmt=fmt, bg=bg)


# ---------------------------------------------------------------------------
# Sheet 5: Cash Flow
# ---------------------------------------------------------------------------
def build_cash_flow(wb):
    ws = wb.create_sheet("Cash Flow")
    ws.column_dimensions["A"].width = 36
    for col in range(2, 6):
        ws.column_dimensions[get_column_letter(col)].width = 16

    ws.row_dimensions[1].height = 28
    t = ws.cell(row=1, column=1, value="CASH FLOW STATEMENT  |  USD Millions")
    t.font = Font(name="Calibri", bold=True, size=13, color=C_WHITE)
    t.fill = _fill(C_DARK_BLUE)
    t.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.merge_cells("A1:E1")

    years = ["Y-3", "Y-2", "Y-1", "TTM"]
    _col_header(ws, 2, 1, "Metric ($M)")
    for i, yr in enumerate(years, 2):
        _col_header(ws, 2, i, yr)

    items = [
        ("Net Income",                     "#,##0.0", False),
        ("D&A (add back)",                 "#,##0.0", False),
        ("Δ Working Capital",              "#,##0.0", False),
        ("Operating Cash Flow",            "#,##0.0", True),
        ("Capital Expenditure",            "#,##0.0", False),
        ("Free Cash Flow (FCF)",           "#,##0.0", True),
        ("FCF Yield (%)",                  "0.0%",    False),
        ("FCF Conversion (FCF / Net Inc)", "0.0%",    False),
    ]

    for i, (label, fmt, bold) in enumerate(items):
        row = i + 3
        bg = C_LIGHT_BLUE if i % 2 == 0 else C_WHITE
        _data_cell(ws, row, 1, label, bold=bold, bg=bg, align="left")
        for col in range(2, 6):
            _data_cell(ws, row, col, 0.0, fmt=fmt, bg=bg)


# ---------------------------------------------------------------------------
# Sheet 6: DCF Valuation
# ---------------------------------------------------------------------------
def build_dcf_valuation(wb):
    ws = wb.create_sheet("DCF Valuation")
    ws.column_dimensions["A"].width = 38
    for col in range(2, 14):
        ws.column_dimensions[get_column_letter(col)].width = 13

    ws.row_dimensions[1].height = 28
    t = ws.cell(row=1, column=1, value="DCF VALUATION  |  Damodaran 3-Stage Methodology")
    t.font = Font(name="Calibri", bold=True, size=13, color=C_WHITE)
    t.fill = _fill(C_DARK_BLUE)
    t.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.merge_cells("A1:M1")

    # Year headers
    _col_header(ws, 2, 1, "DCF Component")
    for yr in range(1, 11):
        _col_header(ws, 2, yr + 1, f"Year {yr}")
    _col_header(ws, 2, 12, "TV")
    _col_header(ws, 2, 13, "PV Sum")

    # Projected FCF row (placeholder values — filled by pipeline)
    row = 3
    _data_cell(ws, row, 1, "Projected FCF ($M)", bold=True, bg=C_LIGHT_BLUE, align="left")
    for col in range(2, 13):
        _data_cell(ws, row, col, 0.0, fmt="#,##0.0", bg=C_INPUT_BLUE)

    # Discount factor
    row = 4
    _data_cell(ws, row, 1, "Discount Factor (1+WACC)^t", bold=True, bg=C_WHITE, align="left")
    for yr in range(1, 11):
        _data_cell(ws, row, yr + 1,
                   f"=(1+Assumptions!B21)^{yr}",
                   fmt="0.000", bg=C_CALC_FILL)

    # PV of FCF
    row = 5
    _data_cell(ws, row, 1, "PV of FCF ($M)", bold=True, bg=C_LIGHT_BLUE, align="left")
    for yr in range(1, 11):
        col = yr + 1
        _data_cell(ws, row, col,
                   f"=C3/(1+Assumptions!B21)^{yr}",
                   fmt="#,##0.0", bg=C_LIGHT_BLUE)

    # PV FCF Total
    row = 6
    _data_cell(ws, row, 1, "Total PV of FCFs ($M)", bold=True, bg=C_CALC_FILL, align="left")
    _data_cell(ws, row, 13, "=SUM(C5:L5)", fmt="#,##0.0", bold=True, bg=C_CALC_FILL)

    ws.row_dimensions[7].height = 8

    # Terminal value section
    _title_row(ws, 8, "TERMINAL VALUE (Gordon Growth Model)", merge_to_col="M")
    _calc_row(ws, 9,  "Year 10 FCF ($M)",                    "=L3",                               fmt="#,##0.0", tint=False, col_count=2)
    _calc_row(ws, 10, "Terminal Growth Rate",                 "=Assumptions!B26",                  fmt="0.00%",  tint=True,  col_count=2)
    _calc_row(ws, 11, "WACC (from Assumptions)",             "=Assumptions!B21",                  fmt="0.00%",  tint=False, col_count=2)
    _calc_row(ws, 12, "Terminal FCF ($M)",                   "=B9*(1+B10)",                       fmt="#,##0.0", tint=True,  col_count=2)
    _calc_row(ws, 13, "Terminal Value ($M)",                 "=B12/(B11-B10)",                    fmt="#,##0.0", tint=False, col_count=2)
    _calc_row(ws, 14, "PV of Terminal Value ($M)",           "=B13/(1+B11)^10",                   fmt="#,##0.0", tint=True,  col_count=2)
    _calc_row(ws, 15, "Terminal Value % of Total DCF",       "=B14/(B6_SUM+B14)",                 fmt="0.0%",    tint=False, col_count=2)

    ws.row_dimensions[16].height = 8

    # Equity bridge
    _title_row(ws, 17, "EQUITY BRIDGE & PRICE TARGET", merge_to_col="M")
    _calc_row(ws, 18, "Enterprise Value ($M)",               "=B6+B14",                           fmt="#,##0.0", tint=False, col_count=2)
    _calc_row(ws, 19, "Less: Net Debt ($M)",                 "=Assumptions!B12",                  fmt="#,##0.0", tint=True,  col_count=2)
    _calc_row(ws, 20, "Equity Value ($M)",                   "=B18-B19",                          fmt="#,##0.0", tint=False, col_count=2)
    _calc_row(ws, 21, "Shares Outstanding (M)",              "=Assumptions!B11",                  fmt="#,##0.0", tint=True,  col_count=2)
    _calc_row(ws, 22, "Intrinsic Value per Share ($)",       "=IF(B21>0,B20/B21,0)",              fmt='"$"#,##0.00', tint=False, col_count=2)
    _calc_row(ws, 23, "Current Market Price ($)",            "=Assumptions!B10",                  fmt='"$"#,##0.00', tint=True, col_count=2)
    _calc_row(ws, 24, "Margin of Safety (%)",                "=IF(B23>0,(B22-B23)/B23,0)",        fmt="0.0%",    tint=False, col_count=2)
    _calc_row(ws, 25, "Rating",                              '=IF(B24>0.15,"BUY",IF(B24<-0.15,"SELL","HOLD"))', tint=True, col_count=2)

    # Fix B6_SUM reference (placeholder fix)
    ws["B15"].value = "=B14/(B6+B14)"  # corrected formula
    ws["B6"].value  = "=SUM(C5:L5)"


# ---------------------------------------------------------------------------
# Sheet 7: Sensitivity Analysis
# ---------------------------------------------------------------------------
def build_sensitivity(wb):
    ws = wb.create_sheet("Sensitivity Analysis")
    ws.column_dimensions["A"].width = 22

    ws.row_dimensions[1].height = 28
    t = ws.cell(row=1, column=1, value="SENSITIVITY ANALYSIS  |  Intrinsic Value vs WACC × Terminal Growth")
    t.font = Font(name="Calibri", bold=True, size=13, color=C_WHITE)
    t.fill = _fill(C_DARK_BLUE)
    t.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.merge_cells("A1:G1")

    # WACC values (columns) — ±2% around base 9%
    waccs = [0.07, 0.08, 0.09, 0.10, 0.11]
    # Terminal Growth values (rows) — ±1% around base 3%
    tgrs  = [0.01, 0.02, 0.03, 0.04, 0.05]

    ws.row_dimensions[2].height = 14
    note = ws.cell(row=2, column=1,
                   value="Intrinsic Value per Share ($)  |  Base case highlighted (WACC=9%, TGR=3%)")
    note.font = Font(name="Calibri", size=9, italic=True, color="595959")
    ws.merge_cells("A2:G2")

    # Header row
    ws.row_dimensions[3].height = 18
    top_left = ws.cell(row=3, column=1, value="TGR \\ WACC")
    top_left.font = Font(name="Calibri", bold=True, size=10, color=C_WHITE)
    top_left.fill = _fill(C_DARK_BLUE)
    top_left.alignment = Alignment(horizontal="center", vertical="center")
    top_left.border = _border()

    for j, w in enumerate(waccs, 2):
        ws.column_dimensions[get_column_letter(j)].width = 14
        cell = ws.cell(row=3, column=j, value=f"{w*100:.0f}%")
        cell.font = Font(name="Calibri", bold=True, size=10, color=C_WHITE)
        cell.fill = _fill(C_MID_BLUE if w != 0.09 else C_DARK_BLUE)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = _border()

    # Data rows
    for i, tgr in enumerate(tgrs):
        row = i + 4
        ws.row_dimensions[row].height = 18

        # Row label
        lc = ws.cell(row=row, column=1, value=f"{tgr*100:.0f}%")
        lc.font = Font(name="Calibri", bold=True, size=10, color=C_WHITE)
        lc.fill = _fill(C_MID_BLUE if tgr != 0.03 else C_DARK_BLUE)
        lc.alignment = Alignment(horizontal="center", vertical="center")
        lc.border = _border()

        for j, w in enumerate(waccs, 2):
            col = j

            # Formula: replicate DCF equity value with these assumptions
            # Using simplified Gordon Growth formula directly
            # IV = (FCF_10 * (1+tgr) / (wacc - tgr)) / (1+wacc)^10 + PV_FCFs - Net_Debt) / Shares
            # Approximation: scale base intrinsic value by ratio of Gordon Growth denominators
            formula = (
                f"=IF(({w}-{tgr})>0,"
                f"('DCF Valuation'!B20 + ('DCF Valuation'!B12/{w-tgr} / (1+{w})^10 - 'DCF Valuation'!B14)) "
                f"/ 'DCF Valuation'!B21, \"N/A\")"
            )

            cell = ws.cell(row=row, column=col, value=formula)
            cell.number_format = '"$"#,##0.00'
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = _border()

            # Highlight base case
            if w == 0.09 and tgr == 0.03:
                cell.fill = _fill("FFF9C4")  # yellow highlight
                cell.font = Font(name="Calibri", bold=True, size=10, color=C_DARK_BLUE)
            else:
                cell.fill = _fill(C_LIGHT_BLUE if (i + j) % 2 == 0 else C_WHITE)

    # Conditional formatting: color scale low-to-high
    from openpyxl.formatting.rule import ColorScaleRule
    color_scale = ColorScaleRule(
        start_type="min", start_color="FFC7CE",   # Red for low values
        mid_type="percentile", mid_value=50, mid_color="FFEB9C",  # Yellow mid
        end_type="max", end_color="C6EFCE"         # Green for high values
    )
    ws.conditional_formatting.add("B4:F8", color_scale)

    # Legend
    ws.row_dimensions[10].height = 14
    leg = ws.cell(row=10, column=1,
                  value="🟨 Base case (WACC=9%, TGR=3%) | 🟩 Higher IV | 🟥 Lower IV | All values in USD per share")
    leg.font = Font(name="Calibri", size=8, italic=True, color="595959")
    ws.merge_cells("A10:G10")


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
def build_dcf_model():
    print("Building DCF model (7 sheets)...")
    wb = openpyxl.Workbook()

    # Remove default sheet
    if "Sheet" in wb.sheetnames:
        del wb["Sheet"]

    build_dashboard(wb)
    build_assumptions(wb)
    build_income_statement(wb)
    build_balance_sheet(wb)
    build_cash_flow(wb)
    build_dcf_valuation(wb)
    build_sensitivity(wb)

    OUTPUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUTPUT_PATH)
    print(f"Saved → {OUTPUT_PATH.resolve()}")
    print(f"Sheets: {wb.sheetnames}")


if __name__ == "__main__":
    build_dcf_model()
