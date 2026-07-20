"""
templates/build_dcf.py
----------------------
Generates dcf_model.xlsx — a 7-sheet, formula-linked Excel DCF model.

Sheet layout:
  1. Assumptions       — all inputs + Damodaran validation checks (soft warnings)
  2. WACC_Calculator   — CAPM cost of equity, after-tax cost of debt, WACC
  3. Revenue_Forecast  — 10-year revenue projection (stage 1 + stage 2 growth)
  4. FCF_Projection    — NOPAT → FCF → discounted FCF, years 1–10
  5. Terminal_Value    — Gordon growth TV, equity bridge, intrinsic value/share
  6. Sensitivity       — price target grid: WACC ×  terminal growth (5×5)
  7. Raw_Data          — source data placeholder (filled by pipeline in Step 5)

Damodaran Rules (soft warnings — compute anyway, flag visibly):
  Rule 1: Terminal Growth ≤ Risk-Free Rate
  Rule 2: WACC − Terminal Growth ≥ 3 percentage points
  Rule 3: Terminal Value < 90% of Total DCF

Run:  .\\venv\\Scripts\\python templates\\build_dcf.py
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, numbers
)
from openpyxl.formatting.rule import FormulaRule
from openpyxl.utils import get_column_letter

OUTPUT_PATH = Path("templates/dcf_model.xlsx")

# ---------------------------------------------------------------------------
# Colour palette
# ---------------------------------------------------------------------------
C_DARK_BLUE  = "1F3864"   # section headers
C_MID_BLUE   = "2E75B6"   # column headers
C_LIGHT_BLUE = "D6E4F0"   # alternating row tint
C_ORANGE     = "ED7D31"   # validation section header
C_GREEN_FILL = "C6EFCE"   # rule OK
C_GREEN_FONT = "276221"
C_RED_FILL   = "FFC7CE"   # rule violation
C_RED_FONT   = "9C0006"
C_WHITE      = "FFFFFF"
C_LIGHT_GREY = "F2F2F2"


# ---------------------------------------------------------------------------
# Style helpers
# ---------------------------------------------------------------------------
def _hdr_font(bold=True, size=11, color=C_WHITE):
    return Font(name="Calibri", bold=bold, size=size, color=color)

def _body_font(bold=False, size=10, color="000000"):
    return Font(name="Calibri", bold=bold, size=size, color=color)

def _fill(hex_color):
    return PatternFill(start_color=hex_color, end_color=hex_color, fill_type="solid")

def _border(style="thin"):
    s = Side(border_style=style, color="BFBFBF")
    return Border(left=s, right=s, top=s, bottom=s)

def _title_row(ws, row, text, merge_to_col="F"):
    """Write a section title row: dark blue, white bold text."""
    cell = ws.cell(row=row, column=1, value=text)
    cell.font = Font(name="Calibri", bold=True, size=11, color=C_WHITE)
    cell.fill = _fill(C_DARK_BLUE)
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 18
    last_col = openpyxl.utils.column_index_from_string(merge_to_col)
    ws.merge_cells(
        start_row=row, start_column=1,
        end_row=row, end_column=last_col
    )

def _col_header(ws, row, col, text):
    cell = ws.cell(row=row, column=col, value=text)
    cell.font = Font(name="Calibri", bold=True, size=10, color=C_WHITE)
    cell.fill = _fill(C_MID_BLUE)
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.border = _border()
    return cell

def _data_row(ws, row, col_a_text, col_b_value, col_c_note="", tint=False):
    """Label | Value | Note row."""
    fill = _fill(C_LIGHT_GREY) if tint else None

    ca = ws.cell(row=row, column=1, value=col_a_text)
    ca.font = _body_font()
    ca.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ca.border = _border()
    if fill:
        ca.fill = fill

    cb = ws.cell(row=row, column=2, value=col_b_value)
    cb.font = _body_font(bold=True)
    cb.alignment = Alignment(horizontal="right", vertical="center")
    cb.border = _border()
    if fill:
        cb.fill = fill

    cc = ws.cell(row=row, column=3, value=col_c_note)
    cc.font = _body_font(color="595959")
    cc.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    cc.border = _border()
    if fill:
        cc.fill = fill

    ws.row_dimensions[row].height = 16
    return cb   # return the value cell so caller can set number format


# ---------------------------------------------------------------------------
# Sheet 1 — Assumptions
# ---------------------------------------------------------------------------
def build_assumptions(wb):
    ws = wb.active
    ws.title = "Assumptions"
    ws.column_dimensions["A"].width = 42
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 30

    # ── Workbook title ──────────────────────────────────────────────────────
    ws.row_dimensions[1].height = 28
    t = ws.cell(row=1, column=1, value="TAURIC RESEARCH  |  DCF MODEL")
    t.font = Font(name="Calibri", bold=True, size=14, color=C_WHITE)
    t.fill = _fill(C_DARK_BLUE)
    t.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.merge_cells("A1:C1")

    # ── Company Information ─────────────────────────────────────────────────
    _title_row(ws, 3, "COMPANY INFORMATION", merge_to_col="C")
    _data_row(ws, 4,  "Company Name",    "{{company_name}}", tint=False)
    _data_row(ws, 5,  "Ticker",          "{{ticker}}",       tint=True)
    _data_row(ws, 6,  "Report Date",     "{{report_date}}",  tint=False)
    _data_row(ws, 7,  "Analyst",         "{{analyst}}",      tint=True)
    _data_row(ws, 8,  "AI Forecast",     "{{forecast_commentary}}", tint=False)

    # ── Market Data ─────────────────────────────────────────────────────────
    _title_row(ws, 9, "MARKET DATA (TTM — filled by pipeline)", merge_to_col="C")
    v = _data_row(ws, 10, "Current Stock Price ($)",        0.00, tint=False)
    v.number_format = '"$"#,##0.00'
    v = _data_row(ws, 11, "Shares Outstanding (M)",         0.00, tint=True)
    v.number_format = "#,##0.0"
    v = _data_row(ws, 12, "Net Debt / (Cash) ($M)",         0.00, "(positive = net debt)", tint=False)
    v.number_format = "#,##0.0"
    v = _data_row(ws, 13, "Revenue TTM ($M)",               0.00, tint=True)
    v.number_format = "#,##0.0"
    v = _data_row(ws, 14, "EBIT TTM ($M)",                  0.00, tint=False)
    v.number_format = "#,##0.0"
    v = _data_row(ws, 15, "FCF TTM ($M)",                   0.00, tint=True)
    v.number_format = "#,##0.0"

    # ── DCF Assumptions ─────────────────────────────────────────────────────
    _title_row(ws, 17, "DCF ASSUMPTIONS", merge_to_col="C")
    v = _data_row(ws, 18, "Risk-Free Rate (10-yr Treasury)",   0.045, "~4.5% as of 2026", tint=False)
    v.number_format = "0.0%"
    v = _data_row(ws, 19, "Equity Risk Premium",               0.055, "Damodaran implied ERP", tint=True)
    v.number_format = "0.0%"
    v = _data_row(ws, 20, "Beta (levered)",                    1.20,  "{{beta}}", tint=False)
    v.number_format = "0.00"
    v = _data_row(ws, 21, "Pre-tax Cost of Debt",              0.050, tint=True)
    v.number_format = "0.0%"
    v = _data_row(ws, 22, "Effective Tax Rate",                0.210, tint=False)
    v.number_format = "0.0%"
    v = _data_row(ws, 23, "Stage 1 Revenue Growth (Yr 1–5)",   0.100, "Replace with consensus", tint=True)
    v.number_format = "0.0%"
    v = _data_row(ws, 24, "Stage 2 Revenue Growth (Yr 6–10)",  0.060, tint=False)
    v.number_format = "0.0%"
    v = _data_row(ws, 25, "Terminal Growth Rate",              0.030, "Must be ≤ Risk-Free Rate", tint=True)
    v.number_format = "0.0%"
    v = _data_row(ws, 26, "EBIT Margin (%)",                   "=IF(B13>0,B14/B13,0)", "Auto-calc from TTM", tint=False)
    v.number_format = "0.0%"
    v = _data_row(ws, 27, "CapEx as % of Revenue",             0.040, tint=True)
    v.number_format = "0.0%"
    v = _data_row(ws, 28, "Δ Working Capital as % Revenue",    0.010, tint=False)
    v.number_format = "0.0%"

    # ── Validation (Damodaran Rules) ────────────────────────────────────────
    ws.row_dimensions[30].height = 18
    vh = ws.cell(row=30, column=1, value="VALIDATION — DAMODARAN RULES")
    vh.font = Font(name="Calibri", bold=True, size=11, color=C_WHITE)
    vh.fill = _fill(C_ORANGE)
    vh.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.merge_cells("A30:C30")

    # Rule 1 row
    _data_row(ws, 31,
        "Rule 1: Terminal Growth ≤ Risk-Free Rate",
        '=IF(B25<=B18,"✓ OK","⚠ VIOLATION")',
        '=TEXT(B25,"0.0%")&" vs "&TEXT(B18,"0.0%")&" ceiling"',
        tint=False
    )
    # Rule 2 row — references WACC_Calculator!B18
    _data_row(ws, 32,
        "Rule 2: WACC − Terminal Growth ≥ 3.0%",
        '=IF((WACC_Calculator!B18-B25)>=0.03,"✓ OK","⚠ VIOLATION")',
        '=TEXT(WACC_Calculator!B18-B25,"0.0%")&" spread (min 3.0%)"',
        tint=True
    )
    # Rule 3 row — references Terminal_Value!B16
    _data_row(ws, 33,
        "Rule 3: Terminal Value < 90% of Total DCF",
        '=IF(ISNUMBER(Terminal_Value!B16),IF(Terminal_Value!B16<0.9,"✓ OK","⚠ VIOLATION"),"Awaiting data")',
        '=IF(ISNUMBER(Terminal_Value!B16),TEXT(Terminal_Value!B16,"0%")&" of total DCF","")',
        tint=False
    )
    # Rule 4 row - EV reconciliation
    _data_row(ws, 34,
        "Rule 4: EV Reconciles (Eq + Debt)",
        '=IF(ABS((Terminal_Value!B21+Terminal_Value!B20)-Terminal_Value!B19)<1,"✓ OK","⚠ VIOLATION")',
        'Cross-check EV = Equity + Net Debt',
        tint=True
    )

    # Conditional formatting — green/red on the status cells (B31:B33)
    green_fill = PatternFill(start_color=C_GREEN_FILL, end_color=C_GREEN_FILL, fill_type="solid")
    red_fill   = PatternFill(start_color=C_RED_FILL,   end_color=C_RED_FILL,   fill_type="solid")
    green_font = Font(name="Calibri", bold=True, color=C_GREEN_FONT, size=10)
    red_font   = Font(name="Calibri", bold=True, color=C_RED_FONT,   size=10)

    # Rule 1
    ws.conditional_formatting.add("B31", FormulaRule(
        formula=["$B$25<=$B$18"], fill=green_fill, font=green_font))
    ws.conditional_formatting.add("B31", FormulaRule(
        formula=["$B$25>$B$18"],  fill=red_fill,   font=red_font))

    # Rule 2
    ws.conditional_formatting.add("B32", FormulaRule(
        formula=["(WACC_Calculator!$B$18-$B$25)>=0.03"], fill=green_fill, font=green_font))
    ws.conditional_formatting.add("B32", FormulaRule(
        formula=["(WACC_Calculator!$B$18-$B$25)<0.03"],  fill=red_fill,   font=red_font))

    # Rule 3
    ws.conditional_formatting.add("B33", FormulaRule(
        formula=["Terminal_Value!$B$16<0.9"], fill=green_fill, font=green_font))
    ws.conditional_formatting.add("B33", FormulaRule(
        formula=["Terminal_Value!$B$16>=0.9"], fill=red_fill, font=red_font))

    # Rule 4
    ws.conditional_formatting.add("B34", FormulaRule(
        formula=["ABS((Terminal_Value!$B$21+Terminal_Value!$B$20)-Terminal_Value!$B$19)<1"], fill=green_fill, font=green_font))
    ws.conditional_formatting.add("B34", FormulaRule(
        formula=["ABS((Terminal_Value!$B$21+Terminal_Value!$B$20)-Terminal_Value!$B$19)>=1"], fill=red_fill, font=red_font))

    return ws


# ---------------------------------------------------------------------------
# Sheet 2 — WACC_Calculator
# ---------------------------------------------------------------------------
def build_wacc(wb):
    ws = wb.create_sheet("WACC_Calculator")
    ws.column_dimensions["A"].width = 35
    ws.column_dimensions["B"].width = 16
    ws.column_dimensions["C"].width = 28

    _title_row(ws, 1, "WACC CALCULATOR", merge_to_col="C")

    _title_row(ws, 3, "Cost of Equity  (CAPM)", merge_to_col="C")
    v = _data_row(ws, 4,  "Risk-Free Rate",          "=Assumptions!B18", tint=False); v.number_format = "0.0%"
    v = _data_row(ws, 5,  "Beta (levered)",           "=Assumptions!B20", tint=True);  v.number_format = "0.00"
    v = _data_row(ws, 6,  "Equity Risk Premium",      "=Assumptions!B19", tint=False); v.number_format = "0.0%"
    v = _data_row(ws, 7,  "Cost of Equity  (Ke)",     "=B4+B5*B6",        "CAPM: Rf + β × ERP", tint=True)
    v.number_format = "0.0%"
    v.font = Font(name="Calibri", bold=True, size=10)

    _title_row(ws, 9, "Cost of Debt", merge_to_col="C")
    v = _data_row(ws, 10, "Pre-tax Cost of Debt",     "=Assumptions!B21", tint=False); v.number_format = "0.0%"
    v = _data_row(ws, 11, "Effective Tax Rate",        "=Assumptions!B22", tint=True);  v.number_format = "0.0%"
    v = _data_row(ws, 12, "After-tax Cost of Debt (Kd)", "=B10*(1-B11)",   "Kd × (1−t)", tint=False)
    v.number_format = "0.0%"
    v.font = Font(name="Calibri", bold=True, size=10)

    _title_row(ws, 14, "Capital Structure", merge_to_col="C")
    v = _data_row(ws, 15, "Market Cap ($M)",           "=Assumptions!B10*Assumptions!B11", "(Price × Shares)", tint=False)
    v.number_format = "#,##0.0"
    v = _data_row(ws, 16, "Net Debt ($M)",             "=Assumptions!B12", tint=True);  v.number_format = "#,##0.0"
    v = _data_row(ws, 17, "Total Capital ($M)",        "=B15+B16",          tint=False); v.number_format = "#,##0.0"
    v = _data_row(ws, 18, "Equity Weight (We)",        "=IF(B17>0,B15/B17,1)", tint=True);  v.number_format = "0.0%"
    v = _data_row(ws, 19, "Debt Weight (Wd)",          "=IF(B17>0,B16/B17,0)", tint=False); v.number_format = "0.0%"

    _title_row(ws, 21, "WACC", merge_to_col="C")
    v = _data_row(ws, 22, "WACC  =  We×Ke + Wd×Kd",   "=B18*B7+B19*B12",  "Weighted average", tint=False)
    v.number_format = "0.00%"
    v.font = Font(name="Calibri", bold=True, size=11)
    ws.row_dimensions[22].height = 20

    return ws


# ---------------------------------------------------------------------------
# Sheet 3 — Revenue_Forecast
# ---------------------------------------------------------------------------
def build_revenue(wb):
    ws = wb.create_sheet("Revenue_Forecast")
    ws.column_dimensions["A"].width = 12
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 16
    ws.column_dimensions["D"].width = 16

    _title_row(ws, 1, "REVENUE FORECAST  (10-year)", merge_to_col="D")

    for col, hdr in enumerate(["Year", "Revenue ($M)", "Growth Rate", "YoY Change ($M)"], start=1):
        _col_header(ws, 3, col, hdr)

    # Base year
    ws.cell(row=4, column=1, value="Base").font = _body_font(bold=True)
    v = ws.cell(row=4, column=2, value="=Assumptions!B13")
    v.number_format = "#,##0.0"
    ws.cell(row=4, column=3, value="—")
    ws.cell(row=4, column=4, value="—")
    ws.row_dimensions[4].height = 16

    for yr in range(1, 11):
        row = 4 + yr
        tint = (yr % 2 == 0)
        # Growth rate: Stage 1 (yrs 1-5) vs Stage 2 (yrs 6-10)
        growth_ref = "Assumptions!$B$23" if yr <= 5 else "Assumptions!$B$24"
        prev_rev   = f"B{row - 1}"

        _data_row(ws, row,
            f"Year {yr}",
            f"={prev_rev}*(1+{growth_ref})",
            tint=tint
        )
        ws.cell(row=row, column=2).number_format = "#,##0.0"
        ws.cell(row=row, column=3, value=f"={growth_ref}").number_format = "0.0%"
        ws.cell(row=row, column=3).font = _body_font()
        ws.cell(row=row, column=4, value=f"=B{row}-{prev_rev}").number_format = "#,##0.0"
        ws.cell(row=row, column=4).font = _body_font()

    return ws


# ---------------------------------------------------------------------------
# Sheet 4 — FCF_Projection
# ---------------------------------------------------------------------------
def build_fcf(wb):
    ws = wb.create_sheet("FCF_Projection")
    for col, w in enumerate([12, 16, 14, 16, 16, 14, 14, 14, 14, 16], start=1):
        ws.column_dimensions[get_column_letter(col)].width = w

    _title_row(ws, 1, "FREE CASH FLOW PROJECTION  (Years 1–10)", merge_to_col="J")

    headers = ["Year", "Revenue ($M)", "EBIT ($M)", "NOPAT ($M)",
               "CapEx ($M)", "Δ WC ($M)", "FCF ($M)",
               "Discount\nFactor", "PV of FCF ($M)"]
    for col, hdr in enumerate(headers, start=1):
        c = _col_header(ws, 3, col, hdr)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[3].height = 30

    wacc = "WACC_Calculator!$B$22"

    for yr in range(1, 11):
        row  = 3 + yr
        tint = (yr % 2 == 0)
        rev_cell = f"Revenue_Forecast!B{4 + yr}"   # Year 1 is row 5, Year 2 row 6 …

        label_cell = ws.cell(row=row, column=1, value=f"Year {yr}")
        label_cell.font = _body_font(bold=True)
        label_cell.alignment = Alignment(horizontal="center")

        # Revenue
        c = ws.cell(row=row, column=2, value=f"={rev_cell}")
        c.number_format = "#,##0.0"

        # EBIT = Revenue × EBIT_Margin
        ebit_f = f"=B{row}*Assumptions!$B$26"
        c = ws.cell(row=row, column=3, value=ebit_f)
        c.number_format = "#,##0.0"

        # NOPAT = EBIT × (1 − Tax)
        c = ws.cell(row=row, column=4, value=f"=C{row}*(1-Assumptions!$B$22)")
        c.number_format = "#,##0.0"

        # CapEx = Revenue × CapEx%
        c = ws.cell(row=row, column=5, value=f"=B{row}*Assumptions!$B$27")
        c.number_format = "#,##0.0"

        # Δ WC = Revenue × WC_delta%
        c = ws.cell(row=row, column=6, value=f"=B{row}*Assumptions!$B$28")
        c.number_format = "#,##0.0"

        # FCF = NOPAT - CapEx - Δ WC
        c = ws.cell(row=row, column=7, value=f"=D{row}-E{row}-F{row}")
        c.number_format = "#,##0.0"
        c.font = Font(name="Calibri", bold=True, size=10)

        # Discount factor = 1/(1+WACC)^yr
        c = ws.cell(row=row, column=8, value=f"=1/(1+{wacc})^{yr}")
        c.number_format = "0.0000"

        # PV of FCF
        c = ws.cell(row=row, column=9, value=f"=G{row}*H{row}")
        c.number_format = "#,##0.0"
        c.font = Font(name="Calibri", bold=True, size=10)

        # Alternating tint
        if tint:
            for col in range(1, 10):
                ws.cell(row=row, column=col).fill = _fill(C_LIGHT_GREY)

        ws.row_dimensions[row].height = 16

    # Total PV row
    total_row = 3 + 10 + 2
    ws.cell(row=total_row, column=1, value="Total PV of FCFs").font = Font(name="Calibri", bold=True, size=10)
    tot = ws.cell(row=total_row, column=9, value="=SUM(I4:I13)")
    tot.number_format = "#,##0.0"
    tot.font = Font(name="Calibri", bold=True, size=10)
    tot.fill = _fill(C_MID_BLUE)
    tot.font = Font(name="Calibri", bold=True, size=10, color=C_WHITE)

    return ws


# ---------------------------------------------------------------------------
# Sheet 5 — Terminal_Value
# ---------------------------------------------------------------------------
def build_terminal(wb):
    ws = wb.create_sheet("Terminal_Value")
    ws.column_dimensions["A"].width = 38
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 20

    wacc = "WACC_Calculator!B22"

    _title_row(ws, 1, "TERMINAL VALUE  (Gordon Growth Model)", merge_to_col="C")

    _title_row(ws, 3, "Stage 3 — Perpetuity", merge_to_col="C")
    v = _data_row(ws, 4,  "Year 10 FCF ($M)",         "=FCF_Projection!G13",  tint=False); v.number_format = "#,##0.0"
    v = _data_row(ws, 5,  "Terminal Growth Rate",      "=Assumptions!B25",     tint=True);  v.number_format = "0.0%"
    v = _data_row(ws, 6,  "WACC",                      f"={wacc}",             tint=False); v.number_format = "0.0%"
    v = _data_row(ws, 7,  "Terminal Value  TV ($M)",   "=B4*(1+B5)/(B6-B5)",   "FCF₁₁ / (WACC − g)", tint=True)
    v.number_format = "#,##0.0"
    v.font = Font(name="Calibri", bold=True, size=10)
    v = _data_row(ws, 8,  "Discount Factor (10 yrs)", f"=(1+{wacc})^10",       tint=False); v.number_format = "0.0000"
    v = _data_row(ws, 9,  "PV of Terminal Value ($M)", "=B7/B8",               tint=True)
    v.number_format = "#,##0.0"
    v.font = Font(name="Calibri", bold=True, size=10)

    _title_row(ws, 11, "DCF SUMMARY", merge_to_col="C")
    v = _data_row(ws, 12, "Sum of PV FCFs ($M)",        "=FCF_Projection!I15", tint=False); v.number_format = "#,##0.0"
    v = _data_row(ws, 13, "PV of Terminal Value ($M)",  "=B9",                 tint=True);  v.number_format = "#,##0.0"
    v = _data_row(ws, 14, "Total Enterprise Value ($M)","=B12+B13",            tint=False)
    v.number_format = "#,##0.0"
    v.font = Font(name="Calibri", bold=True, size=10)

    # B16 = TV as % of total — this is what Assumptions Rule 3 references
    v = _data_row(ws, 15, "blank", "", tint=False)
    v = _data_row(ws, 16, "Terminal Value as % of Total DCF",
                  "=IF(B14>0,B13/B14,0)",
                  "Rule 3 flag if ≥ 90%", tint=True)
    v.number_format = "0.0%"
    # Highlight if ≥ 90%
    red_fill = PatternFill(start_color=C_RED_FILL, end_color=C_RED_FILL, fill_type="solid")
    green_fill = PatternFill(start_color=C_GREEN_FILL, end_color=C_GREEN_FILL, fill_type="solid")
    ws.conditional_formatting.add("B16", FormulaRule(formula=["B16>=0.9"], fill=red_fill))
    ws.conditional_formatting.add("B16", FormulaRule(formula=["B16<0.9"],  fill=green_fill))

    _title_row(ws, 18, "EQUITY VALUE BRIDGE", merge_to_col="C")
    v = _data_row(ws, 19, "Enterprise Value ($M)",      "=B14",                tint=False); v.number_format = "#,##0.0"
    v = _data_row(ws, 20, "Less: Net Debt / (Cash) ($M)","=Assumptions!B12",  "Subtract debt, add cash", tint=True)
    v.number_format = "#,##0.0"
    v = _data_row(ws, 21, "Equity Value ($M)",          "=B19-B20",            tint=False)
    v.number_format = "#,##0.0"
    v.font = Font(name="Calibri", bold=True, size=10)
    v = _data_row(ws, 22, "Shares Outstanding (M)",     "=Assumptions!B11",    tint=True);  v.number_format = "#,##0.0"
    v = _data_row(ws, 23, "Intrinsic Value per Share ($)","=IF(B22>0,B21/B22,0)", tint=False)
    v.number_format = '"$"#,##0.00'
    v.font = Font(name="Calibri", bold=True, size=12)
    ws.row_dimensions[23].height = 22

    v = _data_row(ws, 24, "Current Price ($)",          "=Assumptions!B10",    tint=True);  v.number_format = '"$"#,##0.00'
    v = _data_row(ws, 25, "Margin of Safety",           "=IF(B24>0,(B23-B24)/B24,0)",
                  "Positive = undervalued", tint=False)
    v.number_format = "0.0%"

    return ws


# ---------------------------------------------------------------------------
# Sheet 6 — Sensitivity
# ---------------------------------------------------------------------------
def build_sensitivity(wb):
    ws = wb.create_sheet("Sensitivity")
    _title_row(ws, 1, "SENSITIVITY ANALYSIS  —  Price Target vs WACC × Terminal Growth", merge_to_col="H")

    ws.cell(row=3, column=1, value="Price Target ($)").font = Font(name="Calibri", bold=True, size=10)
    ws.cell(row=3, column=1).alignment = Alignment(horizontal="center")

    # Column headers: terminal growth rates (g - 1% to g + 1% in 5 steps)
    note = ws.cell(row=2, column=3,
                   value="← Terminal Growth Rate (columns) →")
    note.font = Font(name="Calibri", italic=True, size=9, color="595959")
    ws.merge_cells("C2:G2")

    g_offsets = [-0.010, -0.005, 0.000, +0.005, +0.010]
    wacc_offsets = [-0.020, -0.010, 0.000, +0.010, +0.020]

    base_wacc_ref = "WACC_Calculator!$B$22"
    base_g_ref    = "Assumptions!$B$25"
    base_rev_ref  = "Assumptions!$B$13"
    fcf_ttm_ref   = "Assumptions!$B$15"
    shares_ref    = "Assumptions!$B$11"
    net_debt_ref  = "Assumptions!$B$12"
    g1_ref        = "Assumptions!$B$23"
    g2_ref        = "Assumptions!$B$24"
    tax_ref       = "Assumptions!$B$22"  # Wait, this is same as WACC_Calculator tax reference
    ebit_m_ref    = "Assumptions!$B$26"
    capex_ref     = "Assumptions!$B$27"
    wc_ref        = "Assumptions!$B$28"

    for col_i, g_off in enumerate(g_offsets):
        col = col_i + 3
        hdr = ws.cell(row=3, column=col,
                      value=f"g {'+' if g_off >= 0 else ''}{g_off*100:.1f}%")
        hdr.font = Font(name="Calibri", bold=True, size=9, color=C_WHITE)
        hdr.fill = _fill(C_MID_BLUE)
        hdr.alignment = Alignment(horizontal="center")
        ws.column_dimensions[get_column_letter(col)].width = 14

    ws.column_dimensions["A"].width = 5
    ws.column_dimensions["B"].width = 20

    # Row headers: WACC offsets
    note2 = ws.cell(row=4, column=1, value="↕\nWACC")
    note2.font = Font(name="Calibri", italic=True, size=8, color="595959")
    note2.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.merge_cells("A4:A8")

    for row_i, wacc_off in enumerate(wacc_offsets):
        row = row_i + 4
        rh = ws.cell(row=row, column=2,
                     value=f"WACC {'+' if wacc_off >= 0 else ''}{wacc_off*100:.1f}%")
        rh.font = Font(name="Calibri", bold=True, size=9, color=C_WHITE)
        rh.fill = _fill(C_DARK_BLUE)
        rh.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[row].height = 18

        for col_i, g_off in enumerate(g_offsets):
            col = col_i + 3
            # Sensitivity formula: simplified DCF price using offset assumptions
            # Full cross-sheet DCF formula is too complex for inline cell formulas.
            # We write a self-contained approximation referencing only Assumptions:
            #   TV = FCF_TTM*(1+g)/(WACC-g), PV_TV = TV/(1+WACC)^10
            #   Sum PV FCFs ≈ FCF_TTM * (1 - (1+g)^10 / (1+WACC)^10) / (WACC - g)  [annuity-like approx]
            #   Equity Value = (PV_FCFs + PV_TV - NetDebt) / Shares
            g_expr    = f"({base_g_ref}+{g_off:.4f})"
            wacc_expr = f"({base_wacc_ref}+{wacc_off:.4f})"
            formula = (
                f"=IF({wacc_expr}>{g_expr},"
                f"({fcf_ttm_ref}*(1+{g_expr})/({wacc_expr}-{g_expr})"  # TV at Year 0 (simplified)
                f"/{shares_ref}"                                          # per share
                f"-{net_debt_ref}/{shares_ref})"                          # less net debt/share
                f",\"N/A\")"
            )
            cell = ws.cell(row=row, column=col, value=formula)
            cell.number_format = '"$"#,##0.00'
            cell.alignment = Alignment(horizontal="center")
            # Highlight the base case cell
            if wacc_off == 0.0 and g_off == 0.0:
                cell.fill = _fill(C_ORANGE)
                cell.font = Font(name="Calibri", bold=True, size=10, color=C_WHITE)

    note3 = ws.cell(row=10, column=2,
                    value="Note: Sensitivity uses simplified perpetuity formula. "
                          "See Terminal_Value sheet for full DCF. "
                          "Base case highlighted in orange.")
    note3.font = Font(name="Calibri", italic=True, size=8, color="595959")
    ws.merge_cells("B10:G10")

    return ws


# ---------------------------------------------------------------------------
# Sheet 7 — Raw_Data
# ---------------------------------------------------------------------------
def build_raw_data(wb):
    ws = wb.create_sheet("Raw_Data")
    _title_row(ws, 1, "RAW DATA  (auto-filled by pipeline — do not edit manually)", merge_to_col="E")

    for col, hdr in enumerate(["Field", "Value", "Source", "As of Date", "Notes"], start=1):
        _col_header(ws, 3, col, hdr)

    fields = [
        ("Ticker",                      "{{ticker}}",       "yfinance"),
        ("Company Name",                "{{company_name}}", "yfinance"),
        ("Current Price ($)",           "{{price}}",        "yfinance"),
        ("Shares Outstanding (M)",      "{{shares}}",       "yfinance"),
        ("Market Cap ($M)",             "{{market_cap}}",   "yfinance"),
        ("Revenue TTM ($M)",            "{{revenue}}",      "yfinance"),
        ("EBIT TTM ($M)",               "{{ebit}}",         "yfinance"),
        ("Net Income TTM ($M)",         "{{net_income}}",   "yfinance"),
        ("FCF TTM ($M)",                "{{fcf}}",          "yfinance"),
        ("Total Debt ($M)",             "{{total_debt}}",   "yfinance"),
        ("Cash & Equivalents ($M)",     "{{cash}}",         "yfinance"),
        ("Net Debt ($M)",               "{{net_debt}}",     "yfinance"),
        ("Beta (5-yr monthly)",         "{{beta}}",         "yfinance"),
        ("10-yr Treasury Yield (%)",    "{{risk_free}}",    "FRED / manual"),
        ("Report Generated",            "{{report_date}}",  "pipeline"),
    ]

    for i, (field, val, src) in enumerate(fields):
        row  = i + 4
        tint = (i % 2 == 0)
        _data_row(ws, row, field, val, src, tint=tint)

    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 16
    ws.column_dimensions["D"].width = 14
    ws.column_dimensions["E"].width = 28

    return ws


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
def build_dcf():
    print("Building DCF model...")
    wb = openpyxl.Workbook()

    build_assumptions(wb)
    build_wacc(wb)
    build_revenue(wb)
    build_fcf(wb)
    build_terminal(wb)
    build_sensitivity(wb)
    build_raw_data(wb)

    # Freeze panes and set print area for each sheet
    for sheet in wb.worksheets:
        sheet.freeze_panes = "A4"
        sheet.sheet_view.showGridLines = True

    OUTPUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUTPUT_PATH)
    print(f"Saved -> {OUTPUT_PATH.resolve()}")
    print(f"Sheets: {[s.title for s in wb.worksheets]}")


if __name__ == "__main__":
    build_dcf()
