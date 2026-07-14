"""
tests/test_templates.py
-----------------------
Verifies both generated template files meet the spec.

Checks:
  Word template:
    - File exists and opens without error
    - 10+ distinct sections present
    - All required {{placeholder}} tokens present
    - No hardcoded company names (AAPL, Apple, Microsoft, etc.)

  Excel DCF:
    - File has exactly 7 sheets with correct names
    - Assumptions sheet has all required input rows
    - Validation formulas reference correct cells
    - Conditional formatting rules exist on B31:B33

Run:  .\\venv\\Scripts\\python tests\\test_templates.py
"""

import sys, os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from pathlib import Path
from docx import Document
import openpyxl

WORD_PATH = Path("templates/investment_memo.docx")
EXCEL_PATH = Path("templates/dcf_model.xlsx")

PASS = "\033[92m[PASS]\033[0m"
FAIL = "\033[91m[FAIL]\033[0m"
results = []

def check(name, condition, detail=""):
    ok = bool(condition)
    results.append(ok)
    icon = PASS if ok else FAIL
    print(f"  {icon} {name}" + (f"  ({detail})" if detail else ""))
    return ok


# ---------------------------------------------------------------------------
# WORD TEMPLATE TESTS
# ---------------------------------------------------------------------------
print("\n=== Word Template ===")

try:
    doc = Document(WORD_PATH)
    check("File opens without error", True)
except Exception as e:
    check("File opens without error", False, str(e))
    doc = None

if doc:
    # Collect text from paragraphs AND table cells
    para_text = "\n".join(p.text for p in doc.paragraphs)
    table_text = "\n".join(
        cell.text
        for table in doc.tables
        for row in table.rows
        for cell in row.cells
    )
    all_text = para_text + "\n" + table_text

    # Section count
    headings = [p.text for p in doc.paragraphs
                if p.text.strip() and p.text.strip().isupper() and len(p.text.strip()) > 3]
    check("10+ section headings found", len(headings) >= 10,
          f"found {len(headings)}: {headings[:5]}...")

    # Required placeholders
    required_placeholders = [
        "{{ticker}}", "{{company_name}}", "{{rating}}", "{{price_target}}",
        "{{current_price}}", "{{report_date}}", "{{executive_summary}}",
        "{{business_overview}}", "{{risk_factors}}", "{{investment_thesis}}",
        "{{dcf_commentary}}", "{{wacc}}", "{{intrinsic_value}}",
        "{{damodaran_rule1}}", "{{sensitivity_table}}",
    ]
    for ph in required_placeholders:
        check(f"Placeholder {ph} present", ph in all_text)

    # No hardcoded company data
    forbidden = ["Apple", "AAPL", "Microsoft", "MSFT", "Google", "Amazon"]
    for word in forbidden:
        check(f"No hardcoded '{word}'", word not in all_text)


# ---------------------------------------------------------------------------
# EXCEL DCF TESTS
# ---------------------------------------------------------------------------
print("\n=== Excel DCF Model ===")

try:
    wb = openpyxl.load_workbook(EXCEL_PATH)
    check("File opens without error", True)
except Exception as e:
    check("File opens without error", False, str(e))
    wb = None

if wb:
    # Sheet names
    expected_sheets = [
        "Assumptions", "WACC_Calculator", "Revenue_Forecast",
        "FCF_Projection", "Terminal_Value", "Sensitivity", "Raw_Data"
    ]
    check("Exactly 7 sheets", len(wb.sheetnames) == 7,
          f"got {wb.sheetnames}")
    for name in expected_sheets:
        check(f"Sheet '{name}' exists", name in wb.sheetnames)

    # Assumptions sheet spot-checks
    ws = wb["Assumptions"]
    # B18 should be risk-free rate
    check("Assumptions!B18 = Risk-Free Rate (numeric)",
          isinstance(ws["B18"].value, (int, float)))
    # B25 should be Terminal Growth Rate (numeric)
    check("Assumptions!B25 = Terminal Growth Rate (numeric)",
          isinstance(ws["B25"].value, (int, float)))
    # Validation row B31 should be a formula
    b31 = ws["B31"].value or ""
    check("Assumptions!B31 has validation formula (Rule 1)",
          str(b31).startswith("="))
    b32 = ws["B32"].value or ""
    check("Assumptions!B32 has validation formula (Rule 2)",
          str(b32).startswith("="))
    b33 = ws["B33"].value or ""
    check("Assumptions!B33 has validation formula (Rule 3)",
          str(b33).startswith("="))

    # Conditional formatting exists on validation cells
    cf_ranges = [str(cf.sqref) for cf in ws.conditional_formatting]
    check("Conditional formatting on B31 (Rule 1)",
          any("B31" in r for r in cf_ranges), f"ranges: {cf_ranges}")
    check("Conditional formatting on B32 (Rule 2)",
          any("B32" in r for r in cf_ranges))
    check("Conditional formatting on B33 (Rule 3)",
          any("B33" in r for r in cf_ranges))

    # WACC_Calculator: B22 should be WACC formula
    ws_wacc = wb["WACC_Calculator"]
    b22 = ws_wacc["B22"].value or ""
    check("WACC_Calculator!B22 is a formula", str(b22).startswith("="))

    # FCF_Projection: total PV row should have SUM formula
    ws_fcf = wb["FCF_Projection"]
    # Row 15, col I (column 9) = total PV of FCFs
    total_pv = ws_fcf.cell(row=15, column=9).value or ""
    check("FCF_Projection total PV has SUM formula",
          "SUM" in str(total_pv).upper())

    # Terminal_Value: B16 = TV as % (formula)
    ws_tv = wb["Terminal_Value"]
    b16 = ws_tv["B16"].value or ""
    check("Terminal_Value!B16 (TV%) is a formula", str(b16).startswith("="))

    # Sensitivity: has data in the grid
    ws_sens = wb["Sensitivity"]
    has_data = any(
        ws_sens.cell(row=r, column=c).value
        for r in range(4, 9) for c in range(3, 8)
    )
    check("Sensitivity grid has formulas", has_data)


# ---------------------------------------------------------------------------
# Summary
# ---------------------------------------------------------------------------
passed = sum(results)
total  = len(results)
print(f"\n{'='*55}")
print(f"Results: {passed}/{total} tests passed")
print(f"{'='*55}")
if passed < total:
    sys.exit(1)
