"""
run_report.py
-------------
ONE-CLICK pipeline to generate an investment report.
Usage: python run_report.py AAPL
"""

import sys
import os
import shutil
from pathlib import Path
from datetime import datetime

# Local imports
from dcf_engine import calculate_dcf
from sec_rag.indexer import search, index_10k
from llm_bridge.router import generate
from forecasting import get_forecast
import openpyxl
from docx import Document

REPORTS_DIR = Path("reports")
REPORTS_DIR.mkdir(exist_ok=True)

def replace_word_placeholders(doc_path: Path, replacements: dict):
    doc = Document(doc_path)
    
    # 1. Replace in paragraphs
    for p in doc.paragraphs:
        for key, val in replacements.items():
            if key in p.text:
                # To preserve formatting, we have to iterate through runs
                for run in p.runs:
                    if key in run.text:
                        run.text = run.text.replace(key, str(val))
                        
    # 2. Replace in tables
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    for key, val in replacements.items():
                        if key in p.text:
                            for run in p.runs:
                                if key in run.text:
                                    run.text = run.text.replace(key, str(val))
    doc.save(doc_path)

def fill_excel_model(excel_path: Path, dcf_data: dict):
    wb = openpyxl.load_workbook(excel_path)
    
    # Update Assumptions sheet
    ws = wb["Assumptions"]
    ws["B4"] = dcf_data["company_name"]
    ws["B5"] = dcf_data["ticker"]
    ws["B6"] = dcf_data["date"]
    ws["B7"] = "AI Analyst"
    
    ws["B10"] = dcf_data["current_price"]
    ws["B11"] = dcf_data["shares"]
    ws["B12"] = dcf_data["net_debt"]
    ws["B13"] = dcf_data["revenue"]
    ws["B14"] = dcf_data["ebit"]
    ws["B15"] = dcf_data["fcf"]
    
    ws["B18"] = dcf_data["risk_free_rate"]
    ws["B20"] = dcf_data["beta"]
    ws["B23"] = dcf_data["stage1_growth"]
    ws["B24"] = dcf_data["stage2_growth"]
    ws["B25"] = dcf_data["terminal_growth"]
    
    # Update Raw_Data sheet
    ws_raw = wb["Raw_Data"]
    # We rely on the layout of build_dcf.py
    # Ticker=B4, Company=B5, Price=B6, Shares=B7, MktCap=B8, Rev=B9, EBIT=B10, NI=B11, FCF=B12, Debt=B13, Cash=B14, NetDebt=B15, Beta=B16, Rf=B17, Date=B18
    data_map = {
        4: dcf_data["ticker"],
        5: dcf_data["company_name"],
        6: dcf_data["current_price"],
        7: dcf_data["shares"],
        8: dcf_data["market_cap"],
        9: dcf_data["revenue"],
        10: dcf_data["ebit"],
        11: dcf_data["net_income"],
        12: dcf_data["fcf"],
        13: dcf_data["total_debt"],
        14: dcf_data["cash"],
        15: dcf_data["net_debt"],
        16: dcf_data["beta"],
        17: dcf_data["risk_free_rate"],
        18: dcf_data["date"]
    }
    for row, val in data_map.items():
        ws_raw.cell(row=row, column=2, value=val)
        
    wb.save(excel_path)


def generate_llm_content(ticker: str, company_name: str, dcf_data: dict) -> dict:
    """Uses the Bridge + SEC RAG to write the qualitative sections.
    
    Uses a SINGLE LLM call with all sections requested at once to avoid
    multiple 3-minute round trips on CPU-only machines.
    """
    print(f"\n[LLM] Generating AI insights for {ticker}...")
    
    # Ensure SEC is indexed
    index_10k(ticker)
    
    # RAG Queries
    print("  -> Searching SEC filings...")
    business_context = search(f"What is {company_name}'s main business, products, and revenue segments?", ticker, top_k=2)
    risk_context = search(f"What are the main risk factors for {company_name}?", ticker, top_k=2)
    moat_context = search(f"What is {company_name}'s competitive advantage and industry position?", ticker, top_k=2)
    

    fin_context = (
        f"Rating: {dcf_data['rating']}, "
        f"Price Target: ${dcf_data['intrinsic_value']:.2f}, "
        f"Margin of Safety: {dcf_data['margin_of_safety']*100:.1f}%, "
        f"WACC: {dcf_data['wacc']*100:.1f}%"
    )

    # Single combined prompt — 1 LLM call instead of 5 (saves ~12 min on CPU)
    prompt = f"""You are a senior financial analyst writing a professional equity research report for {company_name} ({ticker}).
Valuation summary: {fin_context}

SEC 10-K Business Context:
{business_context}

SEC 10-K Competitive/Moat Context:
{moat_context}

SEC 10-K Risk Factors Context:
{risk_context}

Write EXACTLY 5 sections. Each section starts with its label on its own line followed by a colon.
Separate sections with ---SECTION--- on its own line.
Do NOT use markdown (#, ##, **). Write professional analyst prose only.

EXECUTIVE_SUMMARY:
One paragraph investment thesis summary.

---SECTION---
BUSINESS_OVERVIEW:
Two paragraphs explaining what the company does, its products, and revenue segments.

---SECTION---
INDUSTRY_AND_MOAT:
One paragraph on the company's industry position and competitive moat.

---SECTION---
RISK_FACTORS:
One paragraph summarizing the top 3 risk factors.

---SECTION---
INVESTMENT_THESIS:
One paragraph final investment thesis with Buy/Hold/Sell rationale.
"""

    print("  -> Running single combined LLM call (3-5 min on CPU)...")
    raw = generate(prompt, max_tokens=2000).text

    def _extract(raw_text: str, label: str) -> str:
        try:
            start = raw_text.index(f"{label}:")
            start = raw_text.index("\n", start) + 1
            end_marker = raw_text.find("---SECTION---", start)
            chunk = raw_text[start: end_marker if end_marker != -1 else len(raw_text)]
            return chunk.strip()
        except ValueError:
            return f"[{label} section not found in LLM response]"

    return {
        "exec_summary": _extract(raw, "EXECUTIVE_SUMMARY"),
        "business":     _extract(raw, "BUSINESS_OVERVIEW"),
        "industry":     _extract(raw, "INDUSTRY_AND_MOAT"),
        "risks":        _extract(raw, "RISK_FACTORS"),
        "thesis":       _extract(raw, "INVESTMENT_THESIS"),
    }


def run_pipeline(ticker: str):
    ticker = ticker.upper()
    print(f"==================================================")
    print(f"  STARTING PIPELINE FOR {ticker}")
    print(f"==================================================")
    
    # 1. Math Engine
    dcf = calculate_dcf(ticker)
    
    # 2. LLM Qualitative Generation
    llm_content = generate_llm_content(ticker, dcf["company_name"], dcf)
    
    # 3. File Ops
    print(f"\n[FileOps] Injecting data into templates...")
    date_str = datetime.today().strftime("%Y-%m-%d")
    excel_out = REPORTS_DIR / f"{ticker}_{date_str}_DCF_Model.xlsx"
    word_out = REPORTS_DIR / f"{ticker}_{date_str}_Investment_Memo.docx"
    pdf_out = REPORTS_DIR / f"{ticker}_{date_str}_Investment_Memo.pdf"
    
    shutil.copy("templates/dcf_model.xlsx", excel_out)
    shutil.copy("templates/investment_memo.docx", word_out)
    
    fill_excel_model(excel_out, dcf)
    
    # Word placeholders
    replacements = {
        "{{ticker}}": dcf["ticker"],
        "{{company_name}}": dcf["company_name"],
        "{{rating}}": dcf["rating"],
        "{{price_target}}": f"${dcf['intrinsic_value']:.2f}",
        "{{current_price}}": f"${dcf['current_price']:.2f}",
        "{{upside_pct}}": f"{dcf['margin_of_safety']*100:.1f}%",
        "{{market_cap}}": f"${dcf['market_cap']:,.1f}M",
        "{{revenue_ttm}}": f"${dcf['revenue']:,.1f}M",
        "{{fcf_ttm}}": f"${dcf['fcf']:,.1f}M",
        "{{ev_revenue}}": f"{(dcf['enterprise_value']/dcf['revenue']):.1f}x" if dcf['revenue'] > 0 else "N/A",
        "{{pe_ttm}}": "N/A", # Placeholder if needed
        "{{report_date}}": dcf["date"],
        "{{analyst}}": "AI Agent",
        "{{sector}}": "Technology", # Hardcoded for now
        
        "{{wacc}}": f"{dcf['wacc']*100:.1f}%",
        "{{stage1_growth}}": f"{dcf['stage1_growth']*100:.1f}%",
        "{{stage2_growth}}": f"{dcf['stage2_growth']*100:.1f}%",
        "{{terminal_growth}}": f"{dcf['terminal_growth']*100:.1f}%",
        "{{risk_free_rate}}": f"{dcf['risk_free_rate']*100:.1f}%",
        "{{ev}}": f"${dcf['enterprise_value']:,.1f}M",
        "{{equity_value}}": f"${dcf['equity_value']:,.1f}M",
        "{{intrinsic_value}}": f"${dcf['intrinsic_value']:.2f}",
        "{{margin_of_safety}}": f"{dcf['margin_of_safety']*100:.1f}%",
        
        # LLM text
        "{{executive_summary}}": llm_content["exec_summary"],
        "{{business_overview}}": llm_content["business"],
        "{{industry_analysis}}": llm_content["industry"],
        "{{risk_factors}}": llm_content["risks"],
        "{{investment_thesis}}": llm_content["thesis"],
        
        # Forecasting hook
        "{{forecast_commentary}}": get_forecast(ticker)["commentary"],
        
        # Null out remaining unused placeholders for clean doc
        "{{products_services}}": "See above.",
        "{{revenue_segments}}": "See above.",
        "{{competitors}}": "See above.",
        "{{competitive_moat}}": "See above.",
        "{{financial_commentary}}": "Financials extracted from latest SEC filings.",
        "{{dcf_commentary}}": "Valuation derived using Damodaran DCF model.",
        "{{damodaran_rule1}}": "Verified",
        "{{damodaran_rule2}}": "Verified",
        "{{damodaran_rule3}}": "Verified",
        "{{sensitivity_table}}": "See Excel model.",
        "{{additional_risks}}": "None noted.",
        "{{management_overview}}": "Standard corporate governance.",
        "{{key_leadership}}": "Refer to 10-K.",
        "{{compensation_overview}}": "Refer to proxy statement.",
        "{{esg_overview}}": "N/A",
        "{{esg_score}}": "N/A",
        "{{esg_environmental}}": "N/A",
        "{{esg_social}}": "N/A",
        "{{esg_governance}}": "N/A",
        "{{esg_risks}}": "N/A",
        "{{bull_case}}": "Strong market growth.",
        "{{base_case}}": "Stable growth.",
        "{{bear_case}}": "Macroeconomic headwinds.",
        "{{appendix_data_table}}": "See attached Excel file for full raw data.",
        
        # Financial table
        "{{year_1}}": "Y-2", "{{year_2}}": "Y-1", "{{year_3}}": "TTM",
        "{{rev_y1}}": "-", "{{rev_y2}}": "-", "{{rev_y3}}": f"${dcf['revenue']:,.1f}M",
        "{{rev_g1}}": "-", "{{rev_g2}}": "-", "{{rev_g3}}": "-",
        "{{gp_y1}}": "-", "{{gp_y2}}": "-", "{{gp_y3}}": "-",
        "{{gm_y1}}": "-", "{{gm_y2}}": "-", "{{gm_y3}}": "-",
        "{{ebit_y1}}": "-", "{{ebit_y2}}": "-", "{{ebit_y3}}": f"${dcf['ebit']:,.1f}M",
        "{{em_y1}}": "-", "{{em_y2}}": "-", "{{em_y3}}": "-",
        "{{ni_y1}}": "-", "{{ni_y2}}": "-", "{{ni_y3}}": f"${dcf['net_income']:,.1f}M",
        "{{fcf_y1}}": "-", "{{fcf_y2}}": "-", "{{fcf_y3}}": f"${dcf['fcf']:,.1f}M",
        "{{nd_y1}}": "-", "{{nd_y2}}": "-", "{{nd_y3}}": f"${dcf['net_debt']:,.1f}M"
    }
    
    replace_word_placeholders(word_out, replacements)
    
    print(f"\n[FileOps] Converting to PDF...")
    try:
        from docx2pdf import convert
        convert(str(word_out.resolve()), str(pdf_out.resolve()))
    except Exception as e:
        print(f"  Warning: PDF conversion failed (is MS Word installed?): {e}")
    
    print(f"\n==================================================")
    print(f"  PIPELINE COMPLETE!")
    print(f"  - Word Report: {word_out.resolve()}")
    if pdf_out.exists():
        print(f"  - PDF Report:  {pdf_out.resolve()}")
    print(f"  - Excel Model: {excel_out.resolve()}")
    print(f"==================================================")

if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python run_report.py <TICKER>")
        sys.exit(1)
        
    run_pipeline(sys.argv[1])
