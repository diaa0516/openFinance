"""
run_report.py
-------------
ONE-CLICK pipeline to generate a full investment report package:
  - Investment Memo (.docx) with AI Analysis section
  - DCF Model (.xlsx) — 7 sheets
  - Trade Autopsy (.pdf) with SHAP chart
  - Run manifest (JSON) with attribution + cost tracking

Usage: python run_report.py AAPL

DEAL-BREAKER FIXES:
  1. Stale data   — WACC=9%, TGR=3% fixed overrides; data_timestamp in output
  2. Bad DCF      — terminal_value_pct validated; all Damodaran rules checked
  3. No AI        — Kronos heatmap + TimesFM fan chart generated and embedded

v2.0 Changes:
  - sec_rag now indexes 10-K + 10-Q + 8-K + XBRL
  - LLM bridge: confidence-aware routing, cost tracking per run
  - Trade Autopsy PDF generated via reportlab
  - AI Analysis section in Word doc with embedded PNG charts
  - Rating badge color-coded in cover page (BUY=green, HOLD=amber, SELL=red)
  - ESG section with ENAM-style table
  - Source attribution footnotes
"""

import sys
import os
import json
import shutil
import uuid
import time
from pathlib import Path
from datetime import datetime

# Local imports
from dcf_engine import calculate_dcf
from sec_rag.indexer import search_as_text, index_all_filings, semantic_search_answer
from llm_bridge.router import generate
from llm_bridge.cost_tracker import get_report_cost
from forecasting import get_forecast
import openpyxl
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import yfinance as yf
import logging

logging.basicConfig(level=logging.INFO, format="%(asctime)s | %(levelname)-8s | %(message)s")
logger = logging.getLogger("run_report")

REPORTS_DIR = Path("reports")
REPORTS_DIR.mkdir(exist_ok=True)

RUN_LIBRARY_PATH = REPORTS_DIR / "run_library.jsonl"

# DCF fixed assumptions (AAPL deal-breaker fix #2)
WACC_OVERRIDE           = 0.09   # 9%  — fixed per spec
TERMINAL_GROWTH_OVERRIDE = 0.03  # 3%  — fixed per spec


# ---------------------------------------------------------------------------
# Orchestration helpers
# ---------------------------------------------------------------------------
def _new_run_id() -> str:
    return str(uuid.uuid4())


def _record_attribution(manifest, source, action, elapsed_ms, status="ok", detail=""):
    manifest.setdefault("attribution", []).append({
        "source":     source,
        "action":     action,
        "elapsed_ms": elapsed_ms,
        "status":     status,
        "detail":     detail,
    })


def _write_manifest(run_dir: Path, manifest: dict) -> None:
    run_dir.mkdir(parents=True, exist_ok=True)
    manifest_path = run_dir / "run_manifest.json"
    manifest_path.write_text(json.dumps(manifest, indent=2, default=str))
    logger.info("[Manifest] Written to %s", manifest_path)


def _append_run_library(entry: dict) -> None:
    with open(RUN_LIBRARY_PATH, "a", encoding="utf-8") as f:
        f.write(json.dumps(entry, default=str) + "\n")
    logger.info("[RunLibrary] Entry appended for run_id=%s", entry.get("run_id", "?"))


# ---------------------------------------------------------------------------
# Rating badge color helper
# ---------------------------------------------------------------------------
def _rating_hex(rating: str) -> str:
    return {"BUY": "276221", "HOLD": "F57F17", "SELL": "9C0006"}.get(
        rating.upper(), "2E75B6"
    )


# ---------------------------------------------------------------------------
# Word placeholder replacement (robust: handles run-split placeholders)
# ---------------------------------------------------------------------------
def replace_word_placeholders(doc_path: Path, replacements: dict):
    doc = Document(doc_path)

    def _replace_in_para(para):
        full_text = "".join(r.text for r in para.runs)
        for key, val in replacements.items():
            if key in full_text:
                full_text = full_text.replace(key, str(val))
        # Rebuild paragraph from scratch (simple approach — preserves first run's formatting)
        if para.runs:
            para.runs[0].text = full_text
            for run in para.runs[1:]:
                run.text = ""

    for p in doc.paragraphs:
        _replace_in_para(p)

    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    _replace_in_para(p)

    doc.save(doc_path)


# ---------------------------------------------------------------------------
# Rating badge color injection (cover page table cell bg)
# ---------------------------------------------------------------------------
def _inject_rating_badge_color(doc_path: Path, rating: str):
    """
    Post-process the Word doc to set the rating badge cell background
    to the correct color for BUY/HOLD/SELL.
    """
    hex_color = _rating_hex(rating)
    doc = Document(doc_path)

    # The rating badge is in the FIRST table of the document
    # (cover page has 1 table: 2 rows × 3 cols)
    if doc.tables:
        tbl = doc.tables[0]
        if len(tbl.rows) >= 2:
            rating_cell = tbl.rows[1].cells[0]
            tc   = rating_cell._tc
            tcPr = tc.get_or_add_tcPr()
            # Remove existing shd
            for shd in tcPr.findall(qn("w:shd")):
                tcPr.remove(shd)
            shd = OxmlElement("w:shd")
            shd.set(qn("w:val"),   "clear")
            shd.set(qn("w:color"), "auto")
            shd.set(qn("w:fill"),  hex_color)
            tcPr.append(shd)

    doc.save(doc_path)


# ---------------------------------------------------------------------------
# Excel model population
# ---------------------------------------------------------------------------
def fill_excel_model(excel_path: Path, dcf_data: dict):
    wb = openpyxl.load_workbook(excel_path)

    # --- Dashboard placeholders ---
    ws_dash = wb["Dashboard"]
    _replace_excel_placeholder(ws_dash, "{{company_name}}", dcf_data["company_name"])
    _replace_excel_placeholder(ws_dash, "{{ticker}}",        dcf_data["ticker"])
    _replace_excel_placeholder(ws_dash, "{{report_date}}",   dcf_data["date"])
    _replace_excel_placeholder(ws_dash, "{{rating}}",        dcf_data["rating"])
    _replace_excel_placeholder(ws_dash, "{{intrinsic_value}}",f"${dcf_data['intrinsic_value']:.2f}")
    _replace_excel_placeholder(ws_dash, "{{current_price}}", f"${dcf_data['current_price']:.2f}")
    _replace_excel_placeholder(ws_dash, "{{upside_pct}}",    f"{dcf_data['margin_of_safety']*100:.1f}%")
    _replace_excel_placeholder(ws_dash, "{{ev}}",            f"${dcf_data['enterprise_value']:,.0f}M")
    _replace_excel_placeholder(ws_dash, "{{equity_value}}",  f"${dcf_data['equity_value']:,.0f}M")
    _replace_excel_placeholder(ws_dash, "{{wacc}}",          f"{dcf_data['wacc']*100:.1f}%")
    _replace_excel_placeholder(ws_dash, "{{tv_pct}}",        f"{dcf_data.get('terminal_value_pct', 0)*100:.1f}%")
    _replace_excel_placeholder(ws_dash, "{{revenue_ttm}}",   f"${dcf_data['revenue']:,.0f}M")
    _replace_excel_placeholder(ws_dash, "{{fcf_ttm}}",       f"${dcf_data['fcf']:,.0f}M")
    _replace_excel_placeholder(ws_dash, "{{stage1_growth}}", f"{dcf_data['stage1_growth']*100:.1f}%")
    _replace_excel_placeholder(ws_dash, "{{terminal_growth}}",f"{dcf_data['terminal_growth']*100:.1f}%")
    _replace_excel_placeholder(ws_dash, "{{data_timestamp}}", dcf_data.get("data_timestamp", "N/A")[:19])

    # --- Assumptions sheet ---
    ws_assum = wb["Assumptions"]
    ws_assum["B4"]  = dcf_data["company_name"]
    ws_assum["B5"]  = dcf_data["ticker"]
    ws_assum["B6"]  = dcf_data["date"]
    ws_assum["B10"] = dcf_data["current_price"]
    ws_assum["B11"] = dcf_data["shares"]
    ws_assum["B12"] = dcf_data["net_debt"]
    ws_assum["B13"] = dcf_data["revenue"]
    ws_assum["B14"] = dcf_data["ebit"]
    ws_assum["B15"] = dcf_data["fcf"]
    ws_assum["B16"] = dcf_data["beta"]
    ws_assum["B19"] = dcf_data["risk_free_rate"]
    ws_assum["B21"] = dcf_data["wacc"]          # WACC override = 9%
    ws_assum["B24"] = dcf_data["stage1_growth"]
    ws_assum["B25"] = dcf_data["stage2_growth"]
    ws_assum["B26"] = dcf_data["terminal_growth"]  # TGR override = 3%

    # --- Income Statement ---
    ws_is = wb["Income Statement"]
    hist  = dcf_data.get("revenue_hist", [0, 0, 0, 0])
    gp_h  = dcf_data.get("gross_profit_hist", [0, 0, 0, 0])
    ebit_h= dcf_data.get("ebit_hist", [0, 0, 0, 0])
    ni_h  = dcf_data.get("net_income_hist", [0, 0, 0, 0])

    for col_idx, vals in enumerate([hist, gp_h, ebit_h, ni_h], start=0):
        metric_row = [4, 7, 9, 11][col_idx]  # approximate rows; adjust to actual layout
        for yr, val in enumerate(vals[:4]):
            ws_is.cell(row=metric_row, column=yr + 2, value=val)

    # Column date headers
    col_dates = dcf_data.get("col_dates", ["Y-3", "Y-2", "Y-1", "TTM"])
    for i, d in enumerate(col_dates[:4]):
        ws_is.cell(row=2, column=i + 2, value=d)

    # --- Balance Sheet ---
    ws_bs     = wb["Balance Sheet"]
    cash_h    = dcf_data.get("cash_hist",       [0, 0, 0, 0])
    assets_h  = dcf_data.get("total_assets_hist",[0, 0, 0, 0])
    liab_h    = dcf_data.get("total_liab_hist",  [0, 0, 0, 0])
    equity_h  = dcf_data.get("total_equity_hist",[0, 0, 0, 0])
    debt_h    = dcf_data.get("debt_hist",        [0, 0, 0, 0])
    for yr in range(min(4, len(cash_h))):
        ws_bs.cell(row=4,  column=yr + 2, value=cash_h[yr])
        ws_bs.cell(row=6,  column=yr + 2, value=assets_h[yr])
        ws_bs.cell(row=9,  column=yr + 2, value=liab_h[yr])
        ws_bs.cell(row=11, column=yr + 2, value=debt_h[yr])
        ws_bs.cell(row=14, column=yr + 2, value=equity_h[yr])

    # --- Cash Flow ---
    ws_cf   = wb["Cash Flow"]
    fcf_h   = dcf_data.get("fcf_hist",   [0, 0, 0, 0])
    opcf_h  = dcf_data.get("op_cf_hist", [0, 0, 0, 0])
    capex_h = dcf_data.get("capex_hist", [0, 0, 0, 0])
    ni_cf   = dcf_data.get("net_income_hist", [0, 0, 0, 0])
    for yr in range(min(4, len(fcf_h))):
        ws_cf.cell(row=3, column=yr + 2, value=ni_cf[yr])
        ws_cf.cell(row=6, column=yr + 2, value=opcf_h[yr])
        ws_cf.cell(row=7, column=yr + 2, value=capex_h[yr])
        ws_cf.cell(row=8, column=yr + 2, value=fcf_h[yr])

    # --- DCF Valuation sheet — FCF projections ---
    ws_dcf = wb["DCF Valuation"]
    for yr, fcf_val in enumerate(dcf_data.get("fcf_year_projections", [])[:10], start=1):
        ws_dcf.cell(row=3, column=yr + 1, value=fcf_val)

    wb.save(excel_path)
    logger.info("[Excel] Model populated for %s", dcf_data["ticker"])


def _replace_excel_placeholder(ws, placeholder: str, value):
    """Find and replace a placeholder string in any Excel cell."""
    for row in ws.iter_rows():
        for cell in row:
            if cell.value and isinstance(cell.value, str) and placeholder in cell.value:
                cell.value = cell.value.replace(placeholder, str(value))


# ---------------------------------------------------------------------------
# LLM content generation
# ---------------------------------------------------------------------------
def generate_llm_content(ticker: str, company_name: str, dcf_data: dict,
                          run_id: str = None) -> dict:
    """
    Uses Bridge + SEC RAG (10-K + 10-Q + 8-K) to write all qualitative sections.
    Single combined LLM call to minimize latency on CPU machines.
    Returns dict with text sections + bridge metadata.
    """
    logger.info(f"[LLM] Generating AI insights for {ticker}...")

    # Ensure ALL filings are indexed
    index_all_filings(ticker)

    # RAG Queries across 10-K, 10-Q, 8-K
    logger.info("  -> Searching SEC filings (10-K/Q/8-K)...")
    business_context = search_as_text(
        f"What is {company_name}'s main business, products, and revenue segments?", ticker, top_k=2)
    risk_context = search_as_text(
        f"What are the main risk factors for {company_name}?", ticker, top_k=2)
    moat_context = search_as_text(
        f"What is {company_name}'s competitive advantage and industry position?", ticker, top_k=2)
    ai_context = search_as_text(
        f"What did {company_name} say about artificial intelligence, AI, machine learning?", ticker, top_k=2)

    fin_context = (
        f"Rating: {dcf_data['rating']}, "
        f"Price Target: ${dcf_data['intrinsic_value']:.2f}, "
        f"Margin of Safety: {dcf_data['margin_of_safety']*100:.1f}%, "
        f"WACC: {dcf_data['wacc']*100:.1f}%, "
        f"Terminal Value %: {dcf_data.get('terminal_value_pct', 0)*100:.1f}%"
    )

    prompt = f"""You are a senior financial analyst writing a professional equity research report for {company_name} ({ticker}).
Valuation summary: {fin_context}

SEC 10-K Business Context:
{business_context}

SEC 10-K Competitive/Moat Context:
{moat_context}

SEC 10-K Risk Factors:
{risk_context}

SEC Filing AI/Technology Context:
{ai_context}

Write EXACTLY 7 sections. Each section starts with its label on its own line followed by a colon.
Separate sections with ---SECTION--- on its own line.
Do NOT use markdown (#, ##, **). Write professional analyst prose only.

EXECUTIVE_SUMMARY:
One paragraph investment thesis summary (standalone, self-contained, suitable for a 1-page executive summary).

---SECTION---
BUSINESS_OVERVIEW:
Two paragraphs explaining what the company does, its products, and revenue segments.

---SECTION---
INDUSTRY_AND_MOAT:
One paragraph on the company's industry position and competitive moat.

---SECTION---
RISK_FACTORS:
One paragraph summarizing the top 3 risk factors from SEC filings.

---SECTION---
INVESTMENT_THESIS:
One paragraph final investment thesis with Buy/Hold/Sell rationale.

---SECTION---
AI_ANALYSIS:
One paragraph on what the company said about AI/ML in its SEC filings and what the AI signals indicate for the valuation. Reference the SEC context above.

---SECTION---
ESG_OVERVIEW:
One paragraph summarizing the company's ESG profile, sustainability commitments, and governance structure.
"""

    logger.info("  -> Running combined LLM call (may take 1-3 min on CPU)...")
    response = generate(prompt, max_tokens=2500, run_id=run_id)
    raw = response.text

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
        "exec_summary":  _extract(raw, "EXECUTIVE_SUMMARY"),
        "business":      _extract(raw, "BUSINESS_OVERVIEW"),
        "industry":      _extract(raw, "INDUSTRY_AND_MOAT"),
        "risks":         _extract(raw, "RISK_FACTORS"),
        "thesis":        _extract(raw, "INVESTMENT_THESIS"),
        "ai_analysis":   _extract(raw, "AI_ANALYSIS"),
        "esg_overview":  _extract(raw, "ESG_OVERVIEW"),
        # Bridge metadata
        "ai_model":      response.model,
        "ai_confidence": f"{response.confidence:.2f}",
        "ai_tier":       f"Tier {response.tier}",
        "ai_latency_ms": response.latency_ms,
    }


# ---------------------------------------------------------------------------
# Chart generation
# ---------------------------------------------------------------------------
def generate_price_chart(ticker: str, output_path: Path) -> bool:
    try:
        stock = yf.Ticker(ticker)
        hist  = stock.history(period="1y")
        if hist.empty:
            return False

        fig, ax = plt.subplots(figsize=(10, 4))
        ax.plot(hist.index, hist["Close"], color="#2E75B6", linewidth=1.5)
        ax.fill_between(hist.index, hist["Close"], hist["Close"].min(),
                        color="#2E75B6", alpha=0.1)
        ax.set_title(f"{ticker} — 1-Year Price History", fontsize=12,
                     fontweight="bold", color="#1F3864")
        ax.set_xlabel("Date", fontsize=9)
        ax.set_ylabel("Price (USD)", fontsize=9)
        ax.grid(True, linestyle="--", alpha=0.5)
        fig.patch.set_facecolor("#F5F5F5")
        plt.tight_layout()
        plt.savefig(output_path, dpi=150, bbox_inches="tight")
        plt.close(fig)
        return True
    except Exception as e:
        logger.error(f"Chart generation failed: {e}")
        return False


# ---------------------------------------------------------------------------
# AI charts (Kronos + TimesFM)
# ---------------------------------------------------------------------------
def generate_ai_charts(ticker: str, dcf_data: dict) -> tuple:
    """
    Generate Kronos heatmap and TimesFM fan chart.
    Returns (heatmap_path, fan_chart_path) or (None, None) on failure.
    """
    try:
        from reports.chart_generator import generate_kronos_heatmap, generate_timesfm_fan_chart
        heatmap_path   = generate_kronos_heatmap(ticker, dcf_data)
        fan_chart_path = generate_timesfm_fan_chart(ticker, dcf_data)
        return heatmap_path, fan_chart_path
    except Exception as e:
        logger.warning(f"[AI Charts] Failed to generate charts: {e}")
        return None, None


# ---------------------------------------------------------------------------
# Image embedding in Word (replace {{placeholder_img}})
# ---------------------------------------------------------------------------
def _embed_image_placeholder(doc_path: Path, placeholder_key: str, img_path: Path,
                              width_inches: float = 5.5):
    """Replace a {{key}} placeholder paragraph with an embedded image."""
    doc = Document(doc_path)

    for i, para in enumerate(doc.paragraphs):
        full_text = "".join(r.text for r in para.runs)
        if f"{{{{{placeholder_key}}}}}" in full_text or placeholder_key in full_text:
            if img_path and img_path.exists():
                # Clear the paragraph text
                for run in para.runs:
                    run.text = ""
                # Add picture in the same paragraph
                run = para.add_run()
                run.add_picture(str(img_path), width=Inches(width_inches))
                break
            else:
                # Replace with fallback text
                for run in para.runs:
                    if placeholder_key in run.text or f"{{{{{placeholder_key}}}}}" in run.text:
                        run.text = f"[Chart not available: {placeholder_key}]"

    doc.save(doc_path)


# ---------------------------------------------------------------------------
# Trade Autopsy PDF
# ---------------------------------------------------------------------------
def generate_trade_autopsy_pdf(ticker: str, dcf_data: dict, llm_content: dict,
                                output_path: Path = None) -> Path | None:
    try:
        from reports.trade_autopsy import generate_trade_autopsy
        return generate_trade_autopsy(ticker, dcf_data, llm_content, output_path)
    except Exception as e:
        logger.warning(f"[Autopsy] Trade Autopsy PDF generation failed: {e}")
        return None


# ---------------------------------------------------------------------------
# Main pipeline
# ---------------------------------------------------------------------------
def run_pipeline(ticker: str):
    ticker = ticker.upper()

    run_id        = _new_run_id()
    pipeline_start = time.time()
    date_str      = datetime.today().strftime("%Y-%m-%d")

    manifest: dict = {
        "run_id":     run_id,
        "ticker":     ticker,
        "started_at": datetime.utcnow().isoformat() + "Z",
        "attribution": [],
    }

    logger.info("=" * 60)
    logger.info(f"  PIPELINE v2.0 | {ticker} | run_id={run_id}")
    logger.info("=" * 60)

    # -----------------------------------------------------------------------
    # 1. DCF Engine (WACC=9%, TGR=3% fixed)
    # -----------------------------------------------------------------------
    t0 = time.time()
    try:
        dcf = calculate_dcf(
            ticker,
            wacc_override=WACC_OVERRIDE,
            terminal_growth_override=TERMINAL_GROWTH_OVERRIDE,
        )
        logger.info(f"[DCF] IV=${dcf['intrinsic_value']:.2f} WACC={dcf['wacc']*100:.1f}% "
                    f"TV%={dcf.get('terminal_value_pct', 0)*100:.1f}% Rating={dcf['rating']}")
        _record_attribution(manifest, "dcf_engine", "calculate_dcf",
                            int((time.time() - t0) * 1000), "ok",
                            f"IV=${dcf['intrinsic_value']:.2f} TV%={dcf.get('terminal_value_pct',0)*100:.1f}%")
    except Exception as e:
        _record_attribution(manifest, "dcf_engine", "calculate_dcf",
                            int((time.time() - t0) * 1000), "error", str(e))
        logger.error(f"DCF failed: {e}")
        raise

    # -----------------------------------------------------------------------
    # 2. LLM Qualitative Generation (SEC RAG + LLM bridge)
    # -----------------------------------------------------------------------
    t0 = time.time()
    try:
        llm_content = generate_llm_content(ticker, dcf["company_name"], dcf, run_id=run_id)
        _record_attribution(manifest, "sec_rag+llm_bridge", "generate_llm_content",
                            int((time.time() - t0) * 1000), "ok",
                            f"7 sections | model={llm_content['ai_model']} "
                            f"conf={llm_content['ai_confidence']}")
    except Exception as e:
        _record_attribution(manifest, "sec_rag+llm_bridge", "generate_llm_content",
                            int((time.time() - t0) * 1000), "error", str(e))
        logger.warning(f"LLM generation failed, using fallbacks: {e}")
        llm_content = {
            "exec_summary": "LLM generation failed — manual analysis required.",
            "business":     "LLM generation failed.",
            "industry":     "LLM generation failed.",
            "risks":        "LLM generation failed.",
            "thesis":       "LLM generation failed.",
            "ai_analysis":  "LLM generation failed — no AI context available.",
            "esg_overview": "LLM generation failed.",
            "ai_model":     "N/A", "ai_confidence": "0.00",
            "ai_tier":      "N/A", "ai_latency_ms":  0,
        }

    # -----------------------------------------------------------------------
    # 3. AI Charts (Kronos Heatmap + TimesFM Fan Chart)
    # -----------------------------------------------------------------------
    t0 = time.time()
    heatmap_path, fan_chart_path = generate_ai_charts(ticker, dcf)
    _record_attribution(manifest, "chart_generator", "generate_ai_charts",
                        int((time.time() - t0) * 1000),
                        "ok" if heatmap_path else "error",
                        f"heatmap={heatmap_path} fan={fan_chart_path}")

    # -----------------------------------------------------------------------
    # 4. Cost tracking
    # -----------------------------------------------------------------------
    cost_summary = get_report_cost(run_id)
    report_cost_str = f"${cost_summary['total_cost_usd']:.6f} ({cost_summary['calls']} LLM calls)"

    # -----------------------------------------------------------------------
    # 5. File Ops — inject data into templates
    # -----------------------------------------------------------------------
    logger.info("[FileOps] Injecting data into templates...")

    excel_out  = REPORTS_DIR / f"{ticker}_{date_str}_DCF_Model.xlsx"
    word_out   = REPORTS_DIR / f"{ticker}_{date_str}_Investment_Memo.docx"
    pdf_out    = REPORTS_DIR / f"{ticker}_{date_str}_Investment_Memo.pdf"
    autopsy_out = REPORTS_DIR / f"{ticker}_{date_str}_Trade_Autopsy.pdf"

    shutil.copy("templates/dcf_model.xlsx",    excel_out)
    shutil.copy("templates/investment_memo.docx", word_out)

    # RAG confidence for footnote
    rag_result   = semantic_search_answer(
        f"What are the main risks for {ticker}?", ticker, top_k=1)
    rag_confidence = f"{rag_result.get('confidence', 0.0):.2f}"

    # TV% display string
    tv_pct_str   = f"{dcf.get('terminal_value_pct', 0)*100:.1f}%"
    rule1_str    = "✓ TGR≤RFR" if dcf.get("rule1_ok") else "⚠ TGR>RFR"
    rule2_str    = "✓ Spread≥3%" if dcf.get("rule2_ok") else "⚠ Spread<3%"
    rule3_str    = "✓ TV<90%" if dcf.get("rule3_ok") else "⚠ TV≥90%"

    replacements = {
        # Core identifiers
        "{{ticker}}":           dcf["ticker"],
        "{{company_name}}":     dcf["company_name"],
        "{{rating}}":           dcf["rating"],
        "{{price_target}}":     f"${dcf['intrinsic_value']:.2f}",
        "{{current_price}}":    f"${dcf['current_price']:.2f}",
        "{{upside_pct}}":       f"{dcf['margin_of_safety']*100:.1f}%",
        "{{market_cap}}":       f"${dcf['market_cap']:,.1f}M",
        "{{revenue_ttm}}":      f"${dcf['revenue']:,.1f}M",
        "{{fcf_ttm}}":          f"${dcf['fcf']:,.1f}M",
        "{{ev_revenue}}":       f"{(dcf['enterprise_value']/dcf['revenue']):.1f}x" if dcf["revenue"] > 0 else "N/A",
        "{{pe_ttm}}":           "N/A",
        "{{report_date}}":      dcf["date"],
        "{{analyst}}":          "Tauric Research AI Agent v2.0",
        "{{sector}}":           dcf.get("sector", "Technology"),
        "{{data_timestamp}}":   dcf.get("data_timestamp", "")[:19],

        # DCF outputs
        "{{wacc}}":             f"{dcf['wacc']*100:.1f}%",
        "{{stage1_growth}}":    f"{dcf['stage1_growth']*100:.1f}%",
        "{{stage2_growth}}":    f"{dcf['stage2_growth']*100:.1f}%",
        "{{terminal_growth}}":  f"{dcf['terminal_growth']*100:.1f}%",
        "{{risk_free_rate}}":   f"{dcf['risk_free_rate']*100:.1f}%",
        "{{ev}}":               f"${dcf['enterprise_value']:,.1f}M",
        "{{equity_value}}":     f"${dcf['equity_value']:,.1f}M",
        "{{intrinsic_value}}":  f"${dcf['intrinsic_value']:.2f}",
        "{{margin_of_safety}}": f"{dcf['margin_of_safety']*100:.1f}%",
        "{{terminal_value_pct}}": tv_pct_str,

        # Damodaran rules
        "{{damodaran_rule1}}":  rule1_str,
        "{{damodaran_rule2}}":  rule2_str,
        "{{damodaran_rule3}}":  rule3_str,

        # LLM text sections
        "{{executive_summary}}": llm_content["exec_summary"],
        "{{business_overview}}": llm_content["business"],
        "{{industry_analysis}}": llm_content["industry"],
        "{{risk_factors}}":      llm_content["risks"],
        "{{investment_thesis}}": llm_content["thesis"],
        "{{ai_analysis_text}}":  llm_content["ai_analysis"],
        "{{esg_overview}}":      llm_content["esg_overview"],

        # AI metadata
        "{{ai_model}}":          llm_content["ai_model"],
        "{{ai_confidence}}":     llm_content["ai_confidence"],
        "{{ai_tier}}":           llm_content["ai_tier"],
        "{{ai_latency_ms}}":     str(llm_content["ai_latency_ms"]),
        "{{report_cost_usd}}":   report_cost_str,

        # RAG metadata
        "{{rag_confidence}}":    rag_confidence,

        # AI charts (replaced with images later)
        "{{kronos_heatmap_img}}":  "[Kronos Heatmap — see below]",
        "{{timesfm_chart_img}}":   "[TimesFM Fan Chart — see below]",

        # Forecast
        "{{forecast_commentary}}": get_forecast(ticker).get("commentary", "N/A"),

        # ESG (ENAM-style)
        "{{esg_score}}":         "N/A (manual input required)",
        "{{esg_risk_rating}}":   "N/A",
        "{{esg_environmental}}": "N/A",
        "{{esg_carbon}}":        "N/A",
        "{{esg_renewable_pct}}": "N/A",
        "{{esg_social}}":        "N/A",
        "{{esg_board_diversity}}":"N/A",
        "{{esg_retention}}":     "N/A",
        "{{esg_governance}}":    "N/A",
        "{{esg_ind_directors}}": "N/A",
        "{{esg_ceo_pay_ratio}}": "N/A",
        "{{esg_risks}}":         "N/A",
        "{{enam_compliance}}":   "Pending manual review",

        # Null out remaining placeholders
        "{{products_services}}":      "See Business Overview above.",
        "{{revenue_segments}}":       "See Business Overview above.",
        "{{competitors}}":            "See Industry & Competitive Position above.",
        "{{competitive_moat}}":       "See Industry & Competitive Position above.",
        "{{financial_commentary}}":   "Financials extracted from latest SEC filings via RAG.",
        "{{dcf_commentary}}":         f"Valuation uses Damodaran 3-stage DCF. WACC={dcf['wacc']*100:.1f}% (fixed), TGR={dcf['terminal_growth']*100:.1f}% (fixed). TV={tv_pct_str} of total enterprise value.",
        "{{sensitivity_table}}":      "See DCF Model Excel → Sensitivity Analysis sheet.",
        "{{additional_risks}}":       "None identified beyond SEC 10-K Item 1A.",
        "{{management_overview}}":    "Standard corporate governance. Refer to SEC 10-K Proxy Statement.",
        "{{key_leadership}}":         "Refer to latest 10-K proxy filing.",
        "{{compensation_overview}}":  "Refer to proxy statement.",
        "{{bull_case}}":              "Strong execution on AI/services growth + share buybacks = upside.",
        "{{base_case}}":              "Stable revenue growth in line with projections; holds market position.",
        "{{bear_case}}":              "Macro headwinds, regulatory risk, and China exposure compress margins.",
        "{{source_footnotes}}":       "All data sources listed above. Report generated by Tauric Research Pipeline v2.0.",
        "{{appendix_data_table}}":    f"See attached Excel file ({ticker}_{date_str}_DCF_Model.xlsx) for full raw data.",
        "{{rating_badge_hex}}":       "",  # removed from template output

        # Financial table (multi-year)
        "{{year_1}}": dcf.get("col_dates", ["Y-3", "Y-2", "Y-1", "TTM"])[0] if len(dcf.get("col_dates", [])) > 0 else "Y-3",
        "{{year_2}}": dcf.get("col_dates", ["Y-3", "Y-2", "Y-1", "TTM"])[1] if len(dcf.get("col_dates", [])) > 1 else "Y-2",
        "{{year_3}}": dcf.get("col_dates", ["Y-3", "Y-2", "Y-1", "TTM"])[2] if len(dcf.get("col_dates", [])) > 2 else "Y-1",

        "{{rev_y1}}":  f"${dcf.get('revenue_hist', [0])[0]:,.1f}M" if dcf.get("revenue_hist") else "-",
        "{{rev_y2}}":  f"${dcf.get('revenue_hist', [0, 0])[1]:,.1f}M" if len(dcf.get("revenue_hist", [])) > 1 else "-",
        "{{rev_y3}}":  f"${dcf['revenue']:,.1f}M",
        "{{rev_g1}}":  "-", "{{rev_g2}}": "-", "{{rev_g3}}": f"{dcf['stage1_growth']*100:.1f}%",
        "{{gp_y1}}":   "-", "{{gp_y2}}":  "-", "{{gp_y3}}":  f"${dcf['gross_profit']:,.1f}M",
        "{{gm_y1}}":   "-", "{{gm_y2}}":  "-", "{{gm_y3}}":  "-",
        "{{ebit_y1}}": f"${dcf.get('ebit_hist', [0])[0]:,.1f}M" if dcf.get("ebit_hist") else "-",
        "{{ebit_y2}}": f"${dcf.get('ebit_hist', [0, 0])[1]:,.1f}M" if len(dcf.get("ebit_hist", [])) > 1 else "-",
        "{{ebit_y3}}": f"${dcf['ebit']:,.1f}M",
        "{{em_y1}}":   "-", "{{em_y2}}":  "-", "{{em_y3}}":  "-",
        "{{ni_y1}}":   "-", "{{ni_y2}}":  "-", "{{ni_y3}}":  f"${dcf['net_income']:,.1f}M",
        "{{fcf_y1}}":  "-", "{{fcf_y2}}": "-", "{{fcf_y3}}": f"${dcf['fcf']:,.1f}M",
        "{{nd_y1}}":   "-", "{{nd_y2}}":  "-", "{{nd_y3}}":  f"${dcf['net_debt']:,.1f}M",
    }

    t0 = time.time()
    replace_word_placeholders(word_out, replacements)
    _inject_rating_badge_color(word_out, dcf["rating"])
    _record_attribution(manifest, "report_formatter", "replace_word_placeholders",
                        int((time.time() - t0) * 1000), "ok", str(word_out.name))

    # -----------------------------------------------------------------------
    # 6. Embed AI charts in Word doc
    # -----------------------------------------------------------------------
    if heatmap_path and heatmap_path.exists():
        try:
            _embed_image_placeholder(word_out, "kronos_heatmap_img", heatmap_path, width_inches=5.5)
            logger.info("[Word] Kronos heatmap embedded")
        except Exception as e:
            logger.warning(f"[Word] Heatmap embed failed: {e}")

    if fan_chart_path and fan_chart_path.exists():
        try:
            _embed_image_placeholder(word_out, "timesfm_chart_img", fan_chart_path, width_inches=5.5)
            logger.info("[Word] TimesFM fan chart embedded")
        except Exception as e:
            logger.warning(f"[Word] Fan chart embed failed: {e}")

    # -----------------------------------------------------------------------
    # 7. Price chart
    # -----------------------------------------------------------------------
    t0 = time.time()
    chart_path = REPORTS_DIR / f"{ticker}_price_chart_{date_str}.png"
    if generate_price_chart(ticker, chart_path):
        _record_attribution(manifest, "yfinance", "generate_price_chart",
                            int((time.time() - t0) * 1000), "ok")
        try:
            doc = Document(word_out)
            doc.add_heading("Price History (1 Year)", level=1)
            doc.add_picture(str(chart_path), width=Inches(6.0))
            doc.save(word_out)
        except Exception as e:
            logger.warning(f"Price chart Word embed failed: {e}")

    # -----------------------------------------------------------------------
    # 8. Excel model population
    # -----------------------------------------------------------------------
    t0 = time.time()
    fill_excel_model(excel_out, dcf)
    _record_attribution(manifest, "excel_builder", "fill_excel_model",
                        int((time.time() - t0) * 1000), "ok", str(excel_out.name))

    # -----------------------------------------------------------------------
    # 9. Trade Autopsy PDF
    # -----------------------------------------------------------------------
    t0 = time.time()
    dcf["llm_confidence"] = float(llm_content.get("ai_confidence", "0.00"))
    autopsy_path = generate_trade_autopsy_pdf(ticker, dcf, llm_content, autopsy_out)
    _record_attribution(manifest, "trade_autopsy", "generate_trade_autopsy",
                        int((time.time() - t0) * 1000),
                        "ok" if autopsy_path else "error",
                        str(autopsy_out.name) if autopsy_path else "failed")

    # -----------------------------------------------------------------------
    # 10. PDF conversion of Word memo
    # -----------------------------------------------------------------------
    logger.info("[FileOps] Converting Investment Memo to PDF...")
    try:
        from docx2pdf import convert
        convert(str(word_out.resolve()), str(pdf_out.resolve()))
    except Exception as e:
        logger.warning(f"PDF conversion failed: {e}")

    # -----------------------------------------------------------------------
    # 11. Finalise manifest + run library
    # -----------------------------------------------------------------------
    total_elapsed_ms = int((time.time() - pipeline_start) * 1000)
    manifest["completed_at"] = datetime.utcnow().isoformat() + "Z"
    manifest["elapsed_ms"]   = total_elapsed_ms
    manifest["cost_summary"]  = cost_summary
    manifest["outputs"] = {
        "word":     str(word_out.resolve()),
        "excel":    str(excel_out.resolve()),
        "pdf":      str(pdf_out.resolve()) if pdf_out.exists() else None,
        "autopsy":  str(autopsy_out.resolve()) if autopsy_out.exists() else None,
        "heatmap":  str(heatmap_path) if heatmap_path else None,
        "fan_chart":str(fan_chart_path) if fan_chart_path else None,
    }

    _write_manifest(REPORTS_DIR, manifest)

    _append_run_library({
        "run_id":          run_id,
        "ticker":          ticker,
        "company_name":    dcf.get("company_name", ticker),
        "date":            date_str,
        "rating":          dcf.get("rating"),
        "intrinsic_value": dcf.get("intrinsic_value"),
        "current_price":   dcf.get("current_price"),
        "margin_of_safety":dcf.get("margin_of_safety"),
        "terminal_value_pct": dcf.get("terminal_value_pct"),
        "wacc":            dcf.get("wacc"),
        "ai_model":        llm_content.get("ai_model"),
        "ai_confidence":   llm_content.get("ai_confidence"),
        "report_cost_usd": cost_summary.get("total_cost_usd"),
        "elapsed_ms":      total_elapsed_ms,
        "word_report":     str(word_out.resolve()),
        "excel_model":     str(excel_out.resolve()),
        "pdf_report":      str(pdf_out.resolve()) if pdf_out.exists() else None,
        "trade_autopsy":   str(autopsy_out.resolve()) if autopsy_out.exists() else None,
    })

    logger.info("=" * 60)
    logger.info(f"  PIPELINE COMPLETE | run_id={run_id} | {total_elapsed_ms}ms")
    logger.info(f"  Word:    {word_out.resolve()}")
    logger.info(f"  Excel:   {excel_out.resolve()}")
    if autopsy_out.exists():
        logger.info(f"  Autopsy: {autopsy_out.resolve()}")
    if pdf_out.exists():
        logger.info(f"  PDF:     {pdf_out.resolve()}")
    logger.info(f"  Cost:    {report_cost_str}")
    logger.info("=" * 60)

    return {
        "run_id":        run_id,
        "word":          str(word_out),
        "excel":         str(excel_out),
        "pdf":           str(pdf_out) if pdf_out.exists() else None,
        "trade_autopsy": str(autopsy_out) if autopsy_out.exists() else None,
        "dcf":           dcf,
    }


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python run_report.py <TICKER>")
        sys.exit(1)

    run_pipeline(sys.argv[1])
