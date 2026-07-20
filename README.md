# 🏦 Tauric Research — Automated Equity Research Pipeline

> ⚠️ **Work In Progress** — Week 1 complete. Week 2 (forecasting, ESG, historical financials) is next.

A one-command pipeline that generates a professional **Investment Memo** (Word + PDF) and **DCF Model** (Excel) for any US-listed stock using local AI — no paid APIs.

```powershell
.\venv\Scripts\python run_report.py MSFT
```

---

## How It Works

```
run_report.py  ←  main orchestrator
    │
    ├── dcf_engine.py          # yfinance data → Damodaran 3-stage DCF math
    ├── sec_rag/
    │   ├── fetcher.py         # Downloads & caches SEC 10-K (Items 1, 1A, 7)
    │   └── indexer.py         # Chunks text → ChromaDB via nomic-embed-text
    ├── llm_bridge/
    │   ├── router.py          # Tries qwen2.5 → falls back to llama3.2
    │   └── config.yaml        # Edit models, timeouts, SEC identity here
    ├── templates/
    │   ├── build_dcf.py       # Generates dcf_model.xlsx (7 sheets)
    │   └── build_word_template.py  # Generates investment_memo.docx (13 sections)
    └── forecasting.py         # STUB — replace with Kronos/TimesFM in Week 2
```

---

## Setup

### 1. Install dependencies
```powershell
pip install yfinance openpyxl python-docx chromadb edgartools ollama pyyaml docx2pdf
```

### 2. Install Ollama + pull models
Download from [ollama.com](https://ollama.com), then:
```bash
ollama pull qwen2.5-coder:7b     # Primary LLM (~4.7 GB)
ollama pull llama3.2:latest       # Fallback LLM (~2.0 GB)
ollama pull nomic-embed-text      # Embeddings for RAG (~270 MB)
```

### 3. Update your SEC identity
Edit `llm_bridge/config.yaml`:
```yaml
sec:
  user_agent: "YourName your@email.com"   # ← must be real (SEC requirement)
```

### 4. Rebuild templates (once only)
```powershell
.\venv\Scripts\python templates\build_dcf.py
.\venv\Scripts\python templates\build_word_template.py
```

---

## Running

```powershell
.\venv\Scripts\activate
.\venv\Scripts\python run_report.py AAPL
```

Reports saved to `reports/`:

| File | Description |
|------|-------------|
| `AAPL_2026-07-20_Investment_Memo.pdf` | ← Open this first |
| `AAPL_2026-07-20_Investment_Memo.docx` | Editable Word version |
| `AAPL_2026-07-20_DCF_Model.xlsx` | 7-sheet Damodaran model |

**Expected time on CPU:** ~5–10 min per ticker (first run). Subsequent runs are faster — 10-K and embeddings are cached.

---

## Known Issues & Fixes

| Issue | Fix Applied |
|-------|-------------|
| Tesla/some tickers have non-standard 10-K HTML (edgartools can't parse sections) | `fetcher.py` falls back to full filing text automatically |
| Ollama embed times out on large filings | `indexer.py` uses batch size of 10 (not 50) |
| LLM generation made 5 separate calls (~15 min) | Refactored to **1 combined call** with section parsing |
| `docx2pdf` requires MS Word installed | Graceful warning if conversion fails, Word doc still saves |

---

## Project Status

### ✅ Week 1 — Complete
- [x] 3-tier LLM router with timeout/fallback (`llm_bridge/`)
- [x] Damodaran 3-stage DCF engine (`dcf_engine.py`)
- [x] 7-sheet Excel DCF model with Damodaran Rule 1–4 checks
- [x] 13-section Word investment memo with `{{placeholder}}` injection
- [x] SEC EDGAR RAG pipeline (ChromaDB + Nomic embeddings + caching)
- [x] End-to-end orchestrator with date-stamped filenames + PDF export

### 🚧 Week 2 — To Do
- [ ] Replace `forecasting.py` stub with Kronos/TimesFM timeseries model
- [ ] Pull 3-year historical financials table from yfinance
- [ ] ESG data ingestion (currently all `N/A`)
- [ ] Fix hardcoded `sector = "Technology"` → `yfinance info.get("sector")`
- [ ] Bull/Bear/Base cases — let LLM generate instead of hardcoded strings
- [ ] CLI flags: `--no-pdf`, `--output-dir`
