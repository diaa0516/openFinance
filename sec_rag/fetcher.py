"""
sec_rag/fetcher.py
------------------
Downloads the latest 10-K filing for a given ticker and extracts key sections.
Caches the extracted text to avoid hitting the SEC rate limit repeatedly.

We extract:
  - Item 1: Business
  - Item 1A: Risk Factors
  - Item 7: Management's Discussion and Analysis (MD&A)
"""

import os
import yaml
from pathlib import Path
from edgar import set_identity, Company

_CONFIG_PATH = Path(__file__).parent.parent / "llm_bridge" / "config.yaml"
CACHE_DIR = Path(__file__).parent.parent / "sec_cache"

def _load_user_agent():
    with open(_CONFIG_PATH, "r") as f:
        cfg = yaml.safe_load(f)
    return cfg.get("sec", {}).get("user_agent", "admin@example.com")

def fetch_latest_10k(ticker: str) -> dict:
    """
    Fetches the latest 10-K for a ticker and extracts Items 1, 1A, and 7.
    Returns a dictionary of { "Item 1": text, "Item 1A": text, "Item 7": text }.
    Uses local cache if previously downloaded.
    """
    ticker = ticker.upper()
    ticker_dir = CACHE_DIR / ticker
    ticker_dir.mkdir(parents=True, exist_ok=True)
    
    cache_file = ticker_dir / "10k_latest.yaml"
    
    # Return from cache if it exists
    if cache_file.exists():
        with open(cache_file, "r", encoding="utf-8") as f:
            print(f"[Fetcher] Using cached 10-K for {ticker}")
            return yaml.safe_load(f)

    print(f"[Fetcher] Downloading latest 10-K for {ticker} from SEC EDGAR...")
    os.environ["SEC_API_IDENTITY"] = _load_user_agent()
    set_identity(os.environ["SEC_API_IDENTITY"])

    company = Company(ticker)
    filings = company.get_filings(form="10-K")
    if not filings:
        raise ValueError(f"No 10-K filings found for {ticker}")
        
    latest_10k = filings[0].obj()
    
    sections = {
        "Item 1": latest_10k["Item 1"] or "",
        "Item 1A": latest_10k["Item 1A"] or "",
        "Item 7": latest_10k["Item 7"] or ""
    }

    # Clean up edgartools returning None or empty
    for k, v in sections.items():
        if v:
            # Ensure it's string and handle encoding issues cleanly
            sections[k] = str(v).encode("utf-8", "replace").decode("utf-8")
        else:
            sections[k] = ""
            
    # Fallback: if all sections are empty, the edgartools parser failed for this company's HTML format.
    # We will just dump the entire filing's text into Item 1 so RAG has something to search.
    if not any(sections.values()):
        print(f"[Fetcher] Warning: Item parser failed for {ticker}. Falling back to full filing text.")
        full_text = filings[0].text() or filings[0].markdown() or ""
        sections["Item 1"] = str(full_text).encode("utf-8", "replace").decode("utf-8")

    # Save to cache
    with open(cache_file, "w", encoding="utf-8") as f:
        yaml.dump(sections, f)
        
    print(f"[Fetcher] Successfully downloaded and cached 10-K for {ticker}")
    return sections

if __name__ == "__main__":
    # Simple test
    data = fetch_latest_10k("AAPL")
    for k, v in data.items():
        print(f"{k}: {len(v)} characters")
