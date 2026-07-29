"""
sec_rag/fetcher.py
------------------
Downloads 10-K, 10-Q, and 8-K filings for a given ticker and extracts key sections.
Caches all extracted text to avoid hitting the SEC rate limit repeatedly.

Filing coverage:
  - 10-K  : Annual report (Items 1, 1A, 7)
  - 10-Q  : Quarterly report (Items 1, 2, 3)
  - 8-K   : Material events (full text)

All results cached to sec_cache/<TICKER>/.
"""

import os
import yaml
import time
from pathlib import Path
from typing import Optional
from edgar import set_identity, Company

_CONFIG_PATH = Path(__file__).parent.parent / "llm_bridge" / "config.yaml"
CACHE_DIR    = Path(__file__).parent.parent / "sec_cache"


def _load_user_agent() -> str:
    try:
        with open(_CONFIG_PATH, "r", encoding="utf-8") as f:
            cfg = yaml.safe_load(f)
        return cfg.get("sec", {}).get("user_agent", "admin@example.com")
    except Exception:
        return "admin@example.com"


def _init_edgar():
    """Set SEC EDGAR identity (required by edgartools)."""
    agent = _load_user_agent()
    os.environ["SEC_API_IDENTITY"] = agent
    set_identity(agent)


def _safe_str(v) -> str:
    """Convert any value to a clean UTF-8 string."""
    if v is None:
        return ""
    return str(v).encode("utf-8", "replace").decode("utf-8")


# ---------------------------------------------------------------------------
# 10-K Fetcher
# ---------------------------------------------------------------------------
def fetch_latest_10k(ticker: str) -> dict:
    """
    Fetches the latest 10-K for a ticker and extracts Items 1, 1A, and 7.
    Returns: { "Item 1": text, "Item 1A": text, "Item 7": text, "_filing_date": str }
    Uses local cache if previously downloaded.
    """
    ticker = ticker.upper()
    ticker_dir = CACHE_DIR / ticker
    ticker_dir.mkdir(parents=True, exist_ok=True)

    cache_file = ticker_dir / "10k_latest.yaml"

    if cache_file.exists():
        with open(cache_file, "r", encoding="utf-8") as f:
            print(f"[Fetcher] Using cached 10-K for {ticker}")
            return yaml.safe_load(f)

    print(f"[Fetcher] Downloading latest 10-K for {ticker} from SEC EDGAR...")
    _init_edgar()

    company  = Company(ticker)
    filings  = company.get_filings(form="10-K")
    if not filings:
        raise ValueError(f"No 10-K filings found for {ticker}")

    latest   = filings[0]
    obj      = latest.obj()

    sections = {
        "Item 1":  _safe_str(obj.get("Item 1", "") if hasattr(obj, "get") else ""),
        "Item 1A": _safe_str(obj.get("Item 1A", "") if hasattr(obj, "get") else ""),
        "Item 7":  _safe_str(obj.get("Item 7", "") if hasattr(obj, "get") else ""),
        "_filing_date": str(getattr(latest, "filing_date", "unknown")),
        "_form_type":   "10-K",
    }

    # Fallback: dump full text if sections parsed as empty
    if not any(v for k, v in sections.items() if not k.startswith("_")):
        print(f"[Fetcher] Item parser failed for {ticker}. Falling back to full filing text.")
        full_text = ""
        try:
            full_text = latest.text() or latest.markdown() or ""
        except Exception:
            pass
        sections["Item 1"] = _safe_str(full_text)

    with open(cache_file, "w", encoding="utf-8") as f:
        yaml.dump(sections, f)

    print(f"[Fetcher] Successfully downloaded and cached 10-K for {ticker}")
    return sections


# ---------------------------------------------------------------------------
# 10-Q Fetcher
# ---------------------------------------------------------------------------
def fetch_latest_10q(ticker: str) -> dict:
    """
    Fetches the latest 10-Q for a ticker and extracts key sections.
    Returns: { "Item 1": text, "Item 2": text, "Item 3": text, "_filing_date": str }
    """
    ticker = ticker.upper()
    ticker_dir = CACHE_DIR / ticker
    ticker_dir.mkdir(parents=True, exist_ok=True)

    cache_file = ticker_dir / "10q_latest.yaml"

    if cache_file.exists():
        with open(cache_file, "r", encoding="utf-8") as f:
            print(f"[Fetcher] Using cached 10-Q for {ticker}")
            return yaml.safe_load(f)

    print(f"[Fetcher] Downloading latest 10-Q for {ticker} from SEC EDGAR...")
    _init_edgar()

    try:
        company  = Company(ticker)
        filings  = company.get_filings(form="10-Q")
        if not filings:
            print(f"[Fetcher] No 10-Q filings found for {ticker}")
            return {}

        latest = filings[0]
        obj    = latest.obj()

        sections = {
            "Item 1": _safe_str(obj.get("Item 1", "") if hasattr(obj, "get") else ""),
            "Item 2": _safe_str(obj.get("Item 2", "") if hasattr(obj, "get") else ""),
            "Item 3": _safe_str(obj.get("Item 3", "") if hasattr(obj, "get") else ""),
            "_filing_date": str(getattr(latest, "filing_date", "unknown")),
            "_form_type":   "10-Q",
        }

        # Fallback
        if not any(v for k, v in sections.items() if not k.startswith("_")):
            try:
                full_text = latest.text() or latest.markdown() or ""
                sections["Item 1"] = _safe_str(full_text)
            except Exception:
                pass

        with open(cache_file, "w", encoding="utf-8") as f:
            yaml.dump(sections, f)

        print(f"[Fetcher] Successfully downloaded and cached 10-Q for {ticker}")
        return sections

    except Exception as e:
        print(f"[Fetcher] Error fetching 10-Q for {ticker}: {e}")
        return {}


# ---------------------------------------------------------------------------
# 8-K Fetcher
# ---------------------------------------------------------------------------
def fetch_latest_8k(ticker: str, max_filings: int = 5) -> list:
    """
    Fetches the latest N 8-K filings for a ticker.
    Returns a list of { "text": str, "_filing_date": str, "_form_type": "8-K" }
    """
    ticker = ticker.upper()
    ticker_dir = CACHE_DIR / ticker
    ticker_dir.mkdir(parents=True, exist_ok=True)

    cache_file = ticker_dir / "8k_latest.yaml"

    if cache_file.exists():
        with open(cache_file, "r", encoding="utf-8") as f:
            print(f"[Fetcher] Using cached 8-K for {ticker}")
            return yaml.safe_load(f) or []

    print(f"[Fetcher] Downloading latest {max_filings} 8-K(s) for {ticker}...")
    _init_edgar()

    results = []
    try:
        company  = Company(ticker)
        filings  = company.get_filings(form="8-K")
        if not filings:
            print(f"[Fetcher] No 8-K filings found for {ticker}")
            return []

        for i, filing in enumerate(filings[:max_filings]):
            try:
                text = ""
                try:
                    text = filing.text() or filing.markdown() or ""
                except Exception:
                    pass
                results.append({
                    "text":          _safe_str(text),
                    "_filing_date":  str(getattr(filing, "filing_date", "unknown")),
                    "_form_type":    "8-K",
                    "_index":        i,
                })
                time.sleep(0.1)  # Rate-limit courtesy
            except Exception as e:
                print(f"[Fetcher] Skipping 8-K #{i} for {ticker}: {e}")

        with open(cache_file, "w", encoding="utf-8") as f:
            yaml.dump(results, f)

        print(f"[Fetcher] Successfully cached {len(results)} 8-K(s) for {ticker}")
        return results

    except Exception as e:
        print(f"[Fetcher] Error fetching 8-K for {ticker}: {e}")
        return []


# ---------------------------------------------------------------------------
# Cache invalidation
# ---------------------------------------------------------------------------
def clear_cache(ticker: str) -> None:
    """Remove all cached SEC filings for a ticker to force re-download."""
    import shutil
    ticker_dir = CACHE_DIR / ticker.upper()
    if ticker_dir.exists():
        shutil.rmtree(ticker_dir)
        print(f"[Fetcher] Cache cleared for {ticker.upper()}")
    else:
        print(f"[Fetcher] No cache found for {ticker.upper()}")


if __name__ == "__main__":
    ticker = "AAPL"
    print("=== 10-K ===")
    k = fetch_latest_10k(ticker)
    for key, val in k.items():
        print(f"  {key}: {len(str(val))} chars")

    print("\n=== 10-Q ===")
    q = fetch_latest_10q(ticker)
    for key, val in q.items():
        print(f"  {key}: {len(str(val))} chars")

    print("\n=== 8-K ===")
    ks = fetch_latest_8k(ticker, max_filings=2)
    for item in ks:
        print(f"  Filed: {item['_filing_date']}, Text: {len(item['text'])} chars")
