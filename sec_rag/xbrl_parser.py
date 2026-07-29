"""
sec_rag/xbrl_parser.py
-----------------------
Fetches XBRL financial facts directly from the SEC EDGAR API
(data.sec.gov/api/xbrl/companyfacts) and extracts key metrics.

No external library required — pure requests + JSON parsing.

Usage:
    from sec_rag.xbrl_parser import fetch_xbrl_facts
    facts = fetch_xbrl_facts("AAPL")
    print(facts["Revenue"])  # latest annual revenue in USD
"""

import json
import logging
import time
from pathlib import Path
from typing import Optional

import requests
import yaml

logger = logging.getLogger("sec_rag.xbrl")

_CONFIG_PATH = Path(__file__).parent.parent / "llm_bridge" / "config.yaml"
CACHE_DIR    = Path(__file__).parent.parent / "sec_cache"

# SEC EDGAR XBRL API endpoint
_COMPANY_FACTS_URL = "https://data.sec.gov/api/xbrl/companyfacts/CIK{cik:010d}.json"
_COMPANY_TICKERS_URL = "https://data.sec.gov/submissions/CIK{cik:010d}.json"
_TICKER_MAP_URL = "https://www.sec.gov/files/company_tickers.json"

# Key XBRL concepts to extract (US-GAAP namespace)
_GAAP_CONCEPTS = {
    "Revenue":              ["Revenues", "RevenueFromContractWithCustomerExcludingAssessedTax",
                             "SalesRevenueNet"],
    "NetIncome":            ["NetIncomeLoss"],
    "OperatingIncome":      ["OperatingIncomeLoss"],
    "OperatingCashFlow":    ["NetCashProvidedByUsedInOperatingActivities"],
    "CapitalExpenditure":   ["PaymentsToAcquirePropertyPlantAndEquipment"],
    "TotalAssets":          ["Assets"],
    "TotalLiabilities":     ["Liabilities"],
    "StockholdersEquity":   ["StockholdersEquity"],
    "CashAndEquivalents":   ["CashAndCashEquivalentsAtCarryingValue"],
    "LongTermDebt":         ["LongTermDebt"],
    "SharesOutstanding":    ["CommonStockSharesOutstanding"],
}


def _load_user_agent() -> str:
    try:
        with open(_CONFIG_PATH, "r", encoding="utf-8") as f:
            cfg = yaml.safe_load(f)
        return cfg.get("sec", {}).get("user_agent", "admin@example.com")
    except Exception:
        return "admin@example.com"


def _get_cik(ticker: str) -> Optional[int]:
    """Resolve ticker symbol to SEC CIK number."""
    cache_file = CACHE_DIR / ticker.upper() / "cik.json"
    cache_file.parent.mkdir(parents=True, exist_ok=True)

    if cache_file.exists():
        with open(cache_file, "r") as f:
            return json.load(f).get("cik")

    headers = {"User-Agent": _load_user_agent()}
    try:
        resp = requests.get(_TICKER_MAP_URL, headers=headers, timeout=15)
        resp.raise_for_status()
        data = resp.json()

        ticker_upper = ticker.upper()
        for _, entry in data.items():
            if entry.get("ticker", "").upper() == ticker_upper:
                cik = int(entry["cik_str"])
                with open(cache_file, "w") as f:
                    json.dump({"cik": cik, "ticker": ticker_upper}, f)
                return cik
    except Exception as e:
        logger.error(f"[XBRL] Failed to resolve CIK for {ticker}: {e}")

    return None


def _extract_latest_annual(concept_data: dict) -> Optional[float]:
    """
    Extract the most recent annual (10-K) value for a GAAP concept.
    Prefers 'USD' unit; falls back to 'shares'.
    """
    units = concept_data.get("units", {})

    for unit_type in ("USD", "shares"):
        entries = units.get(unit_type, [])
        # Filter to annual filings (form 10-K), sort by end date descending
        annual = [e for e in entries if e.get("form") in ("10-K", "10-K/A")
                  and e.get("val") is not None]
        if annual:
            annual.sort(key=lambda x: x.get("end", ""), reverse=True)
            return float(annual[0]["val"])

    return None


def fetch_xbrl_facts(ticker: str, force_refresh: bool = False) -> dict:
    """
    Fetch and parse XBRL companyfacts from SEC EDGAR for a given ticker.

    Returns a dict of {concept_name: latest_annual_value_usd} plus metadata:
        {
          "ticker": "AAPL",
          "cik": 320193,
          "Revenue": 391035000000.0,
          "NetIncome": 97150000000.0,
          ...
          "source": "SEC EDGAR XBRL API",
          "fetch_timestamp": "2026-07-28T..."
        }
    """
    ticker = ticker.upper()
    cache_file = CACHE_DIR / ticker / "xbrl_facts.json"
    cache_file.parent.mkdir(parents=True, exist_ok=True)

    if cache_file.exists() and not force_refresh:
        logger.info(f"[XBRL] Using cached XBRL facts for {ticker}")
        with open(cache_file, "r", encoding="utf-8") as f:
            return json.load(f)

    cik = _get_cik(ticker)
    if cik is None:
        raise ValueError(f"[XBRL] Could not resolve CIK for {ticker}")

    logger.info(f"[XBRL] Fetching companyfacts for {ticker} (CIK={cik})")
    url = _COMPANY_FACTS_URL.format(cik=cik)
    headers = {"User-Agent": _load_user_agent()}

    try:
        time.sleep(0.2)  # Respect SEC rate limit (10 req/sec)
        resp = requests.get(url, headers=headers, timeout=30)
        resp.raise_for_status()
        raw = resp.json()
    except Exception as e:
        raise RuntimeError(f"[XBRL] Failed to fetch facts for {ticker}: {e}")

    gaap_facts = raw.get("facts", {}).get("us-gaap", {})
    result: dict = {
        "ticker":          ticker,
        "cik":             cik,
        "entity_name":     raw.get("entityName", ticker),
        "source":          "SEC EDGAR XBRL API",
        "fetch_timestamp": __import__("datetime").datetime.utcnow().isoformat() + "Z",
    }

    for friendly_name, concepts in _GAAP_CONCEPTS.items():
        value = None
        for concept in concepts:
            if concept in gaap_facts:
                value = _extract_latest_annual(gaap_facts[concept])
                if value is not None:
                    break
        result[friendly_name] = value
        if value is not None:
            logger.debug(f"[XBRL] {ticker} {friendly_name} = {value:,.0f}")
        else:
            logger.debug(f"[XBRL] {ticker} {friendly_name} = not found")

    # Cache result
    with open(cache_file, "w", encoding="utf-8") as f:
        json.dump(result, f, indent=2)

    logger.info(f"[XBRL] Successfully fetched and cached XBRL facts for {ticker}")
    return result


if __name__ == "__main__":
    facts = fetch_xbrl_facts("AAPL")
    print(f"\nAAPL XBRL Facts (from SEC EDGAR):")
    for k, v in facts.items():
        if isinstance(v, float) and v > 1_000_000:
            print(f"  {k:30s}: ${v/1e9:.2f}B")
        else:
            print(f"  {k:30s}: {v}")
