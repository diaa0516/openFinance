"""
run_library.py
--------------
CLI helper for querying reports/run_library.jsonl — the run library
maintained by the vibe-trading orchestration layer in run_report.py.

Each line in run_library.jsonl is a JSON object representing one completed
pipeline run, with fields: run_id, ticker, company_name, date, rating,
intrinsic_value, current_price, margin_of_safety, elapsed_ms, file paths.

Usage:
    python run_library.py                        # print all runs
    python run_library.py --ticker AAPL          # filter by ticker
    python run_library.py --ticker AAPL --last 3 # last N runs for ticker
    python run_library.py --run-id <uuid>        # find a specific run
    python run_library.py --summary              # one-line stats per ticker
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

RUN_LIBRARY_PATH = Path("reports") / "run_library.jsonl"


# ---------------------------------------------------------------------------
# Reader
# ---------------------------------------------------------------------------
def load_runs(ticker: str | None = None) -> list[dict]:
    """Load all runs from run_library.jsonl, optionally filtered by ticker."""
    if not RUN_LIBRARY_PATH.exists():
        return []

    runs = []
    with open(RUN_LIBRARY_PATH, "r", encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if not line:
                continue
            try:
                entry = json.loads(line)
                if ticker is None or entry.get("ticker", "").upper() == ticker.upper():
                    runs.append(entry)
            except json.JSONDecodeError:
                continue
    return runs


def find_run(run_id: str) -> dict | None:
    """Return the run entry matching the given run_id, or None."""
    all_runs = load_runs()
    for r in all_runs:
        if r.get("run_id", "").startswith(run_id):
            return r
    return None


# ---------------------------------------------------------------------------
# Formatters
# ---------------------------------------------------------------------------
def _fmt_run(r: dict) -> str:
    mos = r.get("margin_of_safety")
    mos_str = f"{mos*100:+.1f}%" if mos is not None else "N/A"
    elapsed = r.get("elapsed_ms", 0)
    elapsed_str = f"{elapsed/1000:.0f}s" if elapsed else "?"

    return (
        f"  run_id   : {r.get('run_id', '?')}\n"
        f"  ticker   : {r.get('ticker')}  ({r.get('company_name', '')})\n"
        f"  date     : {r.get('date')}\n"
        f"  rating   : {r.get('rating')}  |  IV: ${r.get('intrinsic_value', 0):.2f}"
        f"  |  Price: ${r.get('current_price', 0):.2f}  |  MoS: {mos_str}\n"
        f"  elapsed  : {elapsed_str}\n"
        f"  word     : {r.get('word_report', 'N/A')}\n"
        f"  excel    : {r.get('excel_model', 'N/A')}\n"
        f"  pdf      : {r.get('pdf_report', 'N/A')}\n"
    )


def _print_summary(runs: list[dict]) -> None:
    """Print a concise one-line-per-ticker summary table."""
    by_ticker: dict[str, list] = {}
    for r in runs:
        t = r.get("ticker", "?")
        by_ticker.setdefault(t, []).append(r)

    header = f"{'Ticker':<8} {'Runs':>4}  {'Last Date':<12}  {'Last Rating':<6}  {'Last IV':>9}  {'Last MoS':>9}"
    print(header)
    print("-" * len(header))

    for t, t_runs in sorted(by_ticker.items()):
        last = t_runs[-1]
        mos = last.get("margin_of_safety")
        mos_str = f"{mos*100:+.1f}%" if mos is not None else "N/A"
        iv_str = f"${last.get('intrinsic_value', 0):.2f}"
        print(
            f"{t:<8} {len(t_runs):>4}  {last.get('date', '?'):<12}  "
            f"{last.get('rating', '?'):<6}  {iv_str:>9}  {mos_str:>9}"
        )


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------
def main() -> None:
    parser = argparse.ArgumentParser(
        description="Query the Tauric Research run library.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=__doc__,
    )
    parser.add_argument("--ticker", "-t", type=str, default=None,
                        help="Filter by ticker symbol (e.g. AAPL)")
    parser.add_argument("--last", "-n", type=int, default=None,
                        help="Show only the last N runs")
    parser.add_argument("--run-id", type=str, default=None,
                        help="Look up a specific run by run_id (prefix match)")
    parser.add_argument("--summary", "-s", action="store_true",
                        help="Print one-line summary per ticker")

    args = parser.parse_args()

    # -----------------------------------------------------------------------
    # Specific run lookup
    # -----------------------------------------------------------------------
    if args.run_id:
        run = find_run(args.run_id)
        if run:
            print(f"\n{'='*60}")
            print(_fmt_run(run))
        else:
            print(f"No run found matching run_id prefix: {args.run_id}")
            sys.exit(1)
        return

    # -----------------------------------------------------------------------
    # Load and filter
    # -----------------------------------------------------------------------
    runs = load_runs(ticker=args.ticker)

    if not runs:
        if not RUN_LIBRARY_PATH.exists():
            print(
                f"Run library not found at {RUN_LIBRARY_PATH}.\n"
                "Run 'python run_report.py <TICKER>' to generate the first entry."
            )
        else:
            ticker_msg = f" for ticker '{args.ticker}'" if args.ticker else ""
            print(f"No runs found{ticker_msg}.")
        return

    if args.last:
        runs = runs[-args.last:]

    # -----------------------------------------------------------------------
    # Output
    # -----------------------------------------------------------------------
    if args.summary:
        _print_summary(runs)
        return

    ticker_label = f" — {args.ticker.upper()}" if args.ticker else ""
    print(f"\nTauric Research Run Library{ticker_label} ({len(runs)} run(s))")
    print("=" * 60)
    for r in runs:
        print(_fmt_run(r))
        print("-" * 60)


if __name__ == "__main__":
    main()
