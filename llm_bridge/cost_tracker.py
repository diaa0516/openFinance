"""
llm_bridge/cost_tracker.py
--------------------------
Tracks per-call LLM costs and aggregates them per report run.

Each call appends a JSON line to logs/cost_tracking.jsonl.
Use get_report_cost(run_id) to sum all costs for a run.

Cost format (per line):
  {
    "ts": "2026-07-28T14:00:00Z",
    "run_id": "...",
    "tier": 1,
    "model": "qwen2.5-coder:7b",
    "provider": "ollama",
    "prompt_tokens": 450,
    "completion_tokens": 312,
    "cost_usd": 0.0
  }
"""

import json
import logging
from datetime import datetime, timezone
from pathlib import Path
from typing import Optional

logger = logging.getLogger("llm_bridge.cost_tracker")

_DEFAULT_LOG = Path("logs/cost_tracking.jsonl")


def record_cost(
    tier: int,
    model: str,
    provider: str,
    prompt_tokens: int,
    completion_tokens: int,
    cost_usd: float,
    run_id: Optional[str] = None,
    log_file: Optional[Path] = None,
) -> None:
    """
    Append one cost record to the JSONL cost log.

    Args:
        tier:               LLM tier number (1, 2, 3)
        model:              Model name string
        provider:           "ollama" or "anthropic"
        prompt_tokens:      Estimated input token count
        completion_tokens:  Estimated output token count
        cost_usd:           Computed USD cost for this call
        run_id:             Pipeline run UUID (optional — None for ad-hoc calls)
        log_file:           Override the log path (defaults to logs/cost_tracking.jsonl)
    """
    path = log_file or _DEFAULT_LOG
    path.parent.mkdir(parents=True, exist_ok=True)

    entry = {
        "ts": datetime.now(timezone.utc).isoformat(),
        "run_id": run_id,
        "tier": tier,
        "model": model,
        "provider": provider,
        "prompt_tokens": prompt_tokens,
        "completion_tokens": completion_tokens,
        "total_tokens": prompt_tokens + completion_tokens,
        "cost_usd": cost_usd,
    }

    try:
        with open(path, "a", encoding="utf-8") as f:
            f.write(json.dumps(entry) + "\n")
        logger.debug("COST | tier=%d model=%s cost=$%.6f tokens=%d",
                     tier, model, cost_usd, entry["total_tokens"])
    except Exception as e:
        logger.warning("COST | Failed to write cost record: %s", e)


def get_report_cost(run_id: str, log_file: Optional[Path] = None) -> dict:
    """
    Aggregate all LLM cost records for a given run_id.

    Returns:
        {
          "run_id": str,
          "total_cost_usd": float,
          "total_tokens": int,
          "calls": int,
          "by_tier": { "1": float, "2": float, "3": float }
        }
    """
    path = log_file or _DEFAULT_LOG
    total_cost = 0.0
    total_tokens = 0
    calls = 0
    by_tier: dict = {}

    if not path.exists():
        return {"run_id": run_id, "total_cost_usd": 0.0, "total_tokens": 0,
                "calls": 0, "by_tier": {}}

    try:
        with open(path, "r", encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if not line:
                    continue
                try:
                    entry = json.loads(line)
                    if entry.get("run_id") == run_id:
                        cost = entry.get("cost_usd", 0.0)
                        tokens = entry.get("total_tokens", 0)
                        tier_key = str(entry.get("tier", "?"))
                        total_cost += cost
                        total_tokens += tokens
                        calls += 1
                        by_tier[tier_key] = by_tier.get(tier_key, 0.0) + cost
                except json.JSONDecodeError:
                    continue
    except Exception as e:
        logger.warning("COST | Failed to read cost log: %s", e)

    return {
        "run_id": run_id,
        "total_cost_usd": round(total_cost, 6),
        "total_tokens": total_tokens,
        "calls": calls,
        "by_tier": by_tier,
    }


def get_session_cost(log_file: Optional[Path] = None) -> dict:
    """
    Aggregate ALL costs across all runs (session total).
    Useful for daily cost monitoring.
    """
    path = log_file or _DEFAULT_LOG
    total_cost = 0.0
    total_tokens = 0
    calls = 0

    if not path.exists():
        return {"total_cost_usd": 0.0, "total_tokens": 0, "calls": 0}

    try:
        with open(path, "r", encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if not line:
                    continue
                try:
                    entry = json.loads(line)
                    total_cost += entry.get("cost_usd", 0.0)
                    total_tokens += entry.get("total_tokens", 0)
                    calls += 1
                except json.JSONDecodeError:
                    continue
    except Exception as e:
        logger.warning("COST | Failed to read cost log for session total: %s", e)

    return {
        "total_cost_usd": round(total_cost, 6),
        "total_tokens": total_tokens,
        "calls": calls,
    }


def _estimate_tokens(text: str) -> int:
    """
    Rough token count estimate: ~4 chars per token (GPT-style approximation).
    Good enough for cost estimation without a tokenizer.
    """
    return max(1, len(text) // 4)


def compute_cost(
    prompt: str,
    response_text: str,
    provider: str,
    tier_cfg: dict,
) -> tuple[int, int, float]:
    """
    Estimate prompt tokens, completion tokens, and USD cost for one call.

    Returns:
        (prompt_tokens, completion_tokens, cost_usd)
    """
    pt = _estimate_tokens(prompt)
    ct = _estimate_tokens(response_text)

    if provider == "anthropic":
        input_rate  = tier_cfg.get("cost_per_1k_tokens_input",  0.00025)
        output_rate = tier_cfg.get("cost_per_1k_tokens_output", 0.00125)
        cost = (pt / 1000.0 * input_rate) + (ct / 1000.0 * output_rate)
    else:
        # Local Ollama: free
        cost = 0.0

    return pt, ct, round(cost, 8)
