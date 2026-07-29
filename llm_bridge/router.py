"""
llm_bridge/router.py
--------------------
Single interface for all AI calls in the platform.
No caller should ever import ollama directly — everything goes through generate().

Routing chain (hardened):
  Tier 1: qwen2.5-coder:7b   (primary local — target 90%+ of traffic)
  Tier 2: deepseek-r1:7b     (local fallback — triggered only if confidence < 0.7)
  Tier 3: claude-3-5-haiku   (cloud fallback — only if local tiers fail + confidence < 0.7)

Key features:
  - Confidence scoring per response (entropy/keyword heuristic, 0.0–1.0)
  - 30-second latency budget per tier (hard cut-off, escalates immediately)
  - Cost tracking: token count × per-token rate logged to logs/cost_tracking.jsonl
  - Privacy block: sensitive=True prevents any cloud tier from receiving the prompt

Usage:
    from llm_bridge.router import generate, BridgeResponse

    result = generate("Summarise Apple's business model")
    print(result.text)
    print(f"Model={result.model} tier={result.tier} conf={result.confidence:.2f} "
          f"latency={result.latency_ms}ms cost=${result.cost_usd:.6f}")
"""

import time
import logging
import os
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Optional

import ollama
import yaml

from llm_bridge.cost_tracker import record_cost, compute_cost

# ---------------------------------------------------------------------------
# Load config
# ---------------------------------------------------------------------------
_CONFIG_PATH = Path(__file__).parent / "config.yaml"


def _load_config() -> dict:
    with open(_CONFIG_PATH, "r", encoding="utf-8") as f:
        return yaml.safe_load(f)


# ---------------------------------------------------------------------------
# Logger — writes to logs/bridge.log AND console
# ---------------------------------------------------------------------------
def _setup_logger(log_file: str, level_str: str) -> logging.Logger:
    log_path = Path(log_file)
    log_path.parent.mkdir(parents=True, exist_ok=True)

    logger = logging.getLogger("llm_bridge")
    if logger.handlers:          # avoid duplicate handlers on re-import
        return logger

    logger.setLevel(getattr(logging, level_str.upper(), logging.INFO))

    fmt = logging.Formatter(
        "%(asctime)s | %(levelname)-8s | %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )

    fh = logging.FileHandler(log_path, encoding="utf-8")
    fh.setFormatter(fmt)
    logger.addHandler(fh)

    ch = logging.StreamHandler()
    ch.setFormatter(fmt)
    logger.addHandler(ch)

    return logger


# ---------------------------------------------------------------------------
# Public types
# ---------------------------------------------------------------------------
@dataclass
class BridgeResponse:
    """Returned by every generate() call."""
    text: str                          # The generated text
    source: str                        # "ollama" or "anthropic"
    model: str                         # Exact model name used
    tier: int                          # Which tier served the request (1, 2, 3)
    confidence: float                  # 0.0–1.0 response quality estimate
    latency_ms: int                    # Wall-clock time for the successful call
    retries: int                       # How many retries happened before success
    prompt_tokens: int = 0             # Estimated prompt token count
    completion_tokens: int = 0         # Estimated completion token count
    cost_usd: float = 0.0             # Estimated USD cost for this call


class BridgeExhaustedError(Exception):
    """Raised when all tiers fail and there is no cloud fallback."""
    pass


# ---------------------------------------------------------------------------
# Privacy rule — IMPORTANT, do not remove this comment
# ---------------------------------------------------------------------------
# Per the platform spec: prompts containing sensitive client data must NOT
# silently fall back to any cloud provider (Anthropic, OpenAI, etc.).
#
# Implementation: pass sensitive=True to generate() to enforce this rule.
# Any tier with provider=="anthropic" (or any cloud) will be skipped and
# a PRIVACY_BLOCK warning will be logged.
# ---------------------------------------------------------------------------


# ---------------------------------------------------------------------------
# Confidence scoring
# ---------------------------------------------------------------------------
_LOW_CONF_PATTERNS = [
    r"\bi (don'?t|do not) know\b",
    r"\bi'?m not sure\b",
    r"\bunable to\b",
    r"\bcannot (provide|answer|determine)\b",
    r"\bno (information|data|context)\b",
    r"\b(error|failed|failure)\b",
    r"^\s*$",                           # empty
    r"^(n/?a|none|null|undefined)\s*$", # nothing useful
]
_LOW_CONF_RE = [re.compile(p, re.IGNORECASE) for p in _LOW_CONF_PATTERNS]

_HIGH_CONF_PATTERNS = [
    r"\$\d+",                           # dollar amounts
    r"\d+(\.\d+)?%",                    # percentages
    r"\b(revenue|ebit|fcf|wacc|dcf)\b", # financial terms
    r"\b(analysis|thesis|valuation)\b", # analyst terms
]
_HIGH_CONF_RE = [re.compile(p, re.IGNORECASE) for p in _HIGH_CONF_PATTERNS]


def _score_confidence(text: str) -> float:
    """
    Heuristic confidence score for a model response (0.0–1.0).

    Logic:
      - Start at 0.75 (assume decent response)
      - Penalise for low-confidence markers (-0.15 each, max -0.45)
      - Reward for high-confidence markers (+0.05 each, max +0.25)
      - Length penalty: very short responses (<50 chars) subtract 0.2
    """
    if not text or len(text.strip()) < 5:
        return 0.0

    score = 0.75

    # Length penalty
    if len(text.strip()) < 50:
        score -= 0.2

    # Low-confidence markers
    penalty = sum(1 for pat in _LOW_CONF_RE if pat.search(text))
    score -= min(penalty * 0.15, 0.45)

    # High-confidence markers
    reward = sum(1 for pat in _HIGH_CONF_RE if pat.search(text))
    score += min(reward * 0.05, 0.25)

    return round(max(0.0, min(1.0, score)), 3)


# ---------------------------------------------------------------------------
# Internal: single Ollama model call (with hard latency cut-off)
# ---------------------------------------------------------------------------
def _call_ollama(
    model: str,
    prompt: str,
    context: Optional[dict],
    max_tokens: int,
    temperature: float,
    timeout_seconds: int,
    logger: logging.Logger,
) -> str:
    """
    Call one Ollama model. Returns the response text.
    Raises Exception on any failure (timeout, connection error, empty response).
    The timeout_seconds acts as a hard latency budget.
    """
    messages = []

    if context:
        context_text = "\n".join(f"{k}: {v}" for k, v in context.items())
        messages.append({
            "role": "system",
            "content": f"Use the following context:\n{context_text}",
        })

    messages.append({"role": "user", "content": prompt})

    client = ollama.Client(timeout=timeout_seconds)
    response = client.chat(
        model=model,
        messages=messages,
        options={
            "num_predict": max_tokens,
            "temperature": temperature,
        },
    )

    text = response.message.content.strip()

    if not text:
        raise ValueError(f"Model {model} returned an empty response.")

    return text


# ---------------------------------------------------------------------------
# Internal: Anthropic cloud call
# ---------------------------------------------------------------------------
def _call_anthropic(
    model: str,
    prompt: str,
    context: Optional[dict],
    max_tokens: int,
    temperature: float,
    timeout_seconds: int,
    logger: logging.Logger,
) -> str:
    """
    Call the Anthropic API (Claude). Requires ANTHROPIC_API_KEY env var.
    """
    try:
        import anthropic
    except ImportError:
        raise RuntimeError(
            "anthropic package not installed. Run: pip install anthropic>=0.25.0"
        )

    api_key = os.environ.get("ANTHROPIC_API_KEY")
    if not api_key:
        raise RuntimeError(
            "ANTHROPIC_API_KEY environment variable not set. "
            "Export your key or skip the cloud tier."
        )

    system_parts = []
    if context:
        context_text = "\n".join(f"{k}: {v}" for k, v in context.items())
        system_parts.append(f"Use the following context:\n{context_text}")

    system_text = "\n\n".join(system_parts) if system_parts else "You are a helpful financial analyst."

    client = anthropic.Anthropic(api_key=api_key)
    message = client.messages.create(
        model=model,
        max_tokens=max_tokens,
        system=system_text,
        messages=[{"role": "user", "content": prompt}],
    )

    text = message.content[0].text.strip() if message.content else ""

    if not text:
        raise ValueError(f"Anthropic model {model} returned an empty response.")

    return text


# ---------------------------------------------------------------------------
# Public: generate()
# ---------------------------------------------------------------------------
def generate(
    prompt: str,
    context: Optional[dict] = None,
    max_tokens: Optional[int] = None,
    temperature: Optional[float] = None,
    sensitive: bool = False,
    run_id: Optional[str] = None,
) -> BridgeResponse:
    """
    Route a prompt through the tier chain and return a BridgeResponse.

    Routing logic:
      1. Always attempt Tier 1 (Qwen) first.
      2. If response confidence >= threshold → return immediately (90%+ of traffic).
      3. If confidence < threshold → escalate to next tier for a better answer.
      4. Cloud tiers (provider=="anthropic") skipped if sensitive=True.

    Args:
        prompt:      The text prompt sent to the model.
        context:     Optional dict of key/value pairs injected as a system message.
        max_tokens:  Override default max_tokens from config.
        temperature: Override default temperature from config.
        sensitive:   If True, blocks falling back to cloud providers.
        run_id:      Pipeline run UUID for cost tracking attribution.

    Returns:
        BridgeResponse with text, model, tier, confidence, latency_ms, retries, cost_usd.

    Raises:
        BridgeExhaustedError: If every tier and every retry fails.
    """
    cfg = _load_config()
    logger = _setup_logger(
        cfg["logging"]["log_file"],
        cfg["logging"]["level"],
    )

    max_tokens  = max_tokens  or cfg["generation_defaults"]["max_tokens"]
    temperature = temperature if temperature is not None else cfg["generation_defaults"]["temperature"]
    confidence_threshold = cfg.get("confidence_threshold", 0.7)
    latency_budget = cfg.get("latency_budget_seconds", 30)
    cost_enabled = cfg.get("cost_tracking", {}).get("enabled", True)
    cost_log = Path(cfg.get("cost_tracking", {}).get("log_file", "logs/cost_tracking.jsonl"))

    tiers = cfg["tiers"]
    total_attempts = 0
    overall_start = time.time()

    # Track best response so far (in case all tiers have low confidence)
    best_response: Optional[BridgeResponse] = None

    for tier_cfg in tiers:
        tier_num  = tier_cfg["tier"]
        model     = tier_cfg["name"]
        timeout   = min(tier_cfg["timeout_seconds"], latency_budget)
        max_retry = tier_cfg["max_retries"]
        provider  = tier_cfg.get("provider", "ollama")

        # Privacy block: skip cloud tiers for sensitive prompts
        if provider != "ollama" and sensitive:
            logger.warning(
                "BRIDGE | tier=%d model=%s | PRIVACY_BLOCK: skipped cloud tier (sensitive=True)",
                tier_num, model,
            )
            continue

        # Skip cloud tiers if no API key available (fail gracefully)
        if provider == "anthropic" and not os.environ.get("ANTHROPIC_API_KEY"):
            logger.info(
                "BRIDGE | tier=%d model=%s | SKIPPED: ANTHROPIC_API_KEY not set",
                tier_num, model,
            )
            continue

        logger.info(
            "BRIDGE | tier=%d model=%s | attempting (timeout=%ds, max_retries=%d)",
            tier_num, model, timeout, max_retry,
        )

        attempts_this_tier = 0
        last_error = None

        for attempt in range(1 + max_retry):
            total_attempts += 1
            attempts_this_tier += 1
            t0 = time.time()

            try:
                if provider == "ollama":
                    text = _call_ollama(
                        model=model, prompt=prompt, context=context,
                        max_tokens=max_tokens, temperature=temperature,
                        timeout_seconds=timeout, logger=logger,
                    )
                elif provider == "anthropic":
                    text = _call_anthropic(
                        model=model, prompt=prompt, context=context,
                        max_tokens=max_tokens, temperature=temperature,
                        timeout_seconds=timeout, logger=logger,
                    )
                else:
                    raise ValueError(f"Unknown provider: {provider}")

                latency_ms = int((time.time() - t0) * 1000)
                retries_used = attempts_this_tier - 1
                confidence = _score_confidence(text)

                # Cost tracking
                pt, ct, cost_usd = compute_cost(prompt, text, provider, tier_cfg)
                if cost_enabled:
                    record_cost(
                        tier=tier_num, model=model, provider=provider,
                        prompt_tokens=pt, completion_tokens=ct, cost_usd=cost_usd,
                        run_id=run_id, log_file=cost_log,
                    )

                logger.info(
                    "BRIDGE | tier=%d model=%s | SUCCESS latency=%dms retries=%d "
                    "confidence=%.3f cost=$%.6f",
                    tier_num, model, latency_ms, retries_used, confidence, cost_usd,
                )

                resp = BridgeResponse(
                    text=text,
                    source=provider,
                    model=model,
                    tier=tier_num,
                    confidence=confidence,
                    latency_ms=latency_ms,
                    retries=retries_used,
                    prompt_tokens=pt,
                    completion_tokens=ct,
                    cost_usd=cost_usd,
                )

                # If confidence meets threshold, return immediately
                if confidence >= confidence_threshold:
                    logger.info(
                        "BRIDGE | tier=%d | confidence=%.3f >= threshold=%.2f — serving response",
                        tier_num, confidence, confidence_threshold,
                    )
                    return resp

                # Low confidence — keep as best candidate, try next tier
                logger.warning(
                    "BRIDGE | tier=%d | confidence=%.3f < threshold=%.2f — escalating for better answer",
                    tier_num, confidence, confidence_threshold,
                )
                if best_response is None or confidence > best_response.confidence:
                    best_response = resp
                break  # Move to next tier (don't retry on low confidence)

            except Exception as exc:
                latency_ms = int((time.time() - t0) * 1000)
                last_error = exc
                logger.warning(
                    "BRIDGE | tier=%d model=%s | attempt=%d FAILED after %dms: %s",
                    tier_num, model, attempt + 1, latency_ms, exc,
                )

        else:
            # All retries exhausted for this tier
            logger.warning(
                "BRIDGE | tier=%d model=%s | all %d attempt(s) exhausted, escalating.",
                tier_num, model, attempts_this_tier,
            )

    # All tiers tried — if we have any response (even low confidence), return best
    if best_response is not None:
        total_elapsed_ms = int((time.time() - overall_start) * 1000)
        logger.warning(
            "BRIDGE | ALL HIGH-CONFIDENCE TIERS TRIED in %dms. "
            "Returning best available response (tier=%d conf=%.3f).",
            total_elapsed_ms, best_response.tier, best_response.confidence,
        )
        return best_response

    # Complete failure
    total_elapsed_ms = int((time.time() - overall_start) * 1000)
    logger.error(
        "BRIDGE | ALL TIERS EXHAUSTED after %d total attempts in %dms. Last error: %s",
        total_attempts, total_elapsed_ms, last_error,
    )
    raise BridgeExhaustedError(
        f"All LLM tiers failed after {total_attempts} attempts. "
        f"Last error: {last_error}"
    )
