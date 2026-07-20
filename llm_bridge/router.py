"""
llm_bridge/router.py
--------------------
Single interface for all AI calls in the platform.
No caller should ever import ollama directly — everything goes through generate().

Three-tier routing chain:
  Tier 1: qwen2.5-coder:7b  (primary local model)
  Tier 2: llama3.2:latest   (secondary local fallback)
  Tier 3: nothing            (no cloud key — raises BridgeExhaustedError)

Usage:
    from llm_bridge.router import generate, BridgeResponse

    result = generate("Summarise Apple's business model")
    print(result.text)
    print(f"Served by tier {result.tier} ({result.model}) in {result.latency_ms}ms")
"""

import time
import logging
import os
from dataclasses import dataclass, field
from pathlib import Path
from typing import Optional

import ollama
import yaml

# ---------------------------------------------------------------------------
# Load config
# ---------------------------------------------------------------------------
_CONFIG_PATH = Path(__file__).parent / "config.yaml"

def _load_config() -> dict:
    with open(_CONFIG_PATH, "r") as f:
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

    # File handler
    fh = logging.FileHandler(log_path, encoding="utf-8")
    fh.setFormatter(fmt)
    logger.addHandler(fh)

    # Console handler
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
    latency_ms: int                    # Wall-clock time for the successful call
    retries: int                       # How many retries happened before success


class BridgeExhaustedError(Exception):
    """Raised when all tiers fail and there is no cloud fallback."""
    pass


# ---------------------------------------------------------------------------
# Privacy rule — IMPORTANT, do not remove this comment
# ---------------------------------------------------------------------------
# Per the platform spec: prompts containing sensitive client data must NOT
# silently fall back to any cloud provider (Anthropic, OpenAI, etc.).
#
# Current state (local-only tiers): this rule is vacuously satisfied — all
# tiers are Ollama, so no data ever leaves the machine.
#
# TODO: Before adding a cloud tier (tier 3 with Anthropic or similar):
#   1. Add a `sensitive: bool` flag to generate() signature.
#   2. In the tier loop, check: if tier.provider == "cloud" and sensitive → skip tier,
#      log a PRIVACY_BLOCK warning, and raise BridgeExhaustedError with a clear message.
#   3. Add a test that asserts a sensitive=True prompt never reaches the cloud tier.
#
# Tracking: see also config.yaml comment "IMPORTANT: when adding a cloud tier"
# ---------------------------------------------------------------------------

# ---------------------------------------------------------------------------
# Internal: single model call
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
    """
    messages = []

    # Inject context as a system message if provided
    if context:
        context_text = "\n".join(f"{k}: {v}" for k, v in context.items())
        messages.append({
            "role": "system",
            "content": f"Use the following context:\n{context_text}",
        })

    messages.append({"role": "user", "content": prompt})

    # ollama.chat is synchronous; use timeout via the Client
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
# Public: generate()
# ---------------------------------------------------------------------------
def generate(
    prompt: str,
    context: Optional[dict] = None,
    max_tokens: Optional[int] = None,
    temperature: Optional[float] = None,
    sensitive: bool = False,
) -> BridgeResponse:
    """
    Route a prompt through the tier chain and return a BridgeResponse.

    Args:
        prompt:      The text prompt sent to the model.
        context:     Optional dict of key/value pairs injected as a system message.
        max_tokens:  Override default max_tokens from config.
        temperature: Override default temperature from config.
        sensitive:   If True, blocks falling back to cloud providers.

    Returns:
        BridgeResponse with text, source, latency_ms, retries.

    Raises:
        BridgeExhaustedError: If every tier and every retry fails.
    """
    cfg = _load_config()
    logger = _setup_logger(
        cfg["logging"]["log_file"],
        cfg["logging"]["level"],
    )

    # Apply config defaults unless caller overrides
    max_tokens = max_tokens or cfg["generation_defaults"]["max_tokens"]
    temperature = temperature if temperature is not None else cfg["generation_defaults"]["temperature"]

    tiers = cfg["tiers"]
    total_attempts = 0
    overall_start = time.time()

    for tier_cfg in tiers:
        tier_num   = tier_cfg["tier"]
        model      = tier_cfg["name"]
        timeout    = tier_cfg["timeout_seconds"]
        max_retry  = tier_cfg["max_retries"]

        provider   = tier_cfg.get("provider", "ollama")

        if provider == "cloud" and sensitive:
            logger.warning("BRIDGE | tier=%d model=%s | PRIVACY_BLOCK: skipped cloud tier because sensitive=True", tier_num, model)
            continue

        logger.info(
            "BRIDGE | tier=%d model=%s | attempting (timeout=%ds, max_retries=%d)",
            tier_num, model, timeout, max_retry,
        )

        attempts_this_tier = 0
        last_error = None

        for attempt in range(1 + max_retry):   # attempt 0 = first try, then retries
            total_attempts += 1
            attempts_this_tier += 1
            t0 = time.time()

            try:
                text = _call_ollama(
                    model=model,
                    prompt=prompt,
                    context=context,
                    max_tokens=max_tokens,
                    temperature=temperature,
                    timeout_seconds=timeout,
                    logger=logger,
                )
                latency_ms = int((time.time() - t0) * 1000)
                retries_used = attempts_this_tier - 1

                logger.info(
                    "BRIDGE | tier=%d model=%s | SUCCESS latency=%dms retries=%d",
                    tier_num, model, latency_ms, retries_used,
                )

                return BridgeResponse(
                    text=text,
                    source=provider,
                    latency_ms=latency_ms,
                    retries=retries_used,
                )

            except Exception as exc:
                latency_ms = int((time.time() - t0) * 1000)
                last_error = exc
                logger.warning(
                    "BRIDGE | tier=%d model=%s | attempt=%d FAILED after %dms: %s",
                    tier_num, model, attempt + 1, latency_ms, exc,
                )

        # All retries for this tier exhausted — move to next tier
        logger.warning(
            "BRIDGE | tier=%d model=%s | all %d attempt(s) exhausted, escalating.",
            tier_num, model, attempts_this_tier,
        )

    # Every tier failed
    total_elapsed_ms = int((time.time() - overall_start) * 1000)
    logger.error(
        "BRIDGE | ALL TIERS EXHAUSTED after %d total attempts in %dms. Last error: %s",
        total_attempts, total_elapsed_ms, last_error,
    )
    raise BridgeExhaustedError(
        f"All LLM tiers failed after {total_attempts} attempts. "
        f"Last error: {last_error}"
    )
