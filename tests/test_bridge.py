"""
tests/test_bridge.py
--------------------
Three tests for the LLM bridge:

  TEST 1 — Happy path:
    Normal generate() call. Expects tier 1 (qwen) to succeed.

  TEST 2 — Fallback path:
    We temporarily rename the tier-1 model to a nonexistent name in config,
    then call generate(). Expects tier 2 (llama3.2) to be used.

  TEST 3 — All tiers exhausted:
    Both models set to nonexistent names. Expects BridgeExhaustedError.

Run with:  .\\venv\\Scripts\\python tests\\test_bridge.py

NOTE on config mutation strategy:
  We back up and restore the raw bytes of config.yaml around each test that
  needs to mutate it.  This preserves YAML comments exactly — using yaml.dump()
  to restore would silently strip all inline documentation from the file, which
  defeats the purpose of having a human-readable config.
"""

import sys
import os
import contextlib

# Make sure imports resolve from the project root
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from llm_bridge.router import generate, BridgeExhaustedError
import yaml
from pathlib import Path

CONFIG_PATH = Path("llm_bridge/config.yaml")
PASS = "\033[92m[PASS]\033[0m"
FAIL = "\033[91m[FAIL]\033[0m"


def load_cfg() -> dict:
    """Parse config for reading values only — never pass result to save_cfg."""
    with open(CONFIG_PATH, "r", encoding="utf-8") as f:
        return yaml.safe_load(f)


@contextlib.contextmanager
def patched_config(overrides: dict):
    """
    Context manager that temporarily overwrites specific tier fields in
    config.yaml and restores the ORIGINAL FILE BYTES (including all comments)
    on exit — even if the test raises an exception.

    overrides format:  {tier_index: {field: value, ...}, ...}
    Example:  {0: {"name": "fake:model", "timeout_seconds": 5, "max_retries": 0}}
    """
    # Read and preserve original bytes BEFORE any mutation
    original_bytes = CONFIG_PATH.read_bytes()
    cfg = yaml.safe_load(original_bytes)

    try:
        for tier_idx, fields in overrides.items():
            for key, val in fields.items():
                cfg["tiers"][tier_idx][key] = val
        # Write patched version as YAML (comments lost here is fine — it's temporary)
        CONFIG_PATH.write_text(
            yaml.dump(cfg, default_flow_style=False), encoding="utf-8"
        )
        yield cfg
    finally:
        # Always restore original bytes — comments included
        CONFIG_PATH.write_bytes(original_bytes)


# -----------------------------------------------------------------------
# TEST 1 — Happy path (tier 1 works)
# -----------------------------------------------------------------------
def test_happy_path():
    print("\n--- TEST 1: Happy path (tier 1 should serve) ---")
    try:
        result = generate(
            "In one sentence, what does Apple Inc. do?",
            max_tokens=60,
        )
        assert result.text, "Response text is empty"
        assert result.tier == 1, f"Expected tier 1, got tier {result.tier}"
        print(f"{PASS} tier={result.tier}  model={result.model}  latency={result.latency_ms}ms  retries={result.retries}")
        print(f"       Response: {result.text[:120]}")
        return True
    except Exception as exc:
        print(f"{FAIL} Unexpected error: {exc}")
        return False


# -----------------------------------------------------------------------
# TEST 2 — Fallback path (tier 1 broken → tier 2 serves)
# -----------------------------------------------------------------------
def test_fallback():
    print("\n--- TEST 2: Fallback path (break tier 1, tier 2 should serve) ---")
    try:
        with patched_config({
            0: {"name": "nonexistent-model:fake", "timeout_seconds": 10, "max_retries": 0}
        }):
            result = generate(
                "In one sentence, what does Apple Inc. do?",
                max_tokens=60,
            )
        assert result.text, "Response text is empty"
        assert result.tier == 2, f"Expected tier 2, got tier {result.tier}"
        print(f"{PASS} tier={result.tier}  model={result.model}  latency={result.latency_ms}ms  retries={result.retries}")
        print(f"       Response: {result.text[:120]}")
        return True
    except BridgeExhaustedError as exc:
        print(f"{FAIL} Bridge exhausted unexpectedly: {exc}")
        return False
    except Exception as exc:
        print(f"{FAIL} Unexpected error: {exc}")
        return False


# -----------------------------------------------------------------------
# TEST 3 — All tiers exhausted → BridgeExhaustedError
# -----------------------------------------------------------------------
def test_all_exhausted():
    print("\n--- TEST 3: All tiers exhausted (should raise BridgeExhaustedError) ---")
    try:
        with patched_config({
            0: {"name": "nonexistent-model:fake", "timeout_seconds": 5, "max_retries": 0},
            1: {"name": "nonexistent-model:fake", "timeout_seconds": 5, "max_retries": 0},
        }):
            generate("test", max_tokens=10)
        print(f"{FAIL} Expected BridgeExhaustedError but got a response")
        return False
    except BridgeExhaustedError:
        print(f"{PASS} BridgeExhaustedError raised correctly — all tiers failed as expected.")
        return True
    except Exception as exc:
        print(f"{FAIL} Wrong exception type: {type(exc).__name__}: {exc}")
        return False


# -----------------------------------------------------------------------
# Run all tests
# -----------------------------------------------------------------------
if __name__ == "__main__":
    results = [
        test_happy_path(),
        test_fallback(),
        test_all_exhausted(),
    ]

    passed = sum(results)
    total = len(results)
    print(f"\n{'='*50}")
    print(f"Results: {passed}/{total} tests passed")
    print(f"{'='*50}")
    if passed < total:
        print("Check logs/bridge.log for details.")
        sys.exit(1)
