"""
sandbox/
--------
SANDBOXED experimental components. Nothing in this package is imported by
the production pipeline.

⚠ WARNING: Do NOT import anything from `sandbox` in any production module
  (run_report.py, api.py, dcf_engine.py, llm_bridge, sec_rag, backtesting,
  alpha_research, execution).  This package is for prototyping only.

Current sandboxed modules:
  - sandbox.rl_strategy  — TensorTrade RL strategy prototyping
"""

# Runtime guard: raise if imported from a production entry point
import os as _os
_CALLER = _os.environ.get("TAURIC_ENTRY_POINT", "")
_PRODUCTION_ENTRY_POINTS = {"run_report", "api", "backtesting", "alpha_research", "execution"}

if _CALLER in _PRODUCTION_ENTRY_POINTS:
    raise RuntimeError(
        f"sandbox package was imported from production entry point '{_CALLER}'. "
        "Sandbox modules must not run in production.  "
        "Remove the import or set TAURIC_ENTRY_POINT=sandbox when experimenting."
    )
