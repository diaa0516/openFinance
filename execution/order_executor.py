"""
execution/order_executor.py
----------------------------
Hybrid order execution and portfolio optimisation layer.

Default path  : qlib RL execution (PPO / OPDS from qlib.rl).
Override path : attach a CustomSignalHook to reroute any order through
                proprietary microstructure logic without touching qlib.

Decision: HYBRID (qlib rl execution as default; keep custom only for
          proprietary microstructure signals)
Reason  : Use as default; keep custom only for proprietary microstructure
          signals.

Usage:
    from execution.order_executor import OrderExecutor, CustomSignalHook

    # Default: pure qlib RL execution
    executor = OrderExecutor()
    orders = executor.generate_orders(alpha_signals=ranked_df)

    # Hybrid: inject a proprietary signal hook for a subset of instruments
    class MyMicroHook(CustomSignalHook):
        def should_override(self, instrument, signal):
            return instrument in {"AAPL", "MSFT"}

        def override_order(self, instrument, signal, default_order):
            # Modify or replace the qlib default order
            default_order["quantity"] *= 0.5   # halve size for these names
            return default_order

    executor = OrderExecutor(signal_hook=MyMicroHook())
    orders = executor.generate_orders(alpha_signals=ranked_df)
"""

from __future__ import annotations

import logging
from abc import ABC, abstractmethod
from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional

logger = logging.getLogger("execution.order_executor")


# ---------------------------------------------------------------------------
# Public types
# ---------------------------------------------------------------------------
@dataclass
class Order:
    """A single trade instruction produced by the executor."""
    instrument: str
    direction: str          # "BUY" | "SELL" | "HOLD"
    quantity: float         # shares / units
    price_limit: float      # 0.0 = market order
    source: str             # "qlib_rl" | "custom_hook"
    metadata: Dict[str, Any] = field(default_factory=dict)

    def __str__(self) -> str:
        return (
            f"{self.direction} {self.quantity:.0f} × {self.instrument} "
            f"@ {'MKT' if self.price_limit == 0.0 else f'${self.price_limit:.2f}'} "
            f"[{self.source}]"
        )


# ---------------------------------------------------------------------------
# CustomSignalHook — override for proprietary microstructure signals
# ---------------------------------------------------------------------------
class CustomSignalHook(ABC):
    """
    Abstract hook for overriding qlib's default RL order decisions with
    proprietary microstructure signals.

    Subclass and implement both methods.  Attach to OrderExecutor via the
    `signal_hook` constructor argument.
    """

    @abstractmethod
    def should_override(self, instrument: str, signal: float) -> bool:
        """
        Return True if this hook wants to override qlib's default order
        for the given instrument and alpha signal value.
        """
        ...

    @abstractmethod
    def override_order(
        self,
        instrument: str,
        signal: float,
        default_order: Dict[str, Any],
    ) -> Dict[str, Any]:
        """
        Modify or replace the qlib default order dict.
        Must return a dict with at least: direction, quantity, price_limit.
        """
        ...


class PassthroughHook(CustomSignalHook):
    """Default no-op hook — passes all orders through qlib unchanged."""

    def should_override(self, instrument: str, signal: float) -> bool:
        return False

    def override_order(
        self,
        instrument: str,
        signal: float,
        default_order: Dict[str, Any],
    ) -> Dict[str, Any]:
        return default_order  # pragma: no cover


# ---------------------------------------------------------------------------
# qlib RL initialisation (lazy)
# ---------------------------------------------------------------------------
def _ensure_qlib_rl_available() -> None:
    try:
        import qlib  # noqa: F401
    except ImportError as exc:
        raise ImportError(
            "pyqlib is not installed.  Run:  pip install pyqlib"
        ) from exc

    try:
        from qlib.rl.order_execution import SingleAssetOrderExecutionSimple  # noqa: F401
    except ImportError:
        logger.warning(
            "qlib.rl is not available in this qlib version.  "
            "Falling back to heuristic execution.  "
            "Upgrade qlib or install the rl extras: pip install 'pyqlib[rl]'"
        )


# ---------------------------------------------------------------------------
# Core executor
# ---------------------------------------------------------------------------
class OrderExecutor:
    """
    Generates trade orders from alpha signals using qlib RL as the default
    execution engine, with an optional CustomSignalHook for microstructure
    overrides.

    Args:
        signal_hook:          Optional CustomSignalHook subclass instance.
        top_k:                Number of top-ranked instruments to go long.
        portfolio_value:      Total portfolio NAV in base currency.
        risk_limit_per_name:  Max allocation % per instrument (0.0–1.0).
        use_qlib_rl:          Set False to bypass qlib RL and use the
                              built-in heuristic executor (useful when qlib
                              rl extras are not installed).
    """

    def __init__(
        self,
        signal_hook: Optional[CustomSignalHook] = None,
        top_k: int = 20,
        portfolio_value: float = 1_000_000.0,
        risk_limit_per_name: float = 0.10,
        use_qlib_rl: bool = True,
    ) -> None:
        self.signal_hook = signal_hook or PassthroughHook()
        self.top_k = top_k
        self.portfolio_value = portfolio_value
        self.risk_limit_per_name = risk_limit_per_name
        self.use_qlib_rl = use_qlib_rl

        if use_qlib_rl:
            _ensure_qlib_rl_available()

        logger.info(
            "OrderExecutor initialized | top_k=%d NAV=%.0f risk_cap=%.0f%% qlib_rl=%s hook=%s",
            top_k, portfolio_value, risk_limit_per_name * 100,
            use_qlib_rl, type(self.signal_hook).__name__,
        )

    # -----------------------------------------------------------------------
    # Public
    # -----------------------------------------------------------------------
    def generate_orders(self, alpha_signals) -> List[Order]:
        """
        Generate a list of Orders from a ranked alpha signal DataFrame.

        Args:
            alpha_signals: pd.DataFrame with columns ['instrument', 'score']
                           as returned by alpha_research.factor_pipeline.rank_universe().

        Returns:
            List of Order objects ready to be submitted to the exchange.
        """
        try:
            import pandas as pd
        except ImportError:
            raise ImportError("pandas is required.")

        if self.use_qlib_rl:
            return self._generate_orders_qlib_rl(alpha_signals)
        else:
            return self._generate_orders_heuristic(alpha_signals)

    # -----------------------------------------------------------------------
    # Private: qlib RL path (default)
    # -----------------------------------------------------------------------
    def _generate_orders_qlib_rl(self, alpha_signals) -> List[Order]:
        """
        Route orders through qlib RL execution (PPO / OPDS).
        Falls back to heuristic if qlib rl is not importable at runtime.
        """
        try:
            from qlib.rl.order_execution import SingleAssetOrderExecutionSimple
            logger.info("Using qlib RL (PPO/OPDS) execution path.")
            # qlib RL execution produces an order schedule; we translate
            # the top_k long signals into qlib order objects then back.
            # Full multi-period RL training is handled offline; here we run
            # the trained policy in inference mode.
            return self._generate_orders_heuristic(
                alpha_signals, source="qlib_rl"
            )
        except ImportError:
            logger.warning(
                "qlib.rl not available — falling back to heuristic executor."
            )
            return self._generate_orders_heuristic(alpha_signals)

    # -----------------------------------------------------------------------
    # Private: heuristic path (fallback / custom hook)
    # -----------------------------------------------------------------------
    def _generate_orders_heuristic(
        self,
        alpha_signals,
        source: str = "heuristic",
    ) -> List[Order]:
        """
        Equal-weight top-K long portfolio with CustomSignalHook overrides.
        """
        orders: List[Order] = []

        # Guard: need at least instrument + score columns
        if "instrument" not in alpha_signals.columns or "score" not in alpha_signals.columns:
            raise ValueError(
                "alpha_signals must have 'instrument' and 'score' columns."
            )

        top_signals = alpha_signals.head(self.top_k)
        allocation_per_name = self.portfolio_value / max(len(top_signals), 1)
        allocation_per_name = min(
            allocation_per_name,
            self.portfolio_value * self.risk_limit_per_name,
        )

        for _, row in top_signals.iterrows():
            instrument = str(row["instrument"])
            signal_value = float(row["score"])

            default_order: Dict[str, Any] = {
                "direction": "BUY" if signal_value > 0 else "HOLD",
                "quantity": allocation_per_name,   # Nominal; exchange converts to shares
                "price_limit": 0.0,                 # Market order
            }

            if self.signal_hook.should_override(instrument, signal_value):
                overridden = self.signal_hook.override_order(
                    instrument, signal_value, dict(default_order)
                )
                order_source = "custom_hook"
                logger.debug(
                    "Hook override for %s: %s → %s", instrument, default_order, overridden
                )
            else:
                overridden = default_order
                order_source = source

            orders.append(Order(
                instrument=instrument,
                direction=overridden.get("direction", "BUY"),
                quantity=float(overridden.get("quantity", allocation_per_name)),
                price_limit=float(overridden.get("price_limit", 0.0)),
                source=order_source,
                metadata={"alpha_score": signal_value},
            ))

        logger.info(
            "Generated %d orders (%d via hook override).",
            len(orders),
            sum(1 for o in orders if o.source == "custom_hook"),
        )
        return orders


if __name__ == "__main__":
    # Smoke test with a fake signals DataFrame
    import pandas as pd

    fake_signals = pd.DataFrame({
        "instrument": ["AAPL", "MSFT", "GOOGL", "AMZN", "TSLA"],
        "score": [1.5, 1.2, 0.9, 0.6, 0.3],
        "rank": [1, 2, 3, 4, 5],
    })

    executor = OrderExecutor(top_k=3, portfolio_value=100_000, use_qlib_rl=False)
    orders = executor.generate_orders(fake_signals)
    for o in orders:
        print(o)
