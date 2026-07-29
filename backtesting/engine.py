"""
backtesting/engine.py
---------------------
Wraps qlib's backtest module to provide battle-tested cost and slippage
modelling.  Callers interact only with run_backtest() and BacktestResult —
all qlib internals are contained within this module.

Decision: REPLACE (custom backtesting engine → qlib backtest module)
Reason  : battle-tested cost and slippage modelling; high risk to rebuild
          yourself.

Usage:
    from backtesting.engine import run_backtest

    result = run_backtest(
        strategy_config={
            "class": "TopkDropoutStrategy",
            "kwargs": {"topk": 50, "n_drop": 5},
        },
        start_time="2020-01-01",
        end_time="2023-12-31",
        market="csi300",
    )
    print(result.sharpe, result.annual_return)
"""

from __future__ import annotations

import logging
from dataclasses import dataclass, field
from typing import Any, Dict, Optional

logger = logging.getLogger("backtesting.engine")


# ---------------------------------------------------------------------------
# Public result type
# ---------------------------------------------------------------------------
@dataclass
class BacktestResult:
    """Structured result returned by run_backtest()."""
    strategy_name: str
    start_time: str
    end_time: str
    market: str

    # Core performance metrics (populated from qlib report)
    annual_return: float = 0.0
    sharpe: float = 0.0
    max_drawdown: float = 0.0
    turnover: float = 0.0
    information_ratio: float = 0.0

    # Raw qlib report dict for callers that need deeper analysis
    raw_report: Dict[str, Any] = field(default_factory=dict)

    def __str__(self) -> str:
        return (
            f"BacktestResult({self.strategy_name} | {self.start_time}–{self.end_time})\n"
            f"  Annual Return : {self.annual_return:.2%}\n"
            f"  Sharpe        : {self.sharpe:.3f}\n"
            f"  Max Drawdown  : {self.max_drawdown:.2%}\n"
            f"  Turnover      : {self.turnover:.2%}\n"
            f"  Info Ratio    : {self.information_ratio:.3f}"
        )


# ---------------------------------------------------------------------------
# qlib initialisation (lazy — only when run_backtest() is called)
# ---------------------------------------------------------------------------
def _ensure_qlib_initialized(qlib_data_path: Optional[str] = None, market: str = "us") -> None:
    """
    Initialise qlib if it hasn't been already.
    Raises ImportError with a helpful message if pyqlib is not installed.
    """
    try:
        import qlib
        from qlib.constant import REG_US
    except ImportError as exc:
        raise ImportError(
            "pyqlib is not installed.  Run:\n"
            "    pip install pyqlib\n"
            "and follow the qlib data download guide at https://qlib.readthedocs.io"
        ) from exc

    if qlib_data_path is None:
        import os
        qlib_data_path = os.environ.get("QLIB_DATA_PATH", "~/.qlib/qlib_data/us_data")

    qlib.init(
        provider_uri=qlib_data_path,
        region=REG_US,
    )
    logger.info("qlib initialized (US) with data path: %s", qlib_data_path)


# ---------------------------------------------------------------------------
# Core public function
# ---------------------------------------------------------------------------
def run_backtest(
    strategy_config: Dict[str, Any],
    start_time: str = "2020-01-01",
    end_time: str = "2023-12-31",
    market: str = "csi300",
    benchmark: str = "SH000300",
    account: float = 1_000_000,
    qlib_data_path: Optional[str] = None,
    cost_config: Optional[Dict[str, Any]] = None,
) -> BacktestResult:
    """
    Run a qlib backtest for the given strategy configuration.

    Args:
        strategy_config: Dict with 'class' (strategy class name) and 'kwargs'.
                         Example: {"class": "TopkDropoutStrategy", "kwargs": {"topk": 50}}
        start_time:      Backtest start date (YYYY-MM-DD).
        end_time:        Backtest end date (YYYY-MM-DD).
        market:          qlib market universe (e.g. "csi300", "csi500").
        benchmark:       Benchmark ticker for excess-return metrics.
        account:         Starting account value in base currency.
        qlib_data_path:  Override for the qlib data directory.
                         Falls back to QLIB_DATA_PATH env var or ~/.qlib default.
        cost_config:     Override default cost/slippage model.
                         Defaults to qlib's built-in trade_cost_model.

    Returns:
        BacktestResult with performance metrics and raw qlib report.

    Raises:
        ImportError: if pyqlib is not installed.
        ValueError:  if the strategy class cannot be resolved.
    """
    _ensure_qlib_initialized(qlib_data_path, market)

    # Late imports — only after qlib is confirmed installed
    from qlib.backtest import backtest, executor as qlib_executor
    from qlib.contrib.strategy import TopkDropoutStrategy
    from qlib.contrib.evaluate import (
        risk_analysis,
        backtest_stats,
    )
    from qlib.contrib.report import analysis_model, analysis_position

    # -----------------------------------------------------------------------
    # Resolve strategy class
    # -----------------------------------------------------------------------
    STRATEGY_REGISTRY: Dict[str, Any] = {
        "TopkDropoutStrategy": TopkDropoutStrategy,
    }

    strategy_cls_name = strategy_config.get("class", "TopkDropoutStrategy")
    strategy_cls = STRATEGY_REGISTRY.get(strategy_cls_name)

    if strategy_cls is None:
        # Attempt dynamic import for custom strategies
        try:
            import importlib
            module_path, cls_name = strategy_cls_name.rsplit(".", 1)
            mod = importlib.import_module(module_path)
            strategy_cls = getattr(mod, cls_name)
            logger.info("Loaded custom strategy class: %s", strategy_cls_name)
        except Exception as exc:
            raise ValueError(
                f"Unknown strategy class '{strategy_cls_name}'. "
                "Register it in STRATEGY_REGISTRY or pass the full module path."
            ) from exc

    strategy_kwargs = strategy_config.get("kwargs", {})
    strategy = strategy_cls(**strategy_kwargs)

    # -----------------------------------------------------------------------
    # Cost / slippage model (qlib built-in by default)
    # -----------------------------------------------------------------------
    if cost_config is None:
        cost_config = {
            "open_cost": 0.0005,
            "close_cost": 0.0015,
            "min_cost": 5,
            "trade_unit": 100,
        }

    executor_config = {
        "class": "SimulatorExecutor",
        "module_path": "qlib.backtest.executor",
        "kwargs": {
            "time_per_step": "day",
            "generate_portfolio_metrics": True,
            **cost_config,
        },
    }

    # -----------------------------------------------------------------------
    # Run qlib backtest
    # -----------------------------------------------------------------------
    logger.info(
        "Starting qlib backtest | strategy=%s market=%s %s→%s account=%.0f",
        strategy_cls_name, market, start_time, end_time, account,
    )

    portfolio_metric_dict, indicator_dict = backtest(
        start_time=start_time,
        end_time=end_time,
        strategy=strategy,
        executor=executor_config,
        account=account,
        benchmark=benchmark,
        exchange_kwargs={
            "limit_threshold": 0.095,   # 9.5% daily limit (CN market)
            "deal_price": "close",
            "open_cost": cost_config["open_cost"],
            "close_cost": cost_config["close_cost"],
            "min_cost": cost_config["min_cost"],
        },
    )

    # -----------------------------------------------------------------------
    # Extract performance metrics from qlib report
    # -----------------------------------------------------------------------
    freq = "day"
    report_normal_df, positions_df = portfolio_metric_dict.get(freq, (None, None))

    raw_report: Dict[str, Any] = {}
    annual_return = sharpe = max_drawdown = turnover = ir = 0.0

    if report_normal_df is not None:
        try:
            analysis = risk_analysis(report_normal_df["return"] - report_normal_df["bench"])
            raw_report = analysis.to_dict() if hasattr(analysis, "to_dict") else {}

            stats = backtest_stats(report_normal_df)
            annual_return = float(stats.get("annualized_return", 0.0))
            sharpe = float(stats.get("information_ratio", 0.0))  # IR in qlib == Sharpe vs benchmark
            max_drawdown = float(stats.get("max_drawdown", 0.0))
            turnover = float(stats.get("turnover", 0.0))
            ir = float(stats.get("information_ratio", 0.0))

            logger.info(
                "Backtest complete | annual_return=%.2f%% sharpe=%.3f max_dd=%.2f%%",
                annual_return * 100, sharpe, max_drawdown * 100,
            )
        except Exception as exc:
            logger.warning("Could not parse qlib performance metrics: %s", exc)

    return BacktestResult(
        strategy_name=strategy_cls_name,
        start_time=start_time,
        end_time=end_time,
        market=market,
        annual_return=annual_return,
        sharpe=sharpe,
        max_drawdown=max_drawdown,
        turnover=turnover,
        information_ratio=ir,
        raw_report=raw_report,
    )


if __name__ == "__main__":
    # Quick smoke test — requires qlib + data to be installed
    result = run_backtest(
        strategy_config={
            "class": "TopkDropoutStrategy",
            "kwargs": {"topk": 50, "n_drop": 5},
        },
        start_time="2022-01-01",
        end_time="2023-06-30",
    )
    print(result)
