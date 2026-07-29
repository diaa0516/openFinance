"""
backtesting/
------------
Replaces the custom backtesting engine with qlib's battle-tested backtest
module, which provides cost and slippage modeling out of the box.

Public API:
    from backtesting.engine import run_backtest, BacktestResult
"""
from backtesting.engine import run_backtest, BacktestResult

__all__ = ["run_backtest", "BacktestResult"]
