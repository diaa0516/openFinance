"""
execution/
----------
Hybrid order execution / portfolio optimisation layer.

Default path  : qlib RL execution (PPO, OPDS).
Override path : attach a CustomSignalHook for proprietary microstructure
                signals without touching qlib internals.

Public API:
    from execution.order_executor import OrderExecutor, CustomSignalHook
"""
from execution.order_executor import OrderExecutor, CustomSignalHook

__all__ = ["OrderExecutor", "CustomSignalHook"]
