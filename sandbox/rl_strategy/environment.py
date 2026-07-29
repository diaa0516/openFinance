"""
sandbox/rl_strategy/environment.py
------------------------------------
⚠ SANDBOXED — NOT FOR PRODUCTION USE ⚠

TensorTrade TradingEnvironment + StableBaselines3 PPO agent setup for
rapid RL strategy prototyping.

Decision: HYBRID, SANDBOXED (tensortrade)
Reason  : good for fast prototyping, but still beta software — isolate
          from production.

Dependencies (install separately in sandbox venv):
    pip install tensortrade stable-baselines3 gymnasium

Usage:
    from sandbox.rl_strategy.environment import build_env, build_agent, SANDBOX_WARNING
    print(SANDBOX_WARNING)

    env = build_env(ticker="AAPL", window_size=20)
    agent = build_agent(env)
    agent.learn(total_timesteps=50_000)
    agent.save("sandbox/experiments/ppo_aapl")
"""

from __future__ import annotations

import logging
from typing import Optional

logger = logging.getLogger("sandbox.rl_strategy.environment")

# ---------------------------------------------------------------------------
# Prominent sandbox warning — print this whenever the module is used
# ---------------------------------------------------------------------------
SANDBOX_WARNING = (
    "\n"
    "********************************************************\n"
    "*  !  SANDBOX MODULE -- NOT FOR PRODUCTION USE  !      *\n"
    "*  This module uses TensorTrade (beta software).       *\n"
    "*  Results must NOT feed back into the production      *\n"
    "*  pipeline (run_report.py / api.py).                  *\n"
    "********************************************************\n"
)


# ---------------------------------------------------------------------------
# Dependency guards
# ---------------------------------------------------------------------------
def _require_tensortrade():
    try:
        import tensortrade  # noqa: F401
    except ImportError as exc:
        raise ImportError(
            "tensortrade is not installed.\n"
            "Install it in your sandbox environment:\n"
            "    pip install tensortrade\n"
            "Do NOT install into the main production venv."
        ) from exc


def _require_sb3():
    try:
        from stable_baselines3 import PPO  # noqa: F401
    except ImportError as exc:
        raise ImportError(
            "stable-baselines3 is not installed.\n"
            "Install it in your sandbox environment:\n"
            "    pip install stable-baselines3 gymnasium"
        ) from exc


# ---------------------------------------------------------------------------
# Environment builder
# ---------------------------------------------------------------------------
def build_env(
    ticker: str = "AAPL",
    window_size: int = 20,
    start_date: str = "2022-01-01",
    end_date: str = "2023-12-31",
    initial_balance: float = 100_000.0,
    commission: float = 0.001,
):
    """
    Build a TensorTrade TradingEnvironment for the given ticker.

    Args:
        ticker:          Ticker symbol to pull OHLCV data for via yfinance.
        window_size:     Number of historical bars fed to the agent as observation.
        start_date:      Start of the training/evaluation period.
        end_date:        End of the training/evaluation period.
        initial_balance: Starting cash balance in USD.
        commission:      Commission rate per trade (fraction of trade value).

    Returns:
        A gymnasium-compatible TradingEnvironment instance.

    Raises:
        ImportError: if tensortrade or gymnasium are not installed.
    """
    print(SANDBOX_WARNING)
    _require_tensortrade()
    _require_sb3()

    import yfinance as yf
    import pandas as pd

    from tensortrade.env.default import create
    from tensortrade.feed.core import Stream, DataFeed
    from tensortrade.oms.instruments import USD, BTC
    from tensortrade.oms.exchanges import Exchange
    from tensortrade.oms.services.execution.simulated import execute_order
    from tensortrade.oms.wallets import Wallet, Portfolio
    from tensortrade.agents import DQNAgent

    logger.info(
        "Building TensorTrade env | ticker=%s window=%d %s→%s",
        ticker, window_size, start_date, end_date,
    )

    # -----------------------------------------------------------------------
    # Pull OHLCV data via yfinance
    # -----------------------------------------------------------------------
    raw = yf.download(ticker, start=start_date, end=end_date, progress=False)
    if raw.empty:
        raise ValueError(f"No OHLCV data found for {ticker} in range {start_date}–{end_date}")

    raw = raw[["Open", "High", "Low", "Close", "Volume"]].dropna()
    raw.index = pd.to_datetime(raw.index)
    # yfinance now returns MultiIndex columns e.g. ('Close', 'AAPL'), we just need the first level
    raw.columns = [c[0].lower() if isinstance(c, tuple) else c.lower() for c in raw.columns]

    logger.info("OHLCV data fetched | rows=%d", len(raw))

    # -----------------------------------------------------------------------
    # TensorTrade DataFeed (price streams)
    # -----------------------------------------------------------------------
    price_streams = [
        Stream.source(raw["close"].tolist(), dtype="float").rename(f"{ticker}:/USD-{ticker}"),
    ]

    feed = DataFeed(price_streams)

    # -----------------------------------------------------------------------
    # Exchange and Portfolio
    # -----------------------------------------------------------------------
    from tensortrade.oms.instruments import Instrument
    TICKER_INSTRUMENT = Instrument(ticker, 2, ticker)

    exchange = Exchange(ticker, service=execute_order)(
        Stream.source(raw["close"].tolist(), dtype="float").rename(f"USD-{ticker}")
    )

    portfolio = Portfolio(USD, [
        Wallet(exchange, initial_balance * USD),
        Wallet(exchange, 0 * TICKER_INSTRUMENT),
    ])

    # -----------------------------------------------------------------------
    # Renderer: log to file in sandbox/experiments/
    # -----------------------------------------------------------------------
    from pathlib import Path
    experiments_dir = Path(__file__).parent.parent / "experiments"
    experiments_dir.mkdir(parents=True, exist_ok=True)

    # -----------------------------------------------------------------------
    # Build environment
    # -----------------------------------------------------------------------
    env = create(
        feed=feed,
        portfolio=portfolio,
        action_scheme="managed-risk",
        reward_scheme="risk-adjusted",
        window_size=window_size,
        renderer="screen-log",          # swap to "file" for headless servers
    )

    logger.info("TensorTrade environment built successfully.")
    return env


# ---------------------------------------------------------------------------
# Agent builder (StableBaselines3 PPO)
# ---------------------------------------------------------------------------
def build_agent(env, policy: str = "MlpPolicy", verbose: int = 1):
    """
    Build a StableBaselines3 PPO agent for the given TensorTrade environment.

    Args:
        env:    TradingEnvironment returned by build_env().
        policy: SB3 policy class name ("MlpPolicy", "CnnPolicy", etc.).
        verbose: Verbosity level (0=silent, 1=info, 2=debug).

    Returns:
        Configured PPO agent (not yet trained — call agent.learn()).
    """
    _require_sb3()
    from stable_baselines3 import PPO

    agent = PPO(
        policy=policy,
        env=env,
        verbose=verbose,
        learning_rate=3e-4,
        n_steps=2048,
        batch_size=64,
        n_epochs=10,
        gamma=0.99,
        gae_lambda=0.95,
        clip_range=0.2,
        ent_coef=0.0,
    )

    logger.info(
        "PPO agent built | policy=%s lr=3e-4 n_steps=2048", policy
    )
    return agent
