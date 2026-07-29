"""
sandbox/rl_strategy/run_experiment.py
---------------------------------------
⚠ SANDBOXED — NOT FOR PRODUCTION USE ⚠

Standalone CLI entry point for running TensorTrade + PPO experiments.
Produces logs and model checkpoints in sandbox/experiments/.

Usage:
    python -m sandbox.rl_strategy.run_experiment --ticker AAPL
    python -m sandbox.rl_strategy.run_experiment --ticker MSFT --timesteps 100000 --window 30

The model is saved to:
    sandbox/experiments/<ticker>_ppo_<timestamp>/
"""

from __future__ import annotations

import argparse
import logging
import os
import sys
from datetime import datetime
from pathlib import Path

# Ensure repo root is on the path when run as __main__
_REPO_ROOT = Path(__file__).parent.parent.parent
sys.path.insert(0, str(_REPO_ROOT))

# Set sandbox entry point so the guard in sandbox/__init__.py doesn't fire
os.environ["TAURIC_ENTRY_POINT"] = "sandbox"

from sandbox.rl_strategy.environment import build_env, build_agent, SANDBOX_WARNING

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)-8s | %(message)s",
)
logger = logging.getLogger("sandbox.run_experiment")

EXPERIMENTS_DIR = Path(__file__).parent.parent / "experiments"
EXPERIMENTS_DIR.mkdir(parents=True, exist_ok=True)


def run_experiment(
    ticker: str,
    start_date: str,
    end_date: str,
    window_size: int,
    timesteps: int,
    initial_balance: float,
) -> Path:
    """
    Train a PPO agent on TensorTrade for the given ticker and save the result.

    Returns the path to the saved model directory.
    """
    print(SANDBOX_WARNING)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    experiment_name = f"{ticker}_ppo_{timestamp}"
    experiment_dir = EXPERIMENTS_DIR / experiment_name
    experiment_dir.mkdir(parents=True, exist_ok=True)

    # -----------------------------------------------------------------------
    # Write experiment manifest
    # -----------------------------------------------------------------------
    manifest = {
        "ticker": ticker,
        "start_date": start_date,
        "end_date": end_date,
        "window_size": window_size,
        "timesteps": timesteps,
        "initial_balance": initial_balance,
        "experiment_name": experiment_name,
        "timestamp": timestamp,
        "status": "started",
    }

    import json
    manifest_path = experiment_dir / "manifest.json"
    manifest_path.write_text(json.dumps(manifest, indent=2))
    logger.info("Experiment manifest written to %s", manifest_path)

    # -----------------------------------------------------------------------
    # Build environment and agent
    # -----------------------------------------------------------------------
    logger.info("Building environment for %s ...", ticker)
    env = build_env(
        ticker=ticker,
        window_size=window_size,
        start_date=start_date,
        end_date=end_date,
        initial_balance=initial_balance,
    )

    logger.info("Building PPO agent ...")
    agent = build_agent(env)

    # -----------------------------------------------------------------------
    # Train
    # -----------------------------------------------------------------------
    logger.info("Starting training | timesteps=%d ...", timesteps)
    agent.learn(total_timesteps=timesteps)
    logger.info("Training complete.")

    # -----------------------------------------------------------------------
    # Save model
    # -----------------------------------------------------------------------
    model_path = experiment_dir / "ppo_model"
    agent.save(str(model_path))
    logger.info("Model saved to %s", model_path)

    # Update manifest status
    manifest["status"] = "completed"
    manifest["model_path"] = str(model_path)
    manifest_path.write_text(json.dumps(manifest, indent=2))

    # -----------------------------------------------------------------------
    # Final evaluation (1 episode)
    # -----------------------------------------------------------------------
    logger.info("Running evaluation episode ...")
    
    reset_result = env.reset()
    obs = reset_result[0] if isinstance(reset_result, tuple) else reset_result
    
    done = False
    total_reward = 0.0
    steps = 0
    while not done:
        action, _ = agent.predict(obs, deterministic=True)
        step_result = env.step(action)
        
        if len(step_result) == 4:
            obs, reward, done, _ = step_result
        else:
            obs, reward, terminated, truncated, _ = step_result
            done = terminated or truncated
            
        total_reward += float(reward)
        steps += 1

    logger.info(
        "Evaluation complete | steps=%d total_reward=%.4f", steps, total_reward
    )

    eval_results = {"steps": steps, "total_reward": total_reward}
    eval_path = experiment_dir / "eval_results.json"
    eval_path.write_text(json.dumps(eval_results, indent=2))

    print(f"\n[OK] Experiment '{experiment_name}' complete.")
    print(f"   Model     : {model_path}.zip")
    print(f"   Eval steps: {steps}  |  Total reward: {total_reward:.4f}")
    print(f"   Outputs   : {experiment_dir}")

    return experiment_dir


def main():
    parser = argparse.ArgumentParser(
        description="Run a sandboxed TensorTrade PPO experiment.",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter,
    )
    parser.add_argument("--ticker", type=str, default="AAPL", help="Ticker symbol")
    parser.add_argument("--start", type=str, default="2022-01-01", help="Training start date")
    parser.add_argument("--end", type=str, default="2023-12-31", help="Training end date")
    parser.add_argument("--window", type=int, default=20, help="Observation window size (bars)")
    parser.add_argument("--timesteps", type=int, default=50_000, help="Total PPO training timesteps")
    parser.add_argument("--balance", type=float, default=100_000.0, help="Initial account balance")

    args = parser.parse_args()

    run_experiment(
        ticker=args.ticker.upper(),
        start_date=args.start,
        end_date=args.end,
        window_size=args.window,
        timesteps=args.timesteps,
        initial_balance=args.balance,
    )


if __name__ == "__main__":
    main()
