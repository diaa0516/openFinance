"""
alpha_research/factor_pipeline.py
----------------------------------
Loads qlib's Alpha158 or Alpha360 dataset and ranks a universe of tickers
by factor scores.  Proprietary microstructure signals can be injected via
CustomFactorMixin without modifying qlib internals.

Decision: REPLACE / HYBRID (custom factor pipeline → qlib alpha158/360, rd-agent)
Reason  : 40+ SOTA models plus automated factor mining out of the box.

Usage:
    from alpha_research.factor_pipeline import load_alpha_factors, rank_universe

    # Load Alpha158 factor scores for AAPL, MSFT from 2023
    factors_df = load_alpha_factors(
        instruments=["AAPL", "MSFT"],
        start_time="2023-01-01",
        end_time="2023-12-31",
        dataset="Alpha158",
    )

    # Rank the universe by composite score
    ranked = rank_universe(factors_df)
    print(ranked.head(10))
"""

from __future__ import annotations

import logging
from typing import List, Literal, Optional, Type

logger = logging.getLogger("alpha_research.factor_pipeline")

# ---------------------------------------------------------------------------
# Custom factor mixin — override to inject proprietary microstructure signals
# ---------------------------------------------------------------------------
class CustomFactorMixin:
    """
    Subclass this to add proprietary microstructure signals on top of
    qlib Alpha158/360 factors.  Override compute_custom_factors() and the
    results will be merged with the qlib factor DataFrame before ranking.

    Example:
        class MyMicroFactors(CustomFactorMixin):
            def compute_custom_factors(self, instruments, start_time, end_time):
                # Return a pd.DataFrame with the same (date, instrument) index
                # as the qlib factor output.
                ...
    """
    def compute_custom_factors(
        self,
        instruments: List[str],
        start_time: str,
        end_time: str,
    ):
        """
        Override this method to return a pd.DataFrame of custom factor values.
        The DataFrame must have a MultiIndex (datetime, instrument) matching
        the qlib dataset output.

        Returns None by default (no custom factors).
        """
        return None


# ---------------------------------------------------------------------------
# qlib initialisation helper (shared with backtesting.engine)
# ---------------------------------------------------------------------------
def _ensure_qlib_initialized(qlib_data_path: Optional[str] = None) -> None:
    try:
        import qlib
        from qlib.constant import REG_US
    except ImportError as exc:
        raise ImportError(
            "pyqlib is not installed.  Run:\n"
            "    pip install pyqlib\n"
            "See https://qlib.readthedocs.io for data setup."
        ) from exc

    if qlib_data_path is None:
        import os
        qlib_data_path = os.environ.get("QLIB_DATA_PATH", "~/.qlib/qlib_data/us_data")

    qlib.init(provider_uri=qlib_data_path, region=REG_US)
    logger.info("qlib initialized (US) | data_path=%s", qlib_data_path)


# ---------------------------------------------------------------------------
# Public: load_alpha_factors()
# ---------------------------------------------------------------------------
def load_alpha_factors(
    instruments: List[str],
    start_time: str = "2022-01-01",
    end_time: str = "2023-12-31",
    dataset: Literal["Alpha158", "Alpha360"] = "Alpha158",
    label_type: str = "Returns",
    qlib_data_path: Optional[str] = None,
    custom_factor_mixin: Optional[CustomFactorMixin] = None,
):
    """
    Load qlib Alpha158 or Alpha360 factor scores for a list of instruments.

    Args:
        instruments:         List of ticker symbols (must exist in qlib data).
        start_time:          Start date for factor computation (YYYY-MM-DD).
        end_time:            End date for factor computation (YYYY-MM-DD).
        dataset:             "Alpha158" (158 hand-crafted factors) or
                             "Alpha360" (360 price/volume factors).
        label_type:          qlib label definition ("Returns", "CS_Rank_Ret", etc.).
        qlib_data_path:      Override for qlib data directory.
        custom_factor_mixin: Instance of CustomFactorMixin to add proprietary
                             signals on top of qlib factors.

    Returns:
        pd.DataFrame with MultiIndex (datetime, instrument) and one column
        per alpha factor.  Includes custom factors if a mixin is provided.

    Raises:
        ImportError: if pyqlib is not installed.
        ValueError:  if dataset name is unrecognised.
    """
    _ensure_qlib_initialized(qlib_data_path)

    try:
        import pandas as pd
        from qlib.contrib.data.handler import Alpha158, Alpha360
    except ImportError as exc:
        raise ImportError(
            "Could not import qlib data handlers.  "
            "Ensure pyqlib is installed correctly: pip install pyqlib"
        ) from exc

    DATASET_MAP = {
        "Alpha158": Alpha158,
        "Alpha360": Alpha360,
    }

    if dataset not in DATASET_MAP:
        raise ValueError(
            f"Unknown dataset '{dataset}'.  Choose from {list(DATASET_MAP.keys())}."
        )

    handler_cls = DATASET_MAP[dataset]

    logger.info(
        "Loading %s factors | instruments=%s %s→%s",
        dataset, instruments, start_time, end_time,
    )

    handler = handler_cls(
        start_time=start_time,
        end_time=end_time,
        fit_start_time=start_time,
        fit_end_time=end_time,
        instruments=instruments,
        infer_processors=[],
        learn_processors=[],
    )

    factors_df = handler.fetch(data_key="infer")

    logger.info(
        "%s factors loaded | shape=%s", dataset, factors_df.shape
    )

    # -----------------------------------------------------------------------
    # Merge proprietary microstructure factors if a mixin is provided
    # -----------------------------------------------------------------------
    if custom_factor_mixin is not None:
        logger.info("Computing custom microstructure factors via %s ...", type(custom_factor_mixin).__name__)
        custom_df = custom_factor_mixin.compute_custom_factors(
            instruments=instruments,
            start_time=start_time,
            end_time=end_time,
        )
        if custom_df is not None:
            # Join on the shared MultiIndex — left join keeps all qlib rows
            factors_df = factors_df.join(custom_df, how="left")
            logger.info(
                "Custom factors merged | final shape=%s", factors_df.shape
            )

    return factors_df


# ---------------------------------------------------------------------------
# Public: rank_universe()
# ---------------------------------------------------------------------------
def rank_universe(
    factors_df,
    composite_method: Literal["equal_weight", "ic_weight"] = "equal_weight",
    ascending: bool = False,
):
    """
    Rank a universe of instruments by a composite alpha score.

    Args:
        factors_df:       DataFrame returned by load_alpha_factors().
        composite_method: How to combine factors into a single score.
                          "equal_weight" → mean of all factor z-scores.
                          "ic_weight"    → IC-weighted mean (experimental).
        ascending:        If True, rank lowest score first (short signal).

    Returns:
        pd.DataFrame with columns ['instrument', 'score', 'rank'],
        sorted by score descending (or ascending if specified).
    """
    try:
        import pandas as pd
        import numpy as np
    except ImportError:
        raise ImportError("pandas and numpy are required.")

    logger.info(
        "Ranking universe | method=%s factors=%d",
        composite_method, factors_df.shape[1],
    )

    # Z-score normalise each factor cross-sectionally at each date
    z_scores = factors_df.groupby(level=0).transform(
        lambda x: (x - x.mean()) / (x.std() + 1e-9)
    )

    if composite_method == "equal_weight":
        composite_score = z_scores.mean(axis=1)
    elif composite_method == "ic_weight":
        # Placeholder: equal weight until IC estimation is wired up
        logger.warning(
            "ic_weight not yet implemented; falling back to equal_weight."
        )
        composite_score = z_scores.mean(axis=1)
    else:
        raise ValueError(f"Unknown composite_method '{composite_method}'.")

    ranked_df = (
        composite_score
        .reset_index()
        .rename(columns={0: "score"})
    )

    if "instrument" not in ranked_df.columns:
        # qlib MultiIndex is (datetime, instrument)
        ranked_df.columns = ["datetime", "instrument", "score"]

    ranked_df = ranked_df.sort_values("score", ascending=ascending)
    ranked_df["rank"] = range(1, len(ranked_df) + 1)

    logger.info("Ranking complete | top instrument=%s", ranked_df.iloc[0].get("instrument", "?"))
    return ranked_df.reset_index(drop=True)


if __name__ == "__main__":
    # Smoke test — requires qlib data
    factors = load_alpha_factors(
        instruments=["SH600519", "SH600036"],
        start_time="2023-01-01",
        end_time="2023-06-30",
        dataset="Alpha158",
    )
    print(f"Factor shape: {factors.shape}")
    ranked = rank_universe(factors)
    print(ranked.head(5))
