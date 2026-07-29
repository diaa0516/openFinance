"""
alpha_research/
---------------
Replaces / extends the custom factor pipeline with qlib's Alpha158 and
Alpha360 datasets.  40+ SOTA alpha factors available out of the box;
proprietary microstructure signals can be bolted on via CustomFactorMixin.

Public API:
    from alpha_research.factor_pipeline import load_alpha_factors, rank_universe
"""
from alpha_research.factor_pipeline import load_alpha_factors, rank_universe

__all__ = ["load_alpha_factors", "rank_universe"]
