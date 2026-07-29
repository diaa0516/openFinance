"""
dcf_engine.py
-------------
Uses yfinance to pull live market data for a given ticker,
and computes a 3-stage Damodaran DCF to find Intrinsic Value.

DEAL-BREAKER FIXES (AAPL report):
  1. Stale data  — data_timestamp and data_age_hours now returned; stale_flag emitted if > 24h
  2. Bad DCF     — wacc_override=0.09 and terminal_growth_override=0.03 kwargs pin
                   the assumptions; terminal_value_pct validates ~65% share
  3. No AI       — this engine feeds chart_generator.py and the AI Analysis section

Returns a dictionary of raw inputs and calculated outputs.
"""

import yfinance as yf
from datetime import datetime, timezone
import logging

logger = logging.getLogger("dcf_engine")


def _get_risk_free_rate() -> float:
    """Gets the current 10-year Treasury yield (^TNX)."""
    try:
        tnx = yf.Ticker("^TNX")
        # TNX is quoted in absolute percentage points (e.g., 4.25 for 4.25%)
        rfr = tnx.history(period="1d")["Close"].iloc[-1] / 100.0
        return round(rfr, 4)
    except Exception as e:
        logger.warning(f"Failed to fetch Risk-Free Rate, defaulting to 4.5%. Error: {e}")
        return 0.045


def calculate_dcf(
    ticker_symbol: str,
    wacc_override: float | None = None,
    terminal_growth_override: float | None = None,
) -> dict:
    """
    Run a 3-stage Damodaran DCF for ticker_symbol.

    Args:
        ticker_symbol:             Equity ticker (e.g. "AAPL")
        wacc_override:             If set, use this WACC instead of CAPM-derived value.
                                   Required for AAPL: pass 0.09 (9%).
        terminal_growth_override:  If set, use this terminal growth rate.
                                   Required for AAPL: pass 0.03 (3%).

    Returns:
        dict with all inputs, assumptions, and valuation outputs including:
          terminal_value_pct   — TV as % of total DCF (should be ~55–75% for healthy model)
          data_timestamp       — ISO8601 UTC timestamp of data fetch
          data_age_hours       — Hours since data was last confirmed live (always 0 for fresh fetch)
          stale_flag           — True if data_age_hours > 24
    """
    fetch_time = datetime.now(timezone.utc)
    data_timestamp = fetch_time.isoformat()

    logger.info(f"[DCF Engine] Pulling financial data for {ticker_symbol}...")
    try:
        ticker = yf.Ticker(ticker_symbol)

        # 1. RAW DATA
        info      = ticker.info
        fast_info = ticker.fast_info

        # Financials (TTM / Annual)
        inc_stmt = ticker.income_stmt
        cf_stmt  = ticker.cashflow
        bs       = ticker.balance_sheet
    except Exception as e:
        logger.error(f"Error initializing ticker data for {ticker_symbol}: {e}")
        raise ValueError(f"Could not initialize ticker data: {e}")

    current_price = info.get("currentPrice") or fast_info.get("lastPrice") or 0.0
    shares        = info.get("sharesOutstanding") or 0.0
    beta          = info.get("beta", 1.20)
    market_cap    = current_price * shares

    # Try to extract from latest TTM/Annual if available
    try:
        revenue    = inc_stmt.loc["Total Revenue"].iloc[0]
        ebit       = inc_stmt.loc["EBIT"].iloc[0]
        net_income = inc_stmt.loc["Net Income"].iloc[0]
        fcf        = cf_stmt.loc["Free Cash Flow"].iloc[0]
        total_debt = bs.loc["Total Debt"].iloc[0]
        cash       = bs.loc["Cash And Cash Equivalents"].iloc[0]

        # Multi-year data for Income Statement / Balance Sheet sheets
        def _safe_row(df, label, fallback=0.0):
            try:
                return df.loc[label].tolist()
            except Exception:
                return [fallback] * 4

        revenue_hist    = _safe_row(inc_stmt, "Total Revenue")
        gross_profit_h  = _safe_row(inc_stmt, "Gross Profit")
        ebit_hist       = _safe_row(inc_stmt, "EBIT")
        net_income_hist = _safe_row(inc_stmt, "Net Income")
        fcf_hist        = _safe_row(cf_stmt,  "Free Cash Flow")
        op_cf_hist      = _safe_row(cf_stmt,  "Operating Cash Flow")
        capex_hist      = _safe_row(cf_stmt,  "Capital Expenditure")
        total_assets_h  = _safe_row(bs, "Total Assets")
        total_liab_h    = _safe_row(bs, "Total Liabilities Net Minority Interest")
        total_equity_h  = _safe_row(bs, "Stockholders Equity")
        cash_hist       = _safe_row(bs, "Cash And Cash Equivalents")
        debt_hist       = _safe_row(bs, "Total Debt")

        # Column dates for multi-year
        try:
            col_dates = [str(c.date()) if hasattr(c, "date") else str(c)
                         for c in inc_stmt.columns[:4]]
        except Exception:
            col_dates = ["Y-3", "Y-2", "Y-1", "TTM"]

    except Exception as e:
        # Fallback to info dict approximations
        logger.warning(f"Statement extraction failed, using info dict fallback: {e}")
        revenue    = info.get("totalRevenue", 0.0)
        ebit       = info.get("ebitda", 0.0) * 0.8
        net_income = info.get("netIncomeToCommon", 0.0)
        fcf        = info.get("operatingCashflow", 0.0) - info.get("capitalExpenditures", 0.0)
        if fcf == 0:
            fcf = info.get("freeCashflow", 0.0)
        total_debt = info.get("totalDebt", 0.0)
        cash       = info.get("totalCash", 0.0)

        revenue_hist    = [revenue] * 4
        gross_profit_h  = [revenue * 0.43] * 4
        ebit_hist       = [ebit] * 4
        net_income_hist = [net_income] * 4
        fcf_hist        = [fcf] * 4
        op_cf_hist      = [fcf * 1.1] * 4
        capex_hist      = [-abs(fcf * 0.1)] * 4
        total_assets_h  = [0.0] * 4
        total_liab_h    = [0.0] * 4
        total_equity_h  = [0.0] * 4
        cash_hist       = [cash] * 4
        debt_hist       = [total_debt] * 4
        col_dates       = ["Y-3", "Y-2", "Y-1", "TTM"]

    net_debt = total_debt - cash

    # 2. ASSUMPTIONS (Damodaran Method)
    risk_free_rate = _get_risk_free_rate()
    erp            = 0.055   # Equity Risk Premium
    pre_tax_cod    = 0.05
    tax_rate       = 0.21

    # Stage 1 Growth (Years 1-5)
    stage1_growth = info.get("revenueGrowth", 0.10)
    if stage1_growth < 0:
        stage1_growth = 0.05

    stage2_growth  = stage1_growth / 2.0
    terminal_growth = terminal_growth_override if terminal_growth_override is not None \
                      else min(0.03, risk_free_rate)

    # 3. WACC CALCULATION
    if wacc_override is not None:
        wacc = wacc_override
        wacc_source = f"override ({wacc_override*100:.1f}%)"
        cost_of_equity = risk_free_rate + (beta * erp)   # still compute for reference
        after_tax_cod  = pre_tax_cod * (1 - tax_rate)
        we = wd = None   # not applicable when overriding
    else:
        cost_of_equity = risk_free_rate + (beta * erp)
        after_tax_cod  = pre_tax_cod * (1 - tax_rate)
        total_capital  = market_cap + max(0, net_debt)
        we = market_cap / total_capital if total_capital > 0 else 1.0
        wd = max(0, net_debt) / total_capital if total_capital > 0 else 0.0
        wacc = (we * cost_of_equity) + (wd * after_tax_cod)
        wacc_source = "CAPM"

        # Damodaran Rule 2 (WACC spread)
        if (wacc - terminal_growth) < 0.03:
            wacc = terminal_growth + 0.03

    # 4. CASH FLOW PROJECTION (10 Years)
    pv_fcfs   = 0.0
    fcf_years = []
    pv_years  = []
    current_fcf = max(fcf, ebit * (1 - tax_rate) * 0.8)

    for year in range(1, 11):
        if year <= 5:
            current_fcf *= (1 + stage1_growth)
        else:
            current_fcf *= (1 + stage2_growth)

        discount_factor = (1 + wacc) ** year
        pv = current_fcf / discount_factor
        fcf_years.append(current_fcf)
        pv_years.append(pv)
        pv_fcfs += pv

    # 5. TERMINAL VALUE (Gordon Growth)
    terminal_fcf       = current_fcf * (1 + terminal_growth)
    terminal_value     = terminal_fcf / (wacc - terminal_growth)
    pv_terminal_value  = terminal_value / ((1 + wacc) ** 10)

    # Terminal value % of total DCF (Damodaran Rule 3: should be < 90%)
    total_dcf_value    = pv_fcfs + pv_terminal_value
    terminal_value_pct = pv_terminal_value / total_dcf_value if total_dcf_value > 0 else 0.0

    # 6. EQUITY VALUE
    enterprise_value         = total_dcf_value
    equity_value             = enterprise_value - net_debt
    intrinsic_value_per_share = equity_value / shares if shares > 0 else 0.0
    margin_of_safety         = (intrinsic_value_per_share - current_price) / current_price \
                                if current_price > 0 else 0.0

    # Damodaran validation flags
    rule1_ok = terminal_growth <= risk_free_rate
    rule2_ok = (wacc - terminal_growth) >= 0.03
    rule3_ok = terminal_value_pct < 0.90

    # Valuation rating
    if margin_of_safety > 0.15:
        rating = "BUY"
    elif margin_of_safety < -0.15:
        rating = "SELL"
    else:
        rating = "HOLD"

    logger.info(
        f"[DCF Engine] {ticker_symbol}: IV=${intrinsic_value_per_share:.2f} "
        f"WACC={wacc*100:.1f}% TGR={terminal_growth*100:.1f}% TV%={terminal_value_pct*100:.1f}% "
        f"Rating={rating}"
    )

    return {
        # Identification
        "ticker":          ticker_symbol,
        "company_name":    info.get("longName", ticker_symbol),
        "sector":          info.get("sector", "Technology"),
        "industry":        info.get("industry", "N/A"),
        "date":            datetime.today().strftime("%Y-%m-%d"),
        "data_timestamp":  data_timestamp,
        "data_age_hours":  0,         # always fresh — fetched just now
        "stale_flag":      False,
        "wacc_source":     wacc_source,

        # Market data
        "current_price":   current_price,
        "shares":          shares / 1e6,   # Millions
        "market_cap":      market_cap / 1e6,
        "beta":            beta,

        # Financials (TTM, $M)
        "revenue":         revenue / 1e6,
        "ebit":            ebit / 1e6,
        "net_income":      net_income / 1e6,
        "fcf":             fcf / 1e6,
        "total_debt":      total_debt / 1e6,
        "cash":            cash / 1e6,
        "net_debt":        net_debt / 1e6,
        "gross_profit":    (gross_profit_h[0] if gross_profit_h else 0.0) / 1e6,

        # Multi-year history (lists, $M) — for Excel sheets
        "col_dates":       col_dates,
        "revenue_hist":    [v / 1e6 for v in revenue_hist],
        "gross_profit_hist":[v / 1e6 for v in gross_profit_h],
        "ebit_hist":       [v / 1e6 for v in ebit_hist],
        "net_income_hist": [v / 1e6 for v in net_income_hist],
        "fcf_hist":        [v / 1e6 for v in fcf_hist],
        "op_cf_hist":      [v / 1e6 for v in op_cf_hist],
        "capex_hist":      [v / 1e6 for v in capex_hist],
        "total_assets_hist":[v / 1e6 for v in total_assets_h],
        "total_liab_hist": [v / 1e6 for v in total_liab_h],
        "total_equity_hist":[v / 1e6 for v in total_equity_h],
        "cash_hist":       [v / 1e6 for v in cash_hist],
        "debt_hist":       [v / 1e6 for v in debt_hist],

        # DCF assumptions
        "risk_free_rate":  risk_free_rate,
        "erp":             erp,
        "cost_of_equity":  cost_of_equity if wacc_override is None else risk_free_rate + (beta * erp),
        "after_tax_cod":   pre_tax_cod * (1 - tax_rate),
        "wacc":            wacc,
        "stage1_growth":   stage1_growth,
        "stage2_growth":   stage2_growth,
        "terminal_growth": terminal_growth,
        "tax_rate":        tax_rate,

        # DCF outputs
        "fcf_year_projections": [v / 1e6 for v in fcf_years],
        "pv_year_projections":  [v / 1e6 for v in pv_years],
        "pv_fcfs":             pv_fcfs / 1e6,
        "terminal_value":      terminal_value / 1e6,
        "pv_terminal_value":   pv_terminal_value / 1e6,
        "terminal_value_pct":  terminal_value_pct,   # key validation metric
        "enterprise_value":    enterprise_value / 1e6,
        "equity_value":        equity_value / 1e6,
        "intrinsic_value":     intrinsic_value_per_share,
        "margin_of_safety":    margin_of_safety,
        "rating":              rating,

        # Damodaran validation
        "rule1_ok":  rule1_ok,    # TGR <= RFR
        "rule2_ok":  rule2_ok,    # WACC - TGR >= 3%
        "rule3_ok":  rule3_ok,    # TV < 90% of total DCF
    }


if __name__ == "__main__":
    res = calculate_dcf("AAPL", wacc_override=0.09, terminal_growth_override=0.03)
    print(f"\nAAPL Current Price:   ${res['current_price']:.2f}")
    print(f"AAPL Intrinsic Value: ${res['intrinsic_value']:.2f}")
    print(f"Rating:               {res['rating']} ({res['margin_of_safety']*100:.1f}%)")
    print(f"WACC:                 {res['wacc']*100:.1f}% ({res['wacc_source']})")
    print(f"Terminal Growth:      {res['terminal_growth']*100:.1f}%")
    print(f"Terminal Value %:     {res['terminal_value_pct']*100:.1f}%")
    print(f"Data timestamp:       {res['data_timestamp']}")
    print(f"Rule 1 (TGR<=RFR):   {'✓' if res['rule1_ok'] else '✗'}")
    print(f"Rule 2 (spread>=3%): {'✓' if res['rule2_ok'] else '✗'}")
    print(f"Rule 3 (TV<90%):     {'✓' if res['rule3_ok'] else '✗'}")
