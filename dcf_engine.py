"""
dcf_engine.py
-------------
Uses yfinance to pull live market data for a given ticker,
and computes a 3-stage Damodaran DCF to find Intrinsic Value.
Returns a dictionary of raw inputs and calculated outputs.
"""

import yfinance as yf
from datetime import datetime

def _get_risk_free_rate() -> float:
    """Gets the current 10-year Treasury yield (^TNX)."""
    try:
        tnx = yf.Ticker("^TNX")
        # TNX is quoted in absolute percentage points (e.g., 4.25 for 4.25%)
        rfr = tnx.history(period="1d")["Close"].iloc[-1] / 100.0
        return round(rfr, 4)
    except Exception as e:
        print(f"[Warning] Failed to fetch Risk-Free Rate, defaulting to 4.5%. Error: {e}")
        return 0.045

def calculate_dcf(ticker_symbol: str) -> dict:
    print(f"[DCF Engine] Pulling financial data for {ticker_symbol}...")
    ticker = yf.Ticker(ticker_symbol)
    
    # 1. RAW DATA
    info = ticker.info
    fast_info = ticker.fast_info
    
    # Financials (TTM)
    inc_stmt = ticker.income_stmt
    cf_stmt = ticker.cashflow
    bs = ticker.balance_sheet
    
    current_price = info.get("currentPrice") or fast_info.get("lastPrice") or 0.0
    shares = info.get("sharesOutstanding") or 0.0
    beta = info.get("beta", 1.20)
    market_cap = current_price * shares
    
    # Try to extract from latest TTM/Annual if available
    try:
        revenue = inc_stmt.loc["Total Revenue"].iloc[0]
        ebit = inc_stmt.loc["EBIT"].iloc[0]
        net_income = inc_stmt.loc["Net Income"].iloc[0]
        fcf = cf_stmt.loc["Free Cash Flow"].iloc[0]
        total_debt = bs.loc["Total Debt"].iloc[0]
        cash = bs.loc["Cash And Cash Equivalents"].iloc[0]
    except Exception as e:
        # Fallback to info dict approximations
        revenue = info.get("totalRevenue", 0.0)
        ebit = info.get("ebitda", 0.0) * 0.8  # Rough approx if EBIT is missing
        net_income = info.get("netIncomeToCommon", 0.0)
        fcf = info.get("operatingCashflow", 0.0) - info.get("capitalExpenditures", 0.0)
        if fcf == 0:
            fcf = info.get("freeCashflow", 0.0)
        total_debt = info.get("totalDebt", 0.0)
        cash = info.get("totalCash", 0.0)
        
    net_debt = total_debt - cash

    # 2. ASSUMPTIONS (Damodaran Method)
    risk_free_rate = _get_risk_free_rate()
    erp = 0.055  # Equity Risk Premium
    pre_tax_cost_of_debt = 0.05
    tax_rate = 0.21
    
    # Stage 1 Growth (Years 1-5): fallback to 10% if EPS estimates are missing
    stage1_growth = info.get("revenueGrowth", 0.10)
    if stage1_growth < 0:
        stage1_growth = 0.05  # Don't penalize too hard in year 1
        
    stage2_growth = stage1_growth / 2.0  # Linear fade
    terminal_growth = min(0.03, risk_free_rate) # Damodaran Rule 1
    
    # 3. WACC CALCULATION
    cost_of_equity = risk_free_rate + (beta * erp)
    after_tax_cod = pre_tax_cost_of_debt * (1 - tax_rate)
    
    total_capital = market_cap + max(0, net_debt)
    we = market_cap / total_capital if total_capital > 0 else 1.0
    wd = max(0, net_debt) / total_capital if total_capital > 0 else 0.0
    
    wacc = (we * cost_of_equity) + (wd * after_tax_cod)
    
    # Check Damodaran Rule 2 (WACC spread)
    if (wacc - terminal_growth) < 0.03:
        wacc = terminal_growth + 0.03

    # 4. CASH FLOW PROJECTION (10 Years)
    pv_fcfs = 0.0
    current_fcf = max(fcf, ebit * (1 - tax_rate) * 0.8) # Base FCF
    
    for year in range(1, 11):
        if year <= 5:
            current_fcf *= (1 + stage1_growth)
        else:
            current_fcf *= (1 + stage2_growth)
            
        discount_factor = (1 + wacc) ** year
        pv_fcfs += (current_fcf / discount_factor)
        
    # 5. TERMINAL VALUE
    terminal_fcf = current_fcf * (1 + terminal_growth)
    terminal_value = terminal_fcf / (wacc - terminal_growth)
    pv_terminal_value = terminal_value / ((1 + wacc) ** 10)
    
    # 6. EQUITY VALUE
    enterprise_value = pv_fcfs + pv_terminal_value
    equity_value = enterprise_value - net_debt
    
    intrinsic_value_per_share = equity_value / shares if shares > 0 else 0.0
    margin_of_safety = (intrinsic_value_per_share - current_price) / current_price if current_price > 0 else 0.0

    # Valuation rating
    if margin_of_safety > 0.15:
        rating = "BUY"
    elif margin_of_safety < -0.15:
        rating = "SELL"
    else:
        rating = "HOLD"

    print(f"[DCF Engine] Calculated Intrinsic Value for {ticker_symbol}: ${intrinsic_value_per_share:.2f}")

    # Return structured dict
    return {
        "ticker": ticker_symbol,
        "company_name": info.get("longName", ticker_symbol),
        "current_price": current_price,
        "shares": shares / 1e6,  # Convert to Millions
        "market_cap": market_cap / 1e6,
        "revenue": revenue / 1e6,
        "ebit": ebit / 1e6,
        "net_income": net_income / 1e6,
        "fcf": fcf / 1e6,
        "total_debt": total_debt / 1e6,
        "cash": cash / 1e6,
        "net_debt": net_debt / 1e6,
        "beta": beta,
        "risk_free_rate": risk_free_rate,
        "stage1_growth": stage1_growth,
        "stage2_growth": stage2_growth,
        "terminal_growth": terminal_growth,
        "wacc": wacc,
        "pv_fcfs": pv_fcfs / 1e6,
        "pv_terminal_value": pv_terminal_value / 1e6,
        "enterprise_value": enterprise_value / 1e6,
        "equity_value": equity_value / 1e6,
        "intrinsic_value": intrinsic_value_per_share,
        "margin_of_safety": margin_of_safety,
        "rating": rating,
        "date": datetime.today().strftime("%Y-%m-%d")
    }

if __name__ == "__main__":
    res = calculate_dcf("MSFT")
    print(f"\nMSFT Current Price: ${res['current_price']:.2f}")
    print(f"MSFT Intrinsic Value: ${res['intrinsic_value']:.2f}")
    print(f"Rating: {res['rating']} ({res['margin_of_safety']*100:.1f}%)")
