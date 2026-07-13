import yfinance as yf

def main():
    ticker = "AAPL"
    print(f"Fetching live stock data for {ticker}...")
    stock = yf.Ticker(ticker)
    hist = stock.history(period="1mo")
    print(f"\nRecent Price Data for {ticker}:")
    print(hist[['Open', 'High', 'Low', 'Close']].tail())

if __name__ == "__main__":
    main()
