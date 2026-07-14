import os
from edgar import set_identity, Company

os.environ["SEC_API_IDENTITY"] = "Murtaza admin@example.com"
set_identity("Murtaza admin@example.com")

def test_fetch():
    company = Company("AAPL")
    filings = company.get_filings(form="10-K")
    latest_10k = filings[0].obj()
    print("Fetched:", latest_10k.form, "for", company.name, "filed on", latest_10k.filing_date)
    
    print("\nExtracting Item 1A (Risk Factors):")
    risk_factors = latest_10k["Item 1A"]
    if risk_factors:
        print("Success! Excerpt:", risk_factors[:200])
    else:
        print("Item 1A not found")

if __name__ == "__main__":
    test_fetch()
