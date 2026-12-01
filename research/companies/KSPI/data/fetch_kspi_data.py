#!/usr/bin/env python3
"""Fetch SEC EDGAR filings and live yfinance market/peer data for JSC Kaspi.kz (NASDAQ: KSPI, CIK 0001985487)."""
import json
import time
import urllib.request
from pathlib import Path
import yfinance as yf
import pandas as pd

OUT_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/KSPI/data")
OUT_DIR.mkdir(parents=True, exist_ok=True)
HEADERS = {"User-Agent": "EquityResearchHarness research@example.com"}
CIK = "0001985487"
CIK_INT = str(int(CIK))

def fetch_url(url: str) -> bytes:
    req = urllib.request.Request(url, headers=HEADERS)
    with urllib.request.urlopen(req, timeout=30) as r:
        return r.read()

print("=== 1. SEC EDGAR Submissions & CompanyFacts ===")
sub_raw = fetch_url(f"https://data.sec.gov/submissions/CIK{CIK}.json")
sub = json.loads(sub_raw.decode("utf-8"))
(OUT_DIR / "sec_submissions.json").write_text(json.dumps(sub, indent=2))
print("Company:", sub.get("name"), "| SIC:", sub.get("sic"), sub.get("sicDescription"), "| FYE:", sub.get("fiscalYearEnd"))

recent = sub["filings"]["recent"]
filings_list = []
for i in range(len(recent["form"])):
    f = recent["form"][i]
    if f in ("20-F", "20-F/A", "6-K", "F-1", "F-1/A"):
        entry = {
            "filingDate": recent["filingDate"][i],
            "reportDate": recent["reportDate"][i],
            "form": f,
            "accessionNumber": recent["accessionNumber"][i],
            "primaryDocument": recent["primaryDocument"][i],
            "primaryDocDescription": recent["primaryDocDescription"][i],
        }
        filings_list.append(entry)
print(f"Found {len(filings_list)} key filings. Top 30:")
for e in filings_list[:30]:
    print(f"  {e['filingDate']} | {e['form']:6s} | {e['accessionNumber']} | {e['primaryDocument']} | {e['primaryDocDescription']}")

time.sleep(0.2)
try:
    cf_raw = fetch_url(f"https://data.sec.gov/api/xbrl/companyfacts/CIK{CIK}.json")
    cf = json.loads(cf_raw.decode("utf-8"))
    (OUT_DIR / "sec_companyfacts.json").write_text(json.dumps(cf, indent=2))
    print("CompanyFacts taxonomies:", {k: len(v) for k, v in cf.get("facts", {}).items()})
except Exception as ex:
    print("CompanyFacts error:", ex)

print("\n=== 2. Live Market Data via yfinance (Anchor <= 2026-11-27) ===")
tickers = [
    "KSPI", "^GSPC", "^TNX", "KZT=X", "USDKZT=X", "TRY=X", "USDTRY=X",
    "MELI", "NU", "STNE", "PAGS", "GRAB", "SE", "DLO", "TBCG.L", "BGEO.L", "LION.L", "HEPS"
]
snap = {}
for t in tickers:
    try:
        tk = yf.Ticker(t)
        hist = tk.history(period="3y", end="2026-11-28", auto_adjust=False)
        info = tk.info or {}
        if not hist.empty:
            last_row = hist.iloc[-1]
            last_date = str(hist.index[-1].date())
            close = float(last_row["Close"])
            # Save CSV for key tickers
            if t in ("KSPI", "^GSPC", "^TNX", "KZT=X", "USDKZT=X", "TRY=X", "MELI", "NU"):
                safe = t.replace("^", "").replace("=", "_").replace(".", "_")
                hist.to_csv(OUT_DIR / f"hist_{safe}.csv")
        else:
            last_date, close = None, None
        snap[t] = {
            "last_date": last_date,
            "close": close,
            "currency": info.get("currency"),
            "financialCurrency": info.get("financialCurrency"),
            "marketCap": info.get("marketCap"),
            "enterpriseValue": info.get("enterpriseValue"),
            "sharesOutstanding": info.get("sharesOutstanding"),
            "impliedSharesOutstanding": info.get("impliedSharesOutstanding"),
            "trailingPE": info.get("trailingPE"),
            "forwardPE": info.get("forwardPE"),
            "priceToBook": info.get("priceToBook"),
            "trailingEps": info.get("trailingEps"),
            "forwardEps": info.get("forwardEps"),
            "dividendYield": info.get("dividendYield"),
            "dividendRate": info.get("dividendRate"),
            "beta": info.get("beta"),
            "fiftyTwoWeekLow": info.get("fiftyTwoWeekLow"),
            "fiftyTwoWeekHigh": info.get("fiftyTwoWeekHigh"),
            "returnOnEquity": info.get("returnOnEquity"),
            "revenueGrowth": info.get("revenueGrowth"),
            "totalRevenue": info.get("totalRevenue"),
            "netIncomeToCommon": info.get("netIncomeToCommon"),
            "ebitda": info.get("ebitda"),
            "totalDebt": info.get("totalDebt"),
            "totalCash": info.get("totalCash"),
            "bookValue": info.get("bookValue"),
            "shortName": info.get("shortName"),
        }
        print(f"  {t:8s} | date={last_date} | close={close} | ccy={info.get('currency')} | finCcy={info.get('financialCurrency')} | mcap={info.get('marketCap')} | fwdPE={info.get('forwardPE')} | PB={info.get('priceToBook')}")
    except Exception as ex:
        print(f"  {t:8s} | ERROR: {ex}")
        snap[t] = {"error": str(ex)}

(OUT_DIR / "market_snapshot.json").write_text(json.dumps(snap, indent=2))
print("Saved market_snapshot.json")
