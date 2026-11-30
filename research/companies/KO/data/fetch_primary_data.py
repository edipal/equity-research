#!/usr/bin/env python3
import json
import os
import urllib.request
from pathlib import Path
import yfinance as yf

OUT_DIR = Path("research/companies/KO/data")
OUT_DIR.mkdir(parents=True, exist_ok=True)
HEADERS = {"User-Agent": "EquityResearchHarness research@example.com"}

def fetch_url(url, out_path):
    req = urllib.request.Request(url, headers=HEADERS)
    with urllib.request.urlopen(req, timeout=45) as resp:
        data = resp.read()
    out_path.write_bytes(data)
    print(f"Saved {out_path.name}: {len(data):,} bytes")
    return data

# 1. SEC EDGAR submissions and companyfacts
sub_bytes = fetch_url("https://data.sec.gov/submissions/CIK0000021344.json", OUT_DIR / "submissions.json")
fetch_url("https://data.sec.gov/api/xbrl/companyfacts/CIK0000021344.json", OUT_DIR / "companyfacts.json")

sub = json.loads(sub_bytes)
recent = sub["filings"]["recent"]
print("\nRecent Key Filings:")
targets = {}
for i, form in enumerate(recent["form"]):
    fdate = recent["filingDate"][i]
    rdate = recent["reportDate"][i]
    acc = recent["accessionNumber"][i]
    doc = recent["primaryDocument"][i]
    if form in ("10-K", "10-Q", "DEF 14A", "8-K") and fdate >= "2024-01-01":
        if form != "8-K" or len(targets) < 30:
            print(f"  {form:8s} | filed {fdate} | report {rdate} | {acc} | {doc}")
        if form == "10-K" and "10K_2025" not in targets and fdate.startswith("2026"):
            targets["10K_2025"] = (acc, doc, fdate)
        elif form == "10-K" and "10K_2024" not in targets and fdate.startswith("2025"):
            targets["10K_2024"] = (acc, doc, fdate)
        elif form == "10-Q" and "10Q_Q3_2026" not in targets and fdate >= "2026-10-01":
            targets["10Q_Q3_2026"] = (acc, doc, fdate)
        elif form == "10-Q" and "10Q_Q2_2026" not in targets and "2026-07-01" <= fdate < "2026-10-01":
            targets["10Q_Q2_2026"] = (acc, doc, fdate)
        elif form == "10-Q" and "10Q_Q1_2026" not in targets and "2026-04-01" <= fdate < "2026-07-01":
            targets["10Q_Q1_2026"] = (acc, doc, fdate)
        elif form == "DEF 14A" and "DEF14A_2026" not in targets and fdate.startswith("2026"):
            targets["DEF14A_2026"] = (acc, doc, fdate)

print("\nDownloading primary filings:", targets)
for key, (acc, doc, fdate) in targets.items():
    acc_nodash = acc.replace("-", "")
    url = f"https://www.sec.gov/Archives/edgar/data/21344/{acc_nodash}/{doc}"
    try:
        fetch_url(url, OUT_DIR / f"{key}.htm")
    except Exception as e:
        print(f"Error downloading {key}: {e}")

# Also download Q3 2026 earnings release exhibit
try:
    fetch_url(
        "https://www.sec.gov/Archives/edgar/data/21344/000162828026067403/a2026q3earningsreleaseex-9.htm",
        OUT_DIR / "Q3_2026_Earnings_Release.htm",
    )
except Exception as e:
    print(f"Error downloading Q3 2026 ER: {e}")

# 2. yfinance snapshot for KO and peers + 10Y Treasury & S&P 500
tickers = ["KO", "PEP", "KDP", "MNST", "CELH", "CCEP", "KOF", "MDLZ", "NSRGY", "DANOY", "^GSPC", "^TNX"]
snap = {}
print("\nyfinance Snapshot:")
for t in tickers:
    try:
        tk = yf.Ticker(t)
        info = tk.info
        hist = tk.history(period="5d")
        last_close = float(hist["Close"].iloc[-1]) if not hist.empty else None
        last_date = str(hist.index[-1].date()) if not hist.empty else None
        snap[t] = {
            "last_close": last_close,
            "last_date": last_date,
            "marketCap": info.get("marketCap"),
            "enterpriseValue": info.get("enterpriseValue"),
            "sharesOutstanding": info.get("sharesOutstanding"),
            "beta": info.get("beta"),
            "trailingPE": info.get("trailingPE"),
            "forwardPE": info.get("forwardPE"),
            "enterpriseToRevenue": info.get("enterpriseToRevenue"),
            "enterpriseToEbitda": info.get("enterpriseToEbitda"),
            "totalRevenue": info.get("totalRevenue"),
            "ebitda": info.get("ebitda"),
            "grossMargins": info.get("grossMargins"),
            "operatingMargins": info.get("operatingMargins"),
            "ebitdaMargins": info.get("ebitdaMargins"),
            "revenueGrowth": info.get("revenueGrowth"),
            "dividendYield": info.get("dividendYield"),
            "dividendRate": info.get("dividendRate"),
            "fiftyTwoWeekHigh": info.get("fiftyTwoWeekHigh"),
            "fiftyTwoWeekLow": info.get("fiftyTwoWeekLow"),
            "totalDebt": info.get("totalDebt"),
            "totalCash": info.get("totalCash"),
            "forwardEps": info.get("forwardEps"),
            "trailingEps": info.get("trailingEps"),
            "currency": info.get("currency"),
            "shortName": info.get("shortName"),
            "targetMeanPrice": info.get("targetMeanPrice"),
            "targetHighPrice": info.get("targetHighPrice"),
            "targetLowPrice": info.get("targetLowPrice"),
            "recommendationKey": info.get("recommendationKey"),
            "numberOfAnalystOpinions": info.get("numberOfAnalystOpinions"),
        }
        mcap_b = (info.get("marketCap") or 0) / 1e9
        ev_b = (info.get("enterpriseValue") or 0) / 1e9
        print(f"  {t:6s} | {last_date} | px={last_close} | mcap=${mcap_b:.1f}B | ev=${ev_b:.1f}B | fPE={info.get('forwardPE')} | EV/EBITDA={info.get('enterpriseToEbitda')} | beta={info.get('beta')}")
    except Exception as e:
        print(f"  {t:6s} | ERROR: {e}")

(OUT_DIR / "yfinance_snapshot.json").write_text(json.dumps(snap, indent=2))

# Download 5Y daily history for KO, PEP, ^GSPC for charts and beta check
for t, fname in [("KO", "ko_history_5y.csv"), ("PEP", "pep_history_5y.csv"), ("^GSPC", "sp500_history_5y.csv")]:
    df = yf.Ticker(t).history(period="5y", auto_adjust=False)
    df.to_csv(OUT_DIR / fname)
    print(f"Saved {fname}: {len(df)} rows ({df.index.min().date()} to {df.index.max().date()})")
