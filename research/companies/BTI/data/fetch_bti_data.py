#!/usr/bin/env python3
"""Fetch SEC EDGAR submissions/companyfacts & live yfinance market data for BTI & peers."""
import json
import os
import time
import urllib.request
from pathlib import Path
import yfinance as yf
import pandas as pd

BASE = Path("/home/antigravity/edipal/equity-research/research/companies/BTI/data")
BASE.mkdir(parents=True, exist_ok=True)

HEADERS = {"User-Agent": "EquityResearchHarness research@example.com", "Accept-Encoding": "identity"}
CIK = "0001303523"

def fetch_json(url, out_path):
    req = urllib.request.Request(url, headers=HEADERS)
    with urllib.request.urlopen(req, timeout=30) as resp:
        raw = resp.read()
    out_path.write_bytes(raw)
    return json.loads(raw)

print("=== Fetching SEC EDGAR submissions & companyfacts ===")
sub = fetch_json(f"https://data.sec.gov/submissions/CIK{CIK}.json", BASE / "sec_submissions.json")
time.sleep(0.3)
cf = fetch_json(f"https://data.sec.gov/api/xbrl/companyfacts/CIK{CIK}.json", BASE / "sec_companyfacts.json")

recent = sub["filings"]["recent"]
print(f"Entity: {sub.get('name')} | CIK: {sub.get('cik')} | FYE: {sub.get('fiscalYearEnd')} | SIC: {sub.get('sic')} {sub.get('sicDescription')}")
print("\nRecent 20-F & 6-K filings (2024-2026):")
filings_list = []
for i, form in enumerate(recent["form"]):
    fdate = recent["filingDate"][i]
    if fdate >= "2024-01-01" and form in ("20-F", "20-F/A", "6-K", "6-K/A"):
        entry = {
            "form": form,
            "filingDate": fdate,
            "reportDate": recent["reportDate"][i],
            "accessionNumber": recent["accessionNumber"][i],
            "primaryDocument": recent["primaryDocument"][i],
            "primaryDocDescription": recent["primaryDocDescription"][i],
        }
        filings_list.append(entry)
        if form.startswith("20-F") or i < 80:
            print(f"  {fdate} | {form:6s} | {entry['reportDate']:10s} | {entry['accessionNumber']} | {entry['primaryDocument']} | {entry['primaryDocDescription']}")

(BASE / "sec_recent_filings.json").write_text(json.dumps(filings_list, indent=2))

print("\n=== Fetching live yfinance market data (up to 2026-11-30) ===")
tickers = [
    "BTI", "BATS.L", "ITC.NS", "ITCHOTELS.NS",
    "GBPUSD=X", "GBPINR=X", "INR=X", "JPY=X", "EURUSD=X",
    "^TNX", "^FTSE", "^GSPC", "XLP",
    "PM", "MO", "IMB.L", "2914.T", "TPB", "KO", "PEP", "UL", "MDLZ"
]

market_summary = {}
for t in tickers:
    try:
        tk = yf.Ticker(t)
        hist = tk.history(start="2021-01-01", end="2026-12-01", auto_adjust=False)
        if not hist.empty:
            safe_name = t.replace("^", "").replace("=", "").replace(".", "_")
            hist.to_csv(BASE / f"hist_{safe_name}.csv")
            # Filter strictly <= 2026-11-27
            hist_idx = hist.index.tz_localize(None) if hist.index.tz is not None else hist.index
            hist_cut = hist[hist_idx <= pd.Timestamp("2026-11-27")]
            last_row = hist_cut.iloc[-1]
            last_date = str(hist_cut.index[-1])[:10]
            # 52W range ending 2026-11-27
            h52 = hist_cut[hist_idx[hist_idx <= pd.Timestamp("2026-11-27")] >= pd.Timestamp("2025-11-27")]
            w52_lo = float(h52["Low"].min()) if not h52.empty else None
            w52_hi = float(h52["High"].max()) if not h52.empty else None
            w52_close_lo = float(h52["Close"].min()) if not h52.empty else None
            w52_close_hi = float(h52["Close"].max()) if not h52.empty else None
        else:
            last_row = None
            last_date = None
            w52_lo = w52_hi = w52_close_lo = w52_close_hi = None
        info = {}
        try:
            raw_info = tk.info or {}
            keep_keys = [
                "longName", "shortName", "currency", "exchange", "currentPrice", "previousClose",
                "marketCap", "enterpriseValue", "sharesOutstanding", "floatShares",
                "trailingPE", "forwardPE", "enterpriseToRevenue", "enterpriseToEbitda",
                "totalRevenue", "ebitda", "totalDebt", "totalCash", "freeCashflow", "operatingCashflow",
                "grossMargins", "ebitdaMargins", "operatingMargins", "profitMargins",
                "revenueGrowth", "earningsGrowth", "dividendRate", "dividendYield", "payoutRatio",
                "beta", "fiftyTwoWeekLow", "fiftyTwoWeekHigh", "trailingEps", "forwardEps",
                "targetMeanPrice", "recommendationMean", "numberOfAnalystOpinions"
            ]
            info = {k: raw_info.get(k) for k in keep_keys if raw_info.get(k) is not None}
        except Exception as e:
            info = {"info_error": str(e)}
        market_summary[t] = {
            "last_date_le_nov27": last_date,
            "last_close": float(last_row["Close"]) if last_row is not None else None,
            "w52_intraday_low": w52_lo,
            "w52_intraday_high": w52_hi,
            "w52_close_low": w52_close_lo,
            "w52_close_high": w52_close_hi,
            "info": info,
        }
        print(f"  {t:13s} | {str(last_date):10s} | Close={market_summary[t]['last_close']} | 52W=[{w52_lo}, {w52_hi}] | Beta={info.get('beta')} | DivYld={info.get('dividendYield')}")
    except Exception as e:
        market_summary[t] = {"error": str(e)}
        print(f"  {t:13s} | ERROR: {e}")

(BASE / "market_summary.json").write_text(json.dumps(market_summary, indent=2, default=str))
print("\nSaved market_summary.json successfully.")
