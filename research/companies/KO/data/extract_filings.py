#!/usr/bin/env python3
"""Extract detailed tables and footnotes from KO 10-K (2025), 10-Q (Q3 2026), Q3 2026 ER, DEF 14A, and complete yfinance KO snapshot."""
import json
import re
import urllib.request
from pathlib import Path
from bs4 import BeautifulSoup
import pandas as pd
import numpy as np
import yfinance as yf

DATA = Path("research/companies/KO/data")
HEADERS = {"User-Agent": "EquityResearchHarness research@example.com"}

# 1. Fetch KO + extra peers in yfinance and compute 5Y monthly beta
snap_path = DATA / "yfinance_snapshot.json"
snap = json.loads(snap_path.read_text()) if snap_path.exists() else {}
for t in ["KO", "COKE", "FIZZ", "PG"]:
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
            "averageVolume": info.get("averageVolume"),
        }
        print(f"YF {t}: close={last_close} ({last_date}), mcap={info.get('marketCap')}, beta={info.get('beta')}, fPE={info.get('forwardPE')}, EV/EBITDA={info.get('enterpriseToEbitda')}, divRate={info.get('dividendRate')}, targetMean={info.get('targetMeanPrice')}")
    except Exception as e:
        print(f"YF {t} ERROR: {e}")

snap_path.write_text(json.dumps(snap, indent=2))

# Compute empirical 5Y monthly beta from saved CSVs
ko_df = pd.read_csv(DATA / "ko_history_5y.csv", index_col=0)
sp_df = pd.read_csv(DATA / "sp500_history_5y.csv", index_col=0)
ko_df.index = pd.to_datetime(ko_df.index, utc=True)
sp_df.index = pd.to_datetime(sp_df.index, utc=True)
ko_m = ko_df["Close"].resample("ME").last().pct_change().dropna()
sp_m = sp_df["Close"].resample("ME").last().pct_change().dropna()
aligned = pd.concat([ko_m, sp_m], axis=1, keys=["KO", "SP500"]).dropna()
beta_5y = aligned["KO"].cov(aligned["SP500"]) / aligned["SP500"].var()
print(f"Empirical 5Y monthly beta (n={len(aligned)} months): {beta_5y:.4f} | Blume adjusted: {0.667*beta_5y + 0.333:.4f}")
print(f"KO 52W range from CSV: low={ko_df.tail(252)['Low'].min():.2f}, high={ko_df.tail(252)['High'].max():.2f}, last={ko_df['Close'].iloc[-1]:.2f}")

# Download CFO 8-K (Nov 23, 2026) and check if any Nov 27/28 8-K exists
url_8k = "https://www.sec.gov/Archives/edgar/data/21344/000155278126000567/e26458_ko-8k.htm"
try:
    req = urllib.request.Request(url_8k, headers=HEADERS)
    (DATA / "8K_CFO_2026_11_23.htm").write_bytes(urllib.request.urlopen(req, timeout=30).read())
    print("Downloaded 8K_CFO_2026_11_23.htm")
except Exception as e:
    print("8-K download error:", e)

# 2. Extract full Income Statement, Balance Sheet, Cash Flow, Segment & Footnote excerpts from 10-K 2025 & 10-Q Q3 2026
def html_to_clean_text(path):
    soup = BeautifulSoup(path.read_bytes(), "lxml")
    for tag in soup(["script", "style"]):
        tag.decompose()
    text = soup.get_text("\n")
    lines = [re.sub(r"\s+", " ", ln).strip() for ln in text.splitlines()]
    lines = [ln for ln in lines if ln]
    return "\n".join(lines)

for fname in ["10K_2025.htm", "10Q_Q3_2026.htm", "Q3_2026_Earnings_Release.htm", "DEF14A_2026.htm", "8K_CFO_2026_11_23.htm"]:
    p = DATA / fname
    if p.exists():
        txt = html_to_clean_text(p)
        (DATA / fname.replace(".htm", ".txt")).write_text(txt)
        print(f"Converted {fname} -> .txt ({len(txt):,} chars)")
