#!/usr/bin/env python3
"""Fetch Citigroup (NYSE: C, CIK 0000831001) SEC EDGAR filings & live yfinance market data."""

import json
import os
import time
from datetime import datetime
from pathlib import Path

import requests
import yfinance as yf
import pandas as pd
import numpy as np

OUT_DIR = Path("research/companies/C/data")
OUT_DIR.mkdir(parents=True, exist_ok=True)
(OUT_DIR / "filings").mkdir(parents=True, exist_ok=True)

HEADERS = {"User-Agent": os.environ.get("SEC_EDGAR_USER_AGENT", "EquityResearchHarness research@example.com")}
CIK = "0000831001"


def fetch_json(url: str, dest: Path):
    print(f"Fetching {url} -> {dest}")
    r = requests.get(url, headers=HEADERS, timeout=60)
    r.raise_for_status()
    data = r.json()
    dest.write_text(json.dumps(data, indent=2))
    return data


def main():
    # 1. SEC EDGAR submissions & companyfacts
    subs = fetch_json(f"https://data.sec.gov/submissions/CIK{CIK}.json", OUT_DIR / "sec_submissions.json")
    time.sleep(0.25)
    facts = fetch_json(f"https://data.sec.gov/api/xbrl/companyfacts/CIK{CIK}.json", OUT_DIR / "sec_companyfacts.json")
    time.sleep(0.25)

    # Index recent filings
    recent = subs["filings"]["recent"]
    filings_idx = []
    for i in range(len(recent["form"])):
        form = recent["form"][i]
        fdate = recent["filingDate"][i]
        if form in ("10-K", "10-K/A", "10-Q", "8-K", "DEF 14A") and fdate >= "2023-01-01":
            acc = recent["accessionNumber"][i]
            doc = recent["primaryDocument"][i]
            desc = recent["primaryDocDescription"][i] if "primaryDocDescription" in recent else ""
            rdate = recent["reportDate"][i]
            filings_idx.append({
                "form": form,
                "filingDate": fdate,
                "reportDate": rdate,
                "accessionNumber": acc,
                "primaryDocument": doc,
                "description": desc,
                "url": f"https://www.sec.gov/Archives/edgar/data/{int(CIK)}/{acc.replace('-', '')}/{doc}"
            })
    (OUT_DIR / "recent_filings_index.json").write_text(json.dumps(filings_idx, indent=2))
    print(f"Indexed {len(filings_idx)} recent filings (since 2023-01-01).")
    for f in filings_idx[:35]:
        print(f"  {f['form']:8s} | filed {f['filingDate']} | report {f['reportDate']} | {f['primaryDocument']}")

    # 2. Live yfinance market data for C and benchmarks
    print("\nFetching yfinance market data...")
    c_tk = yf.Ticker("C")
    hist_5y = c_tk.history(period="5y", auto_adjust=False)
    hist_5y.to_csv(OUT_DIR / "c_price_history.csv")

    for sym, fname in [("^GSPC", "gspc_price_history.csv"), ("XLF", "xlf_price_history.csv"), ("KBE", "kbe_price_history.csv"), ("^TNX", "tnx_yield_history.csv")]:
        h = yf.Ticker(sym).history(period="5y", auto_adjust=False)
        h.to_csv(OUT_DIR / fname)

    info = c_tk.info
    tnx_h = yf.Ticker("^TNX").history(period="1mo")
    tnx_latest = float(tnx_h["Close"].dropna().iloc[-1]) / 100.0 if not tnx_h.empty else None
    tnx_date = str(tnx_h.dropna().index[-1].date()) if not tnx_h.empty else None

    # Compute 5Y monthly beta against ^GSPC
    c_idx = pd.to_datetime(hist_5y.index, utc=True)
    c_s = pd.Series(hist_5y["Adj Close"].values, index=c_idx)
    c_m = c_s.resample("ME").last().pct_change().dropna()
    sp_df = pd.read_csv(OUT_DIR / "gspc_price_history.csv", index_col=0)
    sp_idx = pd.to_datetime(sp_df.index, utc=True)
    sp_s = pd.Series(sp_df["Adj Close"].values, index=sp_idx)
    sp_m = sp_s.resample("ME").last().pct_change().dropna()
    joined = pd.concat([c_m.rename("C"), sp_m.rename("SP500")], axis=1).dropna()
    beta_5y_calc = float(np.cov(joined["C"], joined["SP500"])[0, 1] / np.var(joined["SP500"], ddof=1))

    # Last close on or before 2026-11-30
    last_row = hist_5y.dropna(subset=["Close"]).iloc[-1]
    last_date = str(hist_5y.dropna(subset=["Close"]).index[-1].date())
    last_close = float(last_row["Close"])

    # 52-week high/low
    last_1y = hist_5y.tail(252)
    hi_52 = float(last_1y["High"].max())
    lo_52 = float(last_1y["Low"].min())

    snapshot = {
        "ticker": "C",
        "as_of_date": last_date,
        "spot_price": round(last_close, 2),
        "yf_currentPrice": info.get("currentPrice"),
        "yf_regularMarketPrice": info.get("regularMarketPrice"),
        "yf_previousClose": info.get("previousClose"),
        "marketCap": info.get("marketCap"),
        "sharesOutstanding": info.get("sharesOutstanding"),
        "trailingEps": info.get("trailingEps"),
        "forwardEps": info.get("forwardEps"),
        "trailingPE": info.get("trailingPE"),
        "forwardPE": info.get("forwardPE"),
        "priceToBook": info.get("priceToBook"),
        "bookValue": info.get("bookValue"),
        "dividendRate": info.get("dividendRate"),
        "dividendYield": info.get("dividendYield"),
        "beta_yf": info.get("beta"),
        "beta_5y_monthly_calc": round(beta_5y_calc, 4),
        "52w_high": round(hi_52, 2),
        "52w_low": round(lo_52, 2),
        "avg_volume_3m": info.get("averageVolume"),
        "us_10y_rf": round(tnx_latest, 5) if tnx_latest else None,
        "us_10y_date": tnx_date,
        "shortName": info.get("shortName"),
        "sector": info.get("sector"),
        "industry": info.get("industry"),
        "fetched_at_utc": datetime.utcnow().isoformat() + "Z",
    }
    (OUT_DIR / "market_snapshot.json").write_text(json.dumps(snapshot, indent=2))
    print("\nMarket Snapshot:")
    print(json.dumps(snapshot, indent=2))

    # 3. Peer market data
    peers = ["C", "JPM", "BAC", "WFC", "GS", "MS", "USB", "PNC", "COF", "BK", "STT", "BCS", "HSBC"]
    peer_data = {}
    for p in peers:
        try:
            tk = yf.Ticker(p)
            pi = tk.info
            ph = tk.history(period="5d")
            px = float(ph["Close"].dropna().iloc[-1]) if not ph.empty else pi.get("currentPrice")
            pdate = str(ph.dropna().index[-1].date()) if not ph.empty else None
            peer_data[p] = {
                "name": pi.get("shortName") or pi.get("longName"),
                "price": round(px, 2) if px else None,
                "price_date": pdate,
                "marketCap": pi.get("marketCap"),
                "sharesOutstanding": pi.get("sharesOutstanding"),
                "trailingEps": pi.get("trailingEps"),
                "forwardEps": pi.get("forwardEps"),
                "trailingPE": pi.get("trailingPE"),
                "forwardPE": pi.get("forwardPE"),
                "bookValue": pi.get("bookValue"),
                "priceToBook": pi.get("priceToBook"),
                "dividendRate": pi.get("dividendRate"),
                "dividendYield": pi.get("dividendYield"),
                "returnOnEquity": pi.get("returnOnEquity"),
                "beta": pi.get("beta"),
            }
            print(f"  Peer {p:5s}: px=${peer_data[p]['price']} mcap=${(peer_data[p]['marketCap'] or 0)/1e9:.1f}B fwdPE={peer_data[p]['forwardPE']} P/B={peer_data[p]['priceToBook']}")
        except Exception as e:
            print(f"  Peer {p} error: {e}")
    (OUT_DIR / "peer_market_data.json").write_text(json.dumps(peer_data, indent=2))


if __name__ == "__main__":
    main()
