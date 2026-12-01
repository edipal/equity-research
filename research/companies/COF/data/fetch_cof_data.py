#!/usr/bin/env python3
"""Fetch SEC EDGAR filings, XBRL companyfacts, and live yfinance market data for Capital One (COF)."""

import json
import os
import time
import urllib.request
from pathlib import Path
import yfinance as yf
import pandas as pd

DATA_DIR = Path("research/companies/COF/data")
FILINGS_DIR = DATA_DIR / "filings"
DATA_DIR.mkdir(parents=True, exist_ok=True)
FILINGS_DIR.mkdir(parents=True, exist_ok=True)

HEADERS = {"User-Agent": os.environ.get("SEC_EDGAR_USER_AGENT", "EquityResearchHarness research@example.com")}
CIK = "0000927628"
CIK_INT = "927628"


def fetch_url(url: str, out_path: Path | None = None) -> bytes:
    req = urllib.request.Request(url, headers=HEADERS)
    with urllib.request.urlopen(req, timeout=45) as resp:
        raw = resp.read()
    if out_path is not None:
        out_path.write_bytes(raw)
    time.sleep(0.15)
    return raw


def main():
    print("1. Fetching SEC EDGAR submissions and companyfacts for COF (CIK 0000927628)...")
    sub_bytes = fetch_url(
        f"https://data.sec.gov/submissions/CIK{CIK}.json",
        DATA_DIR / "sec_submissions.json",
    )
    subs = json.loads(sub_bytes)
    print(f"   Entity: {subs.get('name')} | SIC: {subs.get('sic')} ({subs.get('sicDescription')}) | FYE: {subs.get('fiscalYearEnd')}")

    cf_bytes = fetch_url(
        f"https://data.sec.gov/api/xbrl/companyfacts/CIK{CIK}.json",
        DATA_DIR / "sec_companyfacts.json",
    )
    print(f"   Saved sec_companyfacts.json ({len(cf_bytes):,} bytes)")

    # Index recent filings (2024-2026)
    rec = subs["filings"]["recent"]
    filings_index = []
    for i in range(len(rec["accessionNumber"])):
        form = rec["form"][i]
        fdate = rec["filingDate"][i]
        rdate = rec["reportDate"][i]
        acc = rec["accessionNumber"][i]
        doc = rec["primaryDocument"][i]
        desc = rec["primaryDocDescription"][i]
        if fdate >= "2024-01-01" and form in ("10-K", "10-Q", "8-K", "DEF 14A", "10-K/A", "10-Q/A"):
            acc_clean = acc.replace("-", "")
            url = f"https://www.sec.gov/Archives/edgar/data/{CIK_INT}/{acc_clean}/{doc}"
            filings_index.append({
                "form": form,
                "filingDate": fdate,
                "reportDate": rdate,
                "accessionNumber": acc,
                "primaryDocument": doc,
                "description": desc,
                "url": url,
                "indexUrl": f"https://www.sec.gov/Archives/edgar/data/{CIK_INT}/{acc_clean}/index.json",
            })
    (DATA_DIR / "recent_filings_index.json").write_text(json.dumps(filings_index, indent=2))
    print(f"   Indexed {len(filings_index)} recent filings since 2024-01-01.")
    for f in filings_index[:25]:
        print(f"     {f['form']:8s} | filed {f['filingDate']} | period {f['reportDate']} | {f['primaryDocument']}")

    print("\n2. Fetching yfinance market snapshot & historical prices...")
    cof = yf.Ticker("COF")
    hist = cof.history(period="5y", auto_adjust=False)
    hist.to_csv(DATA_DIR / "cof_price_history.csv")

    for sym, fname in [("^GSPC", "gspc_price_history.csv"), ("XLF", "xlf_price_history.csv"), ("KBE", "kbe_price_history.csv"), ("^TNX", "tnx_history.csv")]:
        t = yf.Ticker(sym)
        h = t.history(period="5y", auto_adjust=False)
        h.to_csv(DATA_DIR / fname)

    info = cof.info
    tnx = yf.Ticker("^TNX").history(period="5d")
    rf_val = float(tnx["Close"].iloc[-1]) / 100.0 if len(tnx) else None

    # Last trading close on or before 2026-11-30
    last_row = hist.iloc[-1]
    last_date = str(hist.index[-1].date())
    close_52w = hist.tail(252)
    snapshot = {
        "ticker": "COF",
        "as_of_date": last_date,
        "close_price": round(float(last_row["Close"]), 2),
        "info_currentPrice": info.get("currentPrice"),
        "info_previousClose": info.get("previousClose"),
        "52w_high": round(float(close_52w["High"].max()), 2),
        "52w_low": round(float(close_52w["Low"].min()), 2),
        "info_52w_high": info.get("fiftyTwoWeekHigh"),
        "info_52w_low": info.get("fiftyTwoWeekLow"),
        "marketCap": info.get("marketCap"),
        "sharesOutstanding": info.get("sharesOutstanding"),
        "beta": info.get("beta"),
        "dividendRate": info.get("dividendRate"),
        "dividendYield": info.get("dividendYield"),
        "trailingPE": info.get("trailingPE"),
        "forwardPE": info.get("forwardPE"),
        "trailingEps": info.get("trailingEps"),
        "forwardEps": info.get("forwardEps"),
        "bookValue": info.get("bookValue"),
        "priceToBook": info.get("priceToBook"),
        "targetMeanPrice": info.get("targetMeanPrice"),
        "targetHighPrice": info.get("targetHighPrice"),
        "targetLowPrice": info.get("targetLowPrice"),
        "numberOfAnalystOpinions": info.get("numberOfAnalystOpinions"),
        "us_10y_treasury": round(rf_val, 5) if rf_val else None,
        "us_10y_date": str(tnx.index[-1].date()) if len(tnx) else None,
    }
    (DATA_DIR / "market_snapshot.json").write_text(json.dumps(snapshot, indent=2))
    print("   COF Snapshot:", json.dumps(snapshot, indent=2))

    print("\n3. Fetching peer market data via yfinance...")
    peers = ["COF", "AXP", "SYF", "BFH", "ALLY", "JPM", "BAC", "WFC", "C", "USB", "PNC"]
    peer_data = {}
    for p in peers:
        try:
            tk = yf.Ticker(p)
            inf = tk.info
            ph = tk.history(period="1mo", auto_adjust=False)
            lclose = round(float(ph["Close"].iloc[-1]), 2) if len(ph) else inf.get("currentPrice")
            ldate = str(ph.index[-1].date()) if len(ph) else None
            peer_data[p] = {
                "name": inf.get("shortName") or inf.get("longName"),
                "price": lclose,
                "price_date": ldate,
                "marketCap": inf.get("marketCap"),
                "sharesOutstanding": inf.get("sharesOutstanding"),
                "trailingPE": inf.get("trailingPE"),
                "forwardPE": inf.get("forwardPE"),
                "trailingEps": inf.get("trailingEps"),
                "forwardEps": inf.get("forwardEps"),
                "bookValue": inf.get("bookValue"),
                "priceToBook": inf.get("priceToBook"),
                "returnOnEquity": inf.get("returnOnEquity"),
                "returnOnAssets": inf.get("returnOnAssets"),
                "dividendRate": inf.get("dividendRate"),
                "dividendYield": inf.get("dividendYield"),
                "beta": inf.get("beta"),
            }
            print(f"   {p:5s}: ${lclose} | MCap=${(inf.get('marketCap') or 0)/1e9:.1f}B | FwdPE={inf.get('forwardPE')} | P/B={inf.get('priceToBook')}")
        except Exception as e:
            print(f"   ERROR {p}: {e}")
    (DATA_DIR / "peer_market_data.json").write_text(json.dumps(peer_data, indent=2))
    print("Done!")


if __name__ == "__main__":
    main()
