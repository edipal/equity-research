#!/usr/bin/env python3
"""
Fetch live SEC EDGAR filings (companyfacts, submissions, 10-K, Q1-Q3 2026 10-Qs, Q3 2026 8-K, DEF 14A)
and live Yahoo Finance market data for U.S. Bancorp (NYSE: USB, CIK 0000036104)
and peer U.S. Super-Regional & Money-Center Banks.
"""

from __future__ import annotations

import json
import os
import time
import urllib.request
from datetime import datetime
from pathlib import Path

import yfinance as yf

DATA_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/USB/data")
FILINGS_DIR = DATA_DIR / "filings"
DATA_DIR.mkdir(parents=True, exist_ok=True)
FILINGS_DIR.mkdir(parents=True, exist_ok=True)

UA = os.environ.get("SEC_EDGAR_USER_AGENT", "EquityResearchHarness research@example.com")
USB_CIK = "0000036104"

PEERS = {
    "USB": "0000036104",
    "PNC": "0000713676",
    "TFC": "0000092230",
    "FITB": "0000035527",
    "MTB": "0000036270",
    "HBAN": "0000049196",
    "RF": "0001281761",
    "CFG": "0000759944",
    "KEY": "0000091576",
    "JPM": "0000019617",
    "BAC": "0000070858",
    "WFC": "0000072971",
}


def sec_get(url: str) -> bytes:
    req = urllib.request.Request(url, headers={"User-Agent": UA, "Accept-Encoding": "identity"})
    with urllib.request.urlopen(req, timeout=45) as resp:
        return resp.read()


def fetch_usb_sec():
    print("Fetching USB SEC companyfacts & submissions...")
    cf_url = f"https://data.sec.gov/api/xbrl/companyfacts/CIK{USB_CIK}.json"
    sub_url = f"https://data.sec.gov/submissions/CIK{USB_CIK}.json"

    cf_raw = sec_get(cf_url)
    (DATA_DIR / "sec_companyfacts.json").write_bytes(cf_raw)
    print(f"  Saved sec_companyfacts.json ({len(cf_raw):,} bytes)")
    time.sleep(0.2)

    sub_raw = sec_get(sub_url)
    (DATA_DIR / "sec_submissions.json").write_bytes(sub_raw)
    print(f"  Saved sec_submissions.json ({len(sub_raw):,} bytes)")
    sub = json.loads(sub_raw)

    recent = sub["filings"]["recent"]
    index = []
    for i in range(len(recent["form"])):
        form = recent["form"][i]
        fdate = recent["filingDate"][i]
        if form in ("10-K", "10-Q", "DEF 14A", "8-K") and fdate >= "2023-01-01":
            index.append({
                "form": form,
                "filingDate": fdate,
                "reportDate": recent["reportDate"][i],
                "accessionNumber": recent["accessionNumber"][i],
                "primaryDocument": recent["primaryDocument"][i],
                "primaryDocDescription": recent.get("primaryDocDescription", [""] * len(recent["form"]))[i],
                "items": recent.get("items", [""] * len(recent["form"]))[i],
            })
    (DATA_DIR / "recent_filings_index.json").write_text(json.dumps(index, indent=2))
    print(f"  Indexed {len(index)} recent filings since 2023-01-01.")
    for row in index[:30]:
        print(f"    {row['form']:8s} | filed {row['filingDate']} | period {row['reportDate']} | {row['primaryDocument']} | items={row['items']}")
    return index


def fetch_market_data():
    print("\nFetching live Yahoo Finance market data...")
    # USB + Benchmarks (^GSPC, KBE, XLF, ^TNX)
    usb = yf.Ticker("USB")
    info = usb.info
    hist = usb.history(period="5y", auto_adjust=False)
    hist.to_csv(DATA_DIR / "usb_price_history.csv")

    gspc = yf.Ticker("^GSPC").history(period="5y", auto_adjust=False)
    gspc.to_csv(DATA_DIR / "gspc_price_history.csv")

    xlf = yf.Ticker("XLF").history(period="5y", auto_adjust=False)
    xlf.to_csv(DATA_DIR / "xlf_price_history.csv")

    kbe = yf.Ticker("KBE").history(period="5y", auto_adjust=False)
    kbe.to_csv(DATA_DIR / "kbe_price_history.csv")

    tnx = yf.Ticker("^TNX").history(period="1mo")
    rf_10y = float(tnx["Close"].dropna().iloc[-1]) / 100.0 if not tnx.empty else 0.0425
    rf_date = str(tnx.index[-1].date()) if not tnx.empty else "2026-11-27"

    # Compute 52W range & exact close as of 2026-11-27 (or latest)
    last_row = hist.dropna(subset=["Close"]).iloc[-1]
    last_date = str(hist.dropna(subset=["Close"]).index[-1].date())
    last_close = float(last_row["Close"])
    hist_1y = hist.tail(253)
    w52_high = float(hist_1y["High"].max())
    w52_low = float(hist_1y["Low"].min())

    # Compute 5Y monthly beta vs ^GSPC
    usb_m = hist["Adj Close"].resample("ME").last().pct_change().dropna()
    sp_m = gspc["Adj Close"].resample("ME").last().pct_change().dropna()
    joined = usb_m.to_frame("usb").join(sp_m.to_frame("sp"), how="inner").tail(60)
    beta_5y_calc = float(joined["usb"].cov(joined["sp"]) / joined["sp"].var()) if len(joined) > 12 else None

    snapshot = {
        "ticker": "USB",
        "as_of_date": last_date,
        "fetch_timestamp_utc": datetime.utcnow().strftime("%Y-%m-%dT%H:%M:%SZ"),
        "close_price": round(last_close, 4),
        "currentPrice_info": info.get("currentPrice") or info.get("regularMarketPrice"),
        "previousClose": info.get("previousClose"),
        "fiftyTwoWeekHigh_info": info.get("fiftyTwoWeekHigh"),
        "fiftyTwoWeekLow_info": info.get("fiftyTwoWeekLow"),
        "fiftyTwoWeekHigh_hist": round(w52_high, 4),
        "fiftyTwoWeekLow_hist": round(w52_low, 4),
        "marketCap": info.get("marketCap"),
        "sharesOutstanding": info.get("sharesOutstanding"),
        "beta_yf": info.get("beta"),
        "beta_5y_monthly_calc": round(beta_5y_calc, 4) if beta_5y_calc else None,
        "trailingPE": info.get("trailingPE"),
        "forwardPE": info.get("forwardPE"),
        "trailingEps": info.get("trailingEps"),
        "forwardEps": info.get("forwardEps"),
        "priceToBook": info.get("priceToBook"),
        "bookValue": info.get("bookValue"),
        "dividendRate": info.get("dividendRate"),
        "dividendYield": info.get("dividendYield"),
        "us_10y_rf": round(rf_10y, 5),
        "us_10y_rf_date": rf_date,
        "averageVolume": info.get("averageVolume"),
        "recommendationMean": info.get("recommendationMean"),
        "targetMeanPrice": info.get("targetMeanPrice"),
        "targetHighPrice": info.get("targetHighPrice"),
        "targetLowPrice": info.get("targetLowPrice"),
        "numberOfAnalystOpinions": info.get("numberOfAnalystOpinions"),
    }
    (DATA_DIR / "market_snapshot.json").write_text(json.dumps(snapshot, indent=2))
    print("  USB Market Snapshot:")
    print(json.dumps(snapshot, indent=2))

    # Peer market data
    peer_mkt = {}
    for tk in PEERS:
        try:
            t = yf.Ticker(tk)
            i = t.info
            h = t.history(period="5d")
            px = float(h["Close"].dropna().iloc[-1]) if not h.empty else (i.get("currentPrice") or i.get("regularMarketPrice"))
            px_dt = str(h.dropna(subset=["Close"]).index[-1].date()) if not h.empty else last_date
            peer_mkt[tk] = {
                "price": round(float(px), 2) if px else None,
                "price_date": px_dt,
                "marketCap": i.get("marketCap"),
                "sharesOutstanding": i.get("sharesOutstanding"),
                "trailingPE": i.get("trailingPE"),
                "forwardPE": i.get("forwardPE"),
                "trailingEps": i.get("trailingEps"),
                "forwardEps": i.get("forwardEps"),
                "priceToBook": i.get("priceToBook"),
                "bookValue": i.get("bookValue"),
                "dividendRate": i.get("dividendRate"),
                "dividendYield": i.get("dividendYield"),
                "beta": i.get("beta"),
                "returnOnEquity": i.get("returnOnEquity"),
            }
            print(f"  Peer {tk:5s}: px=${peer_mkt[tk]['price']} mcap=${(peer_mkt[tk]['marketCap'] or 0)/1e9:.1f}B fPE={peer_mkt[tk]['forwardPE']} P/B={peer_mkt[tk]['priceToBook']}")
        except Exception as exc:
            print(f"  WARN peer {tk}: {exc}")
    (DATA_DIR / "peer_market_data.json").write_text(json.dumps(peer_mkt, indent=2))


if __name__ == "__main__":
    fetch_usb_sec()
    fetch_market_data()
