#!/usr/bin/env python3
"""Fetch primary SEC EDGAR filings, XBRL companyfacts, and live yfinance market data for WFC and bank peers."""
import json
import os
import time
import urllib.request
from pathlib import Path
import pandas as pd
import yfinance as yf

BASE = Path("/home/antigravity/edipal/equity-research/research/companies/WFC/data")
FILINGS_DIR = BASE / "filings"
BASE.mkdir(parents=True, exist_ok=True)
FILINGS_DIR.mkdir(parents=True, exist_ok=True)

HEADERS = {"User-Agent": os.environ.get("SEC_EDGAR_USER_AGENT", "EquityResearchHarness research@example.com")}
CIK = "0000072971"


def fetch_url(url: str, out_path: Path | None = None) -> bytes:
    req = urllib.request.Request(url, headers=HEADERS)
    with urllib.request.urlopen(req, timeout=45) as resp:
        data = resp.read()
    if out_path is not None:
        out_path.write_bytes(data)
    time.sleep(0.15)
    return data


print("1. Fetching SEC EDGAR companyfacts & submissions for WFC (CIK 0000072971)...")
cf_bytes = fetch_url(f"https://data.sec.gov/api/xbrl/companyfacts/CIK{CIK}.json", BASE / "sec_companyfacts.json")
sub_bytes = fetch_url(f"https://data.sec.gov/submissions/CIK{CIK}.json", BASE / "sec_submissions.json")
subs = json.loads(sub_bytes)
print(f"   Entity: {subs.get('name')} | SIC: {subs.get('sic')} - {subs.get('sicDescription')} | FYE: {subs.get('fiscalYearEnd')}")

# Identify recent key filings: FY2025 10-K, Q1/Q2/Q3 2026 10-Q, DEF 14A, and 2025-2026 8-Ks
recent = subs["filings"]["recent"]
forms = recent["form"]
dates = recent["filingDate"]
report_dates = recent["reportDate"]
accessions = recent["accessionNumber"]
primary_docs = recent["primaryDocument"]
descs = recent.get("primaryDocDescription", [""] * len(forms))

key_filings = []
for i, (f, fd, rd, acc, doc, desc) in enumerate(zip(forms, dates, report_dates, accessions, primary_docs, descs)):
    if fd >= "2024-10-01" and f in ("10-K", "10-Q", "DEF 14A", "8-K"):
        key_filings.append({
            "form": f, "filingDate": fd, "reportDate": rd,
            "accession": acc, "primaryDoc": doc, "desc": desc
        })

(BASE / "recent_filings_index.json").write_text(json.dumps(key_filings, indent=2))
print(f"   Indexed {len(key_filings)} filings since 2024-10-01:")
for kf in key_filings[:25]:
    print(f"     {kf['form']:8s} filed={kf['filingDate']} report={kf['reportDate']} acc={kf['accession']} doc={kf['primaryDoc']}")

# Download latest 10-K, Q3/Q2/Q1 2026 10-Qs, and latest DEF 14A
def dl_filing(kf, label):
    acc_nodash = kf["accession"].replace("-", "")
    cik_num = str(int(CIK))
    url = f"https://www.sec.gov/Archives/edgar/data/{cik_num}/{acc_nodash}/{kf['primaryDoc']}"
    out = FILINGS_DIR / f"{label}_{kf['filingDate']}.htm"
    if not out.exists():
        try:
            fetch_url(url, out)
            print(f"   Downloaded {label} ({out.stat().st_size:,} bytes)")
        except Exception as e:
            print(f"   Failed downloading {label}: {e}")
    return url

urls_log = {}
got = {"10-K": 0, "10-Q": 0, "DEF 14A": 0}
for kf in key_filings:
    f = kf["form"]
    if f == "10-K" and got["10-K"] < 1:
        urls_log[f"10-K_{kf['filingDate']}"] = dl_filing(kf, "10K")
        got["10-K"] += 1
    elif f == "10-Q" and got["10-Q"] < 3:
        urls_log[f"10-Q_{kf['filingDate']}"] = dl_filing(kf, f"10Q_{got['10-Q']+1}")
        got["10-Q"] += 1
    elif f == "DEF 14A" and got["DEF 14A"] < 1:
        urls_log[f"DEF14A_{kf['filingDate']}"] = dl_filing(kf, "DEF14A")
        got["DEF 14A"] += 1

(BASE / "filing_urls.json").write_text(json.dumps(urls_log, indent=2))

print("\n2. Fetching live yfinance market data for WFC, benchmarks (^GSPC, XLF, ^TNX), and peers...")
wfc = yf.Ticker("WFC")
info = wfc.info
hist_wfc = wfc.history(period="3y", auto_adjust=False)
hist_wfc.to_csv(BASE / "wfc_price_history.csv")

gspc = yf.Ticker("^GSPC").history(period="3y", auto_adjust=False)
gspc.to_csv(BASE / "gspc_price_history.csv")

xlf = yf.Ticker("XLF").history(period="3y", auto_adjust=False)
xlf.to_csv(BASE / "xlf_price_history.csv")

tnx = yf.Ticker("^TNX").history(period="1mo")
rf_latest = float(tnx["Close"].iloc[-1]) / 100.0
rf_date = str(tnx.index[-1].date())

# 5-year monthly beta vs S&P 500
wfc_5y = yf.Ticker("WFC").history(period="5y", interval="1mo")["Close"].pct_change().dropna()
spx_5y = yf.Ticker("^GSPC").history(period="5y", interval="1mo")["Close"].pct_change().dropna()
df_beta = pd.concat([wfc_5y.rename("wfc"), spx_5y.rename("spx")], axis=1).dropna()
raw_beta = float(df_beta["wfc"].cov(df_beta["spx"]) / df_beta["spx"].var())
blume_beta = (2.0 / 3.0) * raw_beta + (1.0 / 3.0) * 1.0

last_close = float(hist_wfc["Close"].iloc[-1])
last_date = str(hist_wfc.index[-1].date())
hi_52w = float(hist_wfc["High"].tail(252).max())
lo_52w = float(hist_wfc["Low"].tail(252).min())

snapshot = {
    "ticker": "WFC",
    "as_of_date": last_date,
    "close_price": round(last_close, 4),
    "regularMarketPrice": info.get("regularMarketPrice"),
    "previousClose": info.get("previousClose"),
    "52w_high": round(hi_52w, 2),
    "52w_low": round(lo_52w, 2),
    "sharesOutstanding": info.get("sharesOutstanding"),
    "marketCap": info.get("marketCap"),
    "trailingPE": info.get("trailingPE"),
    "forwardPE": info.get("forwardPE"),
    "priceToBook": info.get("priceToBook"),
    "bookValue": info.get("bookValue"),
    "dividendRate": info.get("dividendRate"),
    "dividendYield": info.get("dividendYield"),
    "yf_beta": info.get("beta"),
    "calc_5y_monthly_raw_beta": round(raw_beta, 4),
    "calc_blume_beta": round(blume_beta, 4),
    "us_10y_tnx_rate": round(rf_latest, 5),
    "us_10y_tnx_date": rf_date,
    "trailingEps": info.get("trailingEps"),
    "forwardEps": info.get("forwardEps"),
    "targetMeanPrice": info.get("targetMeanPrice"),
    "targetHighPrice": info.get("targetHighPrice"),
    "targetLowPrice": info.get("targetLowPrice"),
    "numberOfAnalystOpinions": info.get("numberOfAnalystOpinions"),
}
(BASE / "market_snapshot.json").write_text(json.dumps(snapshot, indent=2))
print("   WFC Market Snapshot:", json.dumps(snapshot, indent=2))

peers = ["WFC", "JPM", "BAC", "C", "USB", "PNC", "TFC", "GS", "MS", "COF"]
peer_data = {}
for t in peers:
    try:
        tk = yf.Ticker(t)
        inf = tk.info
        h = tk.history(period="5d")
        px = float(h["Close"].iloc[-1]) if len(h) else inf.get("regularMarketPrice")
        peer_data[t] = {
            "name": inf.get("shortName") or inf.get("longName"),
            "price": round(px, 2) if px else None,
            "marketCap": inf.get("marketCap"),
            "sharesOutstanding": inf.get("sharesOutstanding"),
            "trailingPE": inf.get("trailingPE"),
            "forwardPE": inf.get("forwardPE"),
            "priceToBook": inf.get("priceToBook"),
            "bookValue": inf.get("bookValue"),
            "trailingEps": inf.get("trailingEps"),
            "forwardEps": inf.get("forwardEps"),
            "returnOnEquity": inf.get("returnOnEquity"),
            "returnOnAssets": inf.get("returnOnAssets"),
            "dividendRate": inf.get("dividendRate"),
            "dividendYield": inf.get("dividendYield"),
            "beta": inf.get("beta"),
        }
        print(f"   Peer {t:4s}: px=${peer_data[t]['price']} mcap=${(peer_data[t]['marketCap'] or 0)/1e9:.1f}B fwdPE={peer_data[t]['forwardPE']} P/B={peer_data[t]['priceToBook']} ROE={peer_data[t]['returnOnEquity']}")
    except Exception as e:
        print(f"   Peer {t} error: {e}")

(BASE / "peer_market_data.json").write_text(json.dumps(peer_data, indent=2))
print("DONE.")
