#!/usr/bin/env python3
"""Fetch primary SEC EDGAR filings, XBRL companyfacts, and live yfinance market/peer data for VRT."""

import json
import os
import re
import time
import urllib.request
from pathlib import Path
from bs4 import BeautifulSoup
import yfinance as yf
import pandas as pd

DATA_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/VRT/data")
DATA_DIR.mkdir(parents=True, exist_ok=True)

CIK = "0001674101"
CIK_INT = str(int(CIK))
UA = os.environ.get("SEC_EDGAR_USER_AGENT", "EquityResearchHarness research@example.com")
HEADERS = {"User-Agent": UA, "Accept-Encoding": "gzip, deflate"}

def sec_get(url: str) -> bytes:
    req = urllib.request.Request(url, headers=HEADERS)
    with urllib.request.urlopen(req, timeout=45) as resp:
        raw = resp.read()
        if resp.info().get("Content-Encoding") == "gzip":
            import gzip
            raw = gzip.decompress(raw)
        return raw

def html_to_text(html_bytes: bytes) -> str:
    soup = BeautifulSoup(html_bytes, "lxml")
    for tag in soup(["script", "style"]):
        tag.decompose()
    text = soup.get_text("\n")
    lines = [re.sub(r"\s+", " ", ln).strip() for ln in text.splitlines()]
    return "\n".join(ln for ln in lines if ln)

print("=== 1. Fetching SEC EDGAR submissions & companyfacts ===")
sub_raw = sec_get(f"https://data.sec.gov/submissions/CIK{CIK}.json")
(DATA_DIR / "sec_submissions.json").write_bytes(sub_raw)
subs = json.loads(sub_raw)
print("Entity:", subs.get("name"), "| SIC:", subs.get("sic"), subs.get("sicDescription"), "| FYE:", subs.get("fiscalYearEnd"))

time.sleep(0.2)
cf_raw = sec_get(f"https://data.sec.gov/api/xbrl/companyfacts/CIK{CIK}.json")
(DATA_DIR / "sec_companyfacts.json").write_bytes(cf_raw)
print("Saved sec_companyfacts.json:", len(cf_raw), "bytes")

# Identify recent filings
recent = subs["filings"]["recent"]
forms = recent["form"]
dates = recent["filingDate"]
rep_dates = recent["reportDate"]
accs = recent["accessionNumber"]
docs = recent["primaryDocument"]
descs = recent["primaryDocDescription"]

print("\n=== Recent VRT Filings (2025-2026) ===")
picked = []
for i in range(len(forms)):
    if dates[i] >= "2025-01-01" and forms[i] in ("10-K", "10-Q", "DEF 14A", "8-K", "10-K/A"):
        print(f"  {dates[i]} | {forms[i]:7s} | rep={rep_dates[i]} | {accs[i]} | {docs[i]} | {descs[i]}")
        picked.append((forms[i], dates[i], rep_dates[i], accs[i], docs[i]))

# Download latest 10-K, Q1/Q2/Q3 2026 10-Qs, latest DEF 14A, and 2026 8-Ks (earnings releases)
def download_filing(acc: str, doc: str, out_name: str):
    acc_nodash = acc.replace("-", "")
    url = f"https://www.sec.gov/Archives/edgar/data/{CIK_INT}/{acc_nodash}/{doc}"
    print(f"Downloading {out_name} from {url} ...")
    time.sleep(0.2)
    raw = sec_get(url)
    text = html_to_text(raw)
    (DATA_DIR / out_name).write_text(text, encoding="utf-8")
    print(f"  Saved {out_name}: {len(text):,} chars")

# Pick latest 10-K, 2026 10-Qs, latest DEF 14A
ten_ks = [p for p in picked if p[0] == "10-K"]
if ten_ks:
    download_filing(ten_ks[0][3], ten_ks[0][4], "fy2025_10k.txt")

ten_qs = [p for p in picked if p[0] == "10-Q" and p[1] >= "2026-01-01"]
for idx, p in enumerate(ten_qs):
    rep = p[2]
    if "03-31" in rep or "03-" in rep:
        name = "q1_2026_10q.txt"
    elif "06-30" in rep or "06-" in rep:
        name = "q2_2026_10q.txt"
    elif "09-30" in rep or "09-" in rep:
        name = "q3_2026_10q.txt"
    else:
        name = f"10q_{rep}.txt"
    download_filing(p[3], p[4], name)

proxies = [p for p in picked if p[0] == "DEF 14A"]
if proxies:
    download_filing(proxies[0][3], proxies[0][4], "def14a_2026.txt")

# Check 2026 8-K index JSONs to find earnings releases (Ex 99.1) and M&A 8-Ks
eight_ks = [p for p in picked if p[0] == "8-K" and p[1] >= "2025-10-01"]
print(f"\nInspecting {len(eight_ks)} recent 8-Ks...")
ek_log = []
for p in eight_ks:
    acc = p[3]
    acc_nodash = acc.replace("-", "")
    idx_url = f"https://www.sec.gov/Archives/edgar/data/{CIK_INT}/{acc_nodash}/index.json"
    time.sleep(0.15)
    try:
        idx_data = json.loads(sec_get(idx_url))
        items = [it["name"] for it in idx_data["directory"]["item"]]
        ek_log.append({"date": p[1], "acc": acc, "primary": p[4], "items": items})
        # Download 8-K primary doc and any ex99 / earnings release html
        if p[1] >= "2026-01-01":
            for it_name in items:
                low = it_name.lower()
                if (low.endswith(".htm") or low.endswith(".html")) and ("99" in low or "ex" in low or "earn" in low or "release" in low or it_name == p[4]):
                    if "index" in low or "r1." in low or "r2." in low:
                        continue
                    fname = f"8k_{p[1]}_{it_name}.txt".replace("/", "_")
                    download_filing(acc, it_name, fname)
    except Exception as e:
        print(f"  Error on 8-K {p[1]} {acc}: {e}")

(DATA_DIR / "8k_index_log.json").write_text(json.dumps(ek_log, indent=2))

print("\n=== 2. Fetching yfinance market & peer data ===")
end_date = "2026-12-01"
start_date = "2020-01-01"

for sym, fname in [("VRT", "vrt_price_history.csv"), ("^GSPC", "sp500_price_history.csv"), ("XLI", "xli_price_history.csv"), ("^TNX", "tnx_history.csv")]:
    df = yf.download(sym, start=start_date, end=end_date, progress=False, auto_adjust=False)
    if isinstance(df.columns, pd.MultiIndex):
        df.columns = [c[0] for c in df.columns]
    df.to_csv(DATA_DIR / fname)
    last_row = df.iloc[-1] if len(df) else None
    print(f"  {sym:6s}: {len(df)} rows | last date={df.index[-1].strftime('%Y-%m-%d') if len(df) else 'N/A'} | close={last_row['Close'] if last_row is not None else 'N/A'}")

# Detailed VRT info + peers
peers = ["VRT", "ETN", "SU.PA", "JCI", "TT", "CARR", "NVT", "MOD", "GEV", "PWR", "ABBN.SW"]
peer_data = {}
for tkr in peers:
    try:
        tk = yf.Ticker(tkr)
        info = tk.info or {}
        hist = yf.download(tkr, start="2025-11-20", end="2026-12-01", progress=False, auto_adjust=False)
        if isinstance(hist.columns, pd.MultiIndex):
            hist.columns = [c[0] for c in hist.columns]
        # Get close on or before 2026-11-27
        hist_upto = hist.loc[: "2026-11-27"]
        close_27 = float(hist_upto["Close"].iloc[-1]) if len(hist_upto) else None
        date_27 = hist_upto.index[-1].strftime("%Y-%m-%d") if len(hist_upto) else None
        # 52W range ending 2026-11-27
        hist_52w = hist_upto.loc["2025-11-28":]
        low_52w = float(hist_52w["Low"].min()) if len(hist_52w) else None
        high_52w = float(hist_52w["High"].max()) if len(hist_52w) else None
        peer_data[tkr] = {
            "shortName": info.get("shortName"),
            "longName": info.get("longName"),
            "currency": info.get("currency"),
            "financialCurrency": info.get("financialCurrency"),
            "close_2026_11_27": close_27,
            "actual_date": date_27,
            "low_52w": low_52w,
            "high_52w": high_52w,
            "marketCap": info.get("marketCap"),
            "enterpriseValue": info.get("enterpriseValue"),
            "sharesOutstanding": info.get("sharesOutstanding"),
            "totalDebt": info.get("totalDebt"),
            "totalCash": info.get("totalCash"),
            "totalRevenue": info.get("totalRevenue"),
            "ebitda": info.get("ebitda"),
            "grossMargins": info.get("grossMargins"),
            "ebitdaMargins": info.get("ebitdaMargins"),
            "operatingMargins": info.get("operatingMargins"),
            "revenueGrowth": info.get("revenueGrowth"),
            "trailingPE": info.get("trailingPE"),
            "forwardPE": info.get("forwardPE"),
            "trailingEps": info.get("trailingEps"),
            "forwardEps": info.get("forwardEps"),
            "enterpriseToRevenue": info.get("enterpriseToRevenue"),
            "enterpriseToEbitda": info.get("enterpriseToEbitda"),
            "beta": info.get("beta"),
            "dividendYield": info.get("dividendYield"),
            "freeCashflow": info.get("freeCashflow"),
            "operatingCashflow": info.get("operatingCashflow"),
            "netIncomeToCommon": info.get("netIncomeToCommon"),
            "targetMeanPrice": info.get("targetMeanPrice"),
            "recommendationKey": info.get("recommendationKey"),
            "numberOfAnalystOpinions": info.get("numberOfAnalystOpinions"),
        }
        print(f"  Peer {tkr:8s}: close={close_27} ({date_27}), ccy={info.get('currency')}, mcap={info.get('marketCap')}, ev/ebitda={info.get('enterpriseToEbitda')}, fwdPE={info.get('forwardPE')}")
    except Exception as e:
        print(f"  Error fetching {tkr}: {e}")

# Fetch FX rates as of 2026-11-27 for EURUSD and CHFUSD
fx_data = {}
for pair in ["EURUSD=X", "CHFUSD=X"]:
    hdf = yf.download(pair, start="2026-11-20", end="2026-12-01", progress=False, auto_adjust=False)
    if isinstance(hdf.columns, pd.MultiIndex):
        hdf.columns = [c[0] for c in hdf.columns]
    hdf_upto = hdf.loc[: "2026-11-27"]
    if len(hdf_upto):
        fx_data[pair] = {"rate": float(hdf_upto["Close"].iloc[-1]), "date": hdf_upto.index[-1].strftime("%Y-%m-%d")}
        print(f"  FX {pair}: {fx_data[pair]}")

(DATA_DIR / "market_peers_raw.json").write_text(json.dumps({"peers": peer_data, "fx": fx_data}, indent=2))
print("\nDone! All raw data saved to", DATA_DIR)
