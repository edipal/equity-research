#!/usr/bin/env python3
"""Fetch primary SEC EDGAR filings and live yfinance market/peer data for Samsara Inc. (NYSE: IOT)."""
import json
import os
import time
import urllib.request
from pathlib import Path
import pandas as pd
import yfinance as yf
from bs4 import BeautifulSoup

DATA_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/IOT/data")
DATA_DIR.mkdir(parents=True, exist_ok=True)

CIK = "0001642896"
CIK_INT = str(int(CIK))
UA = "EquityResearchHarness research@example.com"
HEADERS = {"User-Agent": UA, "Accept-Encoding": "identity"}


def sec_get(url: str) -> bytes:
    req = urllib.request.Request(url, headers=HEADERS)
    with urllib.request.urlopen(req, timeout=45) as resp:
        return resp.read()


def html_to_text(html_bytes: bytes) -> str:
    soup = BeautifulSoup(html_bytes, "html.parser")
    for tag in soup(["script", "style"]):
        tag.decompose()
    lines = [line.strip() for line in soup.get_text("\n").splitlines()]
    return "\n".join(l for l in lines if l)


print("1. Fetching SEC EDGAR submissions & companyfacts for CIK", CIK)
sub_bytes = sec_get(f"https://data.sec.gov/submissions/CIK{CIK}.json")
(DATA_DIR / "sec_submissions.json").write_bytes(sub_bytes)
sub = json.loads(sub_bytes)
print(f"   Company: {sub.get('name')} | FYE: {sub.get('fiscalYearEnd')} | SIC: {sub.get('sic')} - {sub.get('sicDescription')}")

time.sleep(0.25)
cf_bytes = sec_get(f"https://data.sec.gov/api/xbrl/companyfacts/CIK{CIK}.json")
(DATA_DIR / "sec_companyfacts.json").write_bytes(cf_bytes)
print(f"   Saved sec_companyfacts.json ({len(cf_bytes):,} bytes)")

# List recent 10-K, 10-Q, DEF 14A, 8-K filings
recent = sub["filings"]["recent"]
filings_list = []
for i in range(len(recent["form"])):
    form = recent["form"][i]
    fdate = recent["filingDate"][i]
    rdate = recent["reportDate"][i]
    acc = recent["accessionNumber"][i]
    doc = recent["primaryDocument"][i]
    desc = recent["primaryDocDescription"][i]
    if form in ("10-K", "10-Q", "DEF 14A", "8-K") and fdate >= "2024-01-01":
        filings_list.append({
            "form": form, "filingDate": fdate, "reportDate": rdate,
            "accession": acc, "primaryDocument": doc, "desc": desc
        })

(DATA_DIR / "recent_filings_index.json").write_text(json.dumps(filings_list, indent=2))
print("   Recent key filings:")
for f in filings_list:
    if f["form"] in ("10-K", "10-Q", "DEF 14A") or (f["form"] == "8-K" and f["filingDate"] >= "2025-12-01"):
        print(f"     {f['form']:7s} filed {f['filingDate']} (period {f['reportDate']}) -> {f['primaryDocument']} ({f['accession']})")


def download_filing(acc: str, doc: str, out_stem: str):
    acc_nodash = acc.replace("-", "")
    url = f"https://www.sec.gov/Archives/edgar/data/{CIK_INT}/{acc_nodash}/{doc}"
    time.sleep(0.2)
    raw = sec_get(url)
    (DATA_DIR / f"{out_stem}.htm").write_bytes(raw)
    txt = html_to_text(raw)
    (DATA_DIR / f"{out_stem}.txt").write_text(txt, encoding="utf-8")
    print(f"   Downloaded {out_stem} ({len(raw):,} bytes HTML -> {len(txt):,} chars text)")
    return url


# Download latest 2 10-Ks, latest 3 10-Qs, latest DEF 14A
ten_ks = [f for f in filings_list if f["form"] == "10-K"]
ten_qs = [f for f in filings_list if f["form"] == "10-Q"]
def14as = [f for f in filings_list if f["form"] == "DEF 14A"]

downloaded_urls = {}
if len(ten_ks) >= 1:
    downloaded_urls["latest_10k"] = {
        **ten_ks[0],
        "url": download_filing(ten_ks[0]["accession"], ten_ks[0]["primaryDocument"], "latest_10k")
    }
if len(ten_ks) >= 2:
    downloaded_urls["prior_10k"] = {
        **ten_ks[1],
        "url": download_filing(ten_ks[1]["accession"], ten_ks[1]["primaryDocument"], "prior_10k")
    }
for idx, q in enumerate(ten_qs[:3]):
    key = f"latest_10q_{idx+1}"
    downloaded_urls[key] = {
        **q,
        "url": download_filing(q["accession"], q["primaryDocument"], key)
    }
if def14as:
    downloaded_urls["latest_def14a"] = {
        **def14as[0],
        "url": download_filing(def14as[0]["accession"], def14as[0]["primaryDocument"], "latest_def14a")
    }

# Also inspect recent 8-Ks in 2026 to grab earnings release exhibits (Ex 99.1)
eight_ks_2026 = [f for f in filings_list if f["form"] == "8-K" and f["filingDate"] >= "2026-01-01"]
downloaded_urls["recent_8ks"] = []
for idx, ek in enumerate(eight_ks_2026[:8]):
    acc_nodash = ek["accession"].replace("-", "")
    idx_url = f"https://www.sec.gov/Archives/edgar/data/{CIK_INT}/{acc_nodash}/index.json"
    time.sleep(0.2)
    try:
        idx_json = json.loads(sec_get(idx_url))
        items = idx_json.get("directory", {}).get("item", [])
        ex99s = [it["name"] for it in items if "99" in it["name"].lower() and it["name"].lower().endswith((".htm", ".html"))]
        entry = {**ek, "ex99_files": ex99s}
        for ex_file in ex99s[:1]:
            stem = f"8k_{ek['filingDate']}_ex99"
            ex_url = download_filing(ek["accession"], ex_file, stem)
            entry["ex99_url"] = ex_url
            entry["ex99_stem"] = stem
        downloaded_urls["recent_8ks"].append(entry)
    except Exception as e:
        print(f"   Warning 8-K {ek['filingDate']}: {e}")

(DATA_DIR / "downloaded_filings_meta.json").write_text(json.dumps(downloaded_urls, indent=2))

print("\n2. Fetching yfinance market data for IOT, benchmarks, ^TNX, and 10 peers")
peers = ["GWRE", "PCOR", "BSY", "TRMB", "DDOG", "NOW", "CRM", "NET", "TYL", "MANH"]
benchmarks = ["^TNX", "^GSPC", "IGV", "^IXIC"]

# Historical prices (5Y for beta & stock chart)
for sym, fname in [("IOT", "iot_price_history.csv"), ("^GSPC", "gspc_price_history.csv"),
                   ("IGV", "igv_price_history.csv"), ("^IXIC", "ixic_price_history.csv"),
                   ("^TNX", "tnx_history.csv")]:
    hist = yf.Ticker(sym).history(start="2021-12-01", end="2026-12-01", auto_adjust=False)
    hist.to_csv(DATA_DIR / fname)
    if len(hist) > 0:
        last_dt = hist.index[-1].strftime("%Y-%m-%d")
        last_cl = float(hist["Close"].iloc[-1])
        print(f"   {sym:6s}: {len(hist)} rows, last={last_dt} close={last_cl:.4f}")

# Detailed info for IOT and peers
mkt_data = {}
for sym in ["IOT"] + peers:
    t = yf.Ticker(sym)
    info = t.info or {}
    hist_1y = t.history(period="1y", auto_adjust=False)
    last_close = float(hist_1y["Close"].iloc[-1]) if len(hist_1y) else info.get("currentPrice")
    last_date = hist_1y.index[-1].strftime("%Y-%m-%d") if len(hist_1y) else None
    high_52w = float(hist_1y["High"].max()) if len(hist_1y) else info.get("fiftyTwoWeekHigh")
    low_52w = float(hist_1y["Low"].min()) if len(hist_1y) else info.get("fiftyTwoWeekLow")
    mkt_data[sym] = {
        "shortName": info.get("shortName"),
        "longName": info.get("longName"),
        "lastClose": last_close,
        "lastCloseDate": last_date,
        "currentPrice": info.get("currentPrice"),
        "fiftyTwoWeekHigh": high_52w,
        "fiftyTwoWeekLow": low_52w,
        "info_52wHigh": info.get("fiftyTwoWeekHigh"),
        "info_52wLow": info.get("fiftyTwoWeekLow"),
        "marketCap": info.get("marketCap"),
        "enterpriseValue": info.get("enterpriseValue"),
        "sharesOutstanding": info.get("sharesOutstanding"),
        "impliedSharesOutstanding": info.get("impliedSharesOutstanding"),
        "beta": info.get("beta"),
        "totalCash": info.get("totalCash"),
        "totalDebt": info.get("totalDebt"),
        "totalRevenue": info.get("totalRevenue"),
        "revenueGrowth": info.get("revenueGrowth"),
        "grossMargins": info.get("grossMargins"),
        "ebitda": info.get("ebitda"),
        "ebitdaMargins": info.get("ebitdaMargins"),
        "operatingMargins": info.get("operatingMargins"),
        "freeCashflow": info.get("freeCashflow"),
        "operatingCashflow": info.get("operatingCashflow"),
        "trailingPE": info.get("trailingPE"),
        "forwardPE": info.get("forwardPE"),
        "forwardEps": info.get("forwardEps"),
        "trailingEps": info.get("trailingEps"),
        "enterpriseToRevenue": info.get("enterpriseToRevenue"),
        "enterpriseToEbitda": info.get("enterpriseToEbitda"),
        "targetMeanPrice": info.get("targetMeanPrice"),
        "recommendationMean": info.get("recommendationMean"),
        "numberOfAnalystOpinions": info.get("numberOfAnalystOpinions"),
        "averageVolume": info.get("averageVolume"),
    }
    # Pull revenue_estimate and earnings_estimate if available
    try:
        re_df = t.revenue_estimate
        if re_df is not None and not re_df.empty:
            mkt_data[sym]["revenue_estimate"] = re_df.to_dict()
    except Exception:
        pass
    try:
        ee_df = t.earnings_estimate
        if ee_df is not None and not ee_df.empty:
            mkt_data[sym]["earnings_estimate"] = ee_df.to_dict()
    except Exception:
        pass
    print(f"   {sym:5s}: Close=${last_close:.2f} ({last_date}), MCap=${(info.get('marketCap') or 0)/1e9:.2f}B, EV=${(info.get('enterpriseValue') or 0)/1e9:.2f}B, Rev=${(info.get('totalRevenue') or 0)/1e6:.1f}M, Beta={info.get('beta')}")

(DATA_DIR / "yfinance_market_data.json").write_text(json.dumps(mkt_data, indent=2, default=str))
print("DONE fetching IOT data.")
