#!/usr/bin/env python3
"""Fetch SEC EDGAR filings, XBRL companyfacts, and live yfinance market/peer data for Ball Corporation (BALL)."""

from __future__ import annotations

import json
import os
import re
import time
import urllib.request
from pathlib import Path
from bs4 import BeautifulSoup
import yfinance as yf
import pandas as pd

CIK = "0000009389"
CIK_INT = "9389"
DATA_DIR = Path(__file__).resolve().parent
UA = os.environ.get("SEC_EDGAR_USER_AGENT", "EquityResearchHarness research@example.com")
HEADERS = {"User-Agent": UA, "Accept-Encoding": "gzip, deflate"}


def fetch_url(url: str, retries: int = 3) -> bytes:
    import gzip
    for attempt in range(retries):
        try:
            req = urllib.request.Request(url, headers=HEADERS)
            with urllib.request.urlopen(req, timeout=45) as resp:
                raw = resp.read()
                if resp.info().get("Content-Encoding") == "gzip":
                    raw = gzip.decompress(raw)
                return raw
        except Exception as e:
            if attempt == retries - 1:
                raise
            print(f"Retry {attempt+1} for {url}: {e}")
            time.sleep(1.5)
    raise RuntimeError("Unreachable")


def html_to_text(raw_bytes: bytes) -> str:
    soup = BeautifulSoup(raw_bytes, "html.parser")
    for tag in soup(["script", "style", "ix:hidden"]):
        tag.decompose()
    text = soup.get_text(separator="\n")
    lines = [re.sub(r"[ \t]+", " ", ln).strip() for ln in text.splitlines()]
    lines = [ln for ln in lines if ln]
    return "\n".join(lines)


def main() -> None:
    print(f"Fetching SEC EDGAR data for BALL (CIK {CIK}) with UA={UA}...")

    # 1. Companyfacts
    cf_url = f"https://data.sec.gov/api/xbrl/companyfacts/CIK{CIK}.json"
    cf_bytes = fetch_url(cf_url)
    (DATA_DIR / "sec_companyfacts.json").write_bytes(cf_bytes)
    print(f"Saved sec_companyfacts.json ({len(cf_bytes):,} bytes)")
    time.sleep(0.25)

    # 2. Submissions
    sub_url = f"https://data.sec.gov/submissions/CIK{CIK}.json"
    sub_bytes = fetch_url(sub_url)
    (DATA_DIR / "sec_submissions.json").write_bytes(sub_bytes)
    sub = json.loads(sub_bytes)
    print(f"Saved sec_submissions.json ({len(sub_bytes):,} bytes)")

    recent = sub["filings"]["recent"]
    forms = recent["form"]
    dates = recent["filingDate"]
    reports = recent["reportDate"]
    acc_nums = recent["accessionNumber"]
    prim_docs = recent["primaryDocument"]

    filing_urls = {}
    q_count = 0
    k_done = False
    proxy_done = False
    eight_ks = []

    for i, form in enumerate(forms):
        fdate = dates[i]
        rdate = reports[i]
        acc = acc_nums[i]
        acc_clean = acc.replace("-", "")
        doc = prim_docs[i]
        base_url = f"https://www.sec.gov/Archives/edgar/data/{CIK_INT}/{acc_clean}/{doc}"

        if form == "10-K" and not k_done:
            k_done = True
            filing_urls["fy2025_10k"] = {"form": form, "filingDate": fdate, "reportDate": rdate, "url": base_url, "accession": acc}
            print(f"Downloading 10-K ({fdate}, period {rdate})...")
            raw = fetch_url(base_url)
            (DATA_DIR / "fy2025_10k.txt").write_text(html_to_text(raw), encoding="utf-8")
            time.sleep(0.25)
        elif form == "10-Q" and fdate >= "2026-01-01" and q_count < 3:
            q_count += 1
            # Determine quarter from reportDate
            if rdate.startswith("2026-09"):
                key = "q3_2026_10q"
            elif rdate.startswith("2026-06"):
                key = "q2_2026_10q"
            elif rdate.startswith("2026-03"):
                key = "q1_2026_10q"
            else:
                key = f"q{q_count}_2026_10q"
            filing_urls[key] = {"form": form, "filingDate": fdate, "reportDate": rdate, "url": base_url, "accession": acc}
            print(f"Downloading {key} ({fdate}, period {rdate})...")
            raw = fetch_url(base_url)
            (DATA_DIR / f"{key}.txt").write_text(html_to_text(raw), encoding="utf-8")
            time.sleep(0.25)
        elif form == "DEF 14A" and not proxy_done:
            proxy_done = True
            filing_urls["def14a_2026"] = {"form": form, "filingDate": fdate, "reportDate": rdate, "url": base_url, "accession": acc}
            print(f"Downloading DEF 14A ({fdate})...")
            raw = fetch_url(base_url)
            (DATA_DIR / "def14a_2026.txt").write_text(html_to_text(raw), encoding="utf-8")
            time.sleep(0.25)
        elif form == "8-K" and fdate >= "2025-11-01" and len(eight_ks) < 12:
            eight_ks.append((fdate, rdate, acc, acc_clean, doc, base_url))

    # Fetch 8-K index + exhibits (e.g. EX-99.1 earnings releases)
    for fdate, rdate, acc, acc_clean, doc, base_url in eight_ks:
        try:
            idx_url = f"https://www.sec.gov/Archives/edgar/data/{CIK_INT}/{acc_clean}/index.json"
            idx_data = json.loads(fetch_url(idx_url))
            items = idx_data.get("directory", {}).get("item", [])
            tag = f"8k_{fdate.replace('-', '')}_{acc_clean[-6:]}"
            raw = fetch_url(base_url)
            txt = html_to_text(raw)
            (DATA_DIR / f"{tag}.txt").write_text(txt, encoding="utf-8")
            ex_urls = []
            for it in items:
                nm = it.get("name", "")
                if re.search(r"(99|ex99|press|release|earn)", nm, re.I) and nm.lower().endswith((".htm", ".html")):
                    ex_u = f"https://www.sec.gov/Archives/edgar/data/{CIK_INT}/{acc_clean}/{nm}"
                    ex_raw = fetch_url(ex_u)
                    ex_txt = html_to_text(ex_raw)
                    ex_fname = f"{tag}_ex_{re.sub(r'[^a-zA-Z0-9._-]', '_', nm)}.txt"
                    (DATA_DIR / ex_fname).write_text(ex_txt, encoding="utf-8")
                    ex_urls.append(ex_u)
                    time.sleep(0.2)
            filing_urls[tag] = {"form": "8-K", "filingDate": fdate, "url": base_url, "exhibits": ex_urls}
            print(f"Saved {tag} (+ {len(ex_urls)} exhibits)")
            time.sleep(0.2)
        except Exception as e:
            print(f"Warning on 8-K {acc}: {e}")

    (DATA_DIR / "sec_filing_urls.json").write_text(json.dumps(filing_urls, indent=2), encoding="utf-8")

    # 3. Live yfinance Market Data & Peers
    print("\nFetching live yfinance market data and peers...")
    hist_tickers = {
        "ball_history.csv": "BALL",
        "gspc_history.csv": "^GSPC",
        "xlb_history.csv": "XLB",
        "tnx_history.csv": "^TNX",
        "ali_history.csv": "ALI=F",
    }
    for fname, tkr in hist_tickers.items():
        try:
            df = yf.Ticker(tkr).history(period="5y", auto_adjust=False)
            if not df.empty:
                df.to_csv(DATA_DIR / fname)
                print(f"Saved {fname}: {len(df)} rows, last={df.index[-1].strftime('%Y-%m-%d')}, close={df['Close'].iloc[-1]:.4f}")
            else:
                print(f"Empty history for {tkr}")
        except Exception as e:
            print(f"Error fetching history {tkr}: {e}")

    peer_tickers = ["BALL", "CCK", "AMBP", "AMCR", "SEE", "SLGN", "GPK", "SON", "OI", "PKG", "IP", "SW"]
    peers_data = {}
    for tkr in peer_tickers:
        try:
            t = yf.Ticker(tkr)
            info = t.info or {}
            hist_1y = t.history(period="1y", auto_adjust=False)
            last_close = float(hist_1y["Close"].iloc[-1]) if not hist_1y.empty else info.get("previousClose")
            last_date = hist_1y.index[-1].strftime("%Y-%m-%d") if not hist_1y.empty else None
            w52_high = float(hist_1y["High"].max()) if not hist_1y.empty else info.get("fiftyTwoWeekHigh")
            w52_low = float(hist_1y["Low"].min()) if not hist_1y.empty else info.get("fiftyTwoWeekLow")
            peers_data[tkr] = {
                "ticker": tkr,
                "shortName": info.get("shortName"),
                "longName": info.get("longName"),
                "sector": info.get("sector"),
                "industry": info.get("industry"),
                "currency": info.get("currency"),
                "lastClose": last_close,
                "lastDate": last_date,
                "currentPrice": info.get("currentPrice"),
                "previousClose": info.get("previousClose"),
                "fiftyTwoWeekHigh": w52_high,
                "fiftyTwoWeekLow": w52_low,
                "fiftyTwoWeekHighInfo": info.get("fiftyTwoWeekHigh"),
                "fiftyTwoWeekLowInfo": info.get("fiftyTwoWeekLow"),
                "marketCap": info.get("marketCap"),
                "enterpriseValue": info.get("enterpriseValue"),
                "sharesOutstanding": info.get("sharesOutstanding"),
                "totalDebt": info.get("totalDebt"),
                "totalCash": info.get("totalCash"),
                "totalRevenue": info.get("totalRevenue"),
                "revenueGrowth": info.get("revenueGrowth"),
                "grossMargins": info.get("grossMargins"),
                "ebitda": info.get("ebitda"),
                "ebitdaMargins": info.get("ebitdaMargins"),
                "operatingMargins": info.get("operatingMargins"),
                "netIncomeToCommon": info.get("netIncomeToCommon"),
                "trailingEps": info.get("trailingEps"),
                "forwardEps": info.get("forwardEps"),
                "trailingPE": info.get("trailingPE"),
                "forwardPE": info.get("forwardPE"),
                "enterpriseToRevenue": info.get("enterpriseToRevenue"),
                "enterpriseToEbitda": info.get("enterpriseToEbitda"),
                "beta": info.get("beta"),
                "dividendRate": info.get("dividendRate"),
                "dividendYield": info.get("dividendYield"),
                "freeCashflow": info.get("freeCashflow"),
                "operatingCashflow": info.get("operatingCashflow"),
                "targetMeanPrice": info.get("targetMeanPrice"),
                "targetHighPrice": info.get("targetHighPrice"),
                "targetLowPrice": info.get("targetLowPrice"),
                "numberOfAnalystOpinions": info.get("numberOfAnalystOpinions"),
                "recommendationKey": info.get("recommendationKey"),
            }
            print(f"Peer {tkr:5s}: Close=${last_close:.2f} ({last_date}), MCap=${(info.get('marketCap') or 0)/1e9:.2f}B, EV/EBITDA={info.get('enterpriseToEbitda')}, FwdPE={info.get('forwardPE')}")
        except Exception as e:
            print(f"Error fetching peer {tkr}: {e}")

    (DATA_DIR / "market_peers_raw.json").write_text(json.dumps(peers_data, indent=2), encoding="utf-8")
    print("Done fetching BALL data.")


if __name__ == "__main__":
    main()
