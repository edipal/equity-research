#!/usr/bin/env python3
"""Fetch SEC EDGAR filings, XBRL companyfacts, and yfinance market data for CMCSA."""
import json
import os
import re
import time
import urllib.request
from pathlib import Path
from bs4 import BeautifulSoup
import yfinance as yf

DATA_DIR = Path("research/companies/CMCSA/data")
DATA_DIR.mkdir(parents=True, exist_ok=True)
HEADERS = {"User-Agent": "EquityResearchHarness research@example.com"}
CIK = "0001166691"
CIK_INT = str(int(CIK))


def fetch_url(url: str) -> bytes:
    req = urllib.request.Request(url, headers=HEADERS)
    with urllib.request.urlopen(req, timeout=45) as resp:
        return resp.read()


def fetch_json(url: str, out_path: Path) -> dict:
    raw = fetch_url(url)
    data = json.loads(raw.decode("utf-8"))
    out_path.write_text(json.dumps(data, indent=2), encoding="utf-8")
    return data


def html_to_text(html_bytes: bytes) -> str:
    soup = BeautifulSoup(html_bytes, "html.parser")
    for tag in soup(["script", "style", "ix:header", "ix:hidden"]):
        tag.decompose()
    text = soup.get_text(separator="\n")
    lines = [re.sub(r"\s+", " ", ln).strip() for ln in text.splitlines()]
    lines = [ln for ln in lines if ln]
    return "\n".join(lines)


def main():
    print("=== 1. SEC EDGAR Submissions & CompanyFacts ===")
    sub = fetch_json(
        f"https://data.sec.gov/submissions/CIK{CIK}.json",
        DATA_DIR / f"CIK{CIK}_submissions.json",
    )
    print("Entity:", sub.get("name"), "| FYE:", sub.get("fiscalYearEnd"), "| Tickers:", sub.get("tickers"))
    time.sleep(0.2)

    facts = fetch_json(
        f"https://data.sec.gov/api/xbrl/companyfacts/CIK{CIK}.json",
        DATA_DIR / f"CIK{CIK}_companyfacts.json",
    )
    print("CompanyFacts saved. us-gaap tags:", len(facts.get("facts", {}).get("us-gaap", {})))
    time.sleep(0.2)

    recent = sub["filings"]["recent"]
    filings = []
    for i in range(len(recent["form"])):
        filings.append({
            "form": recent["form"][i],
            "filingDate": recent["filingDate"][i],
            "reportDate": recent["reportDate"][i],
            "accession": recent["accessionNumber"][i],
            "primaryDoc": recent["primaryDocument"][i],
            "desc": recent["primaryDocDescription"][i],
        })

    print("\nRecent Key Filings (2023-2026):")
    for f in filings:
        if f["filingDate"] >= "2023-01-01" and f["form"] in ("10-K", "10-K/A", "10-Q", "DEF 14A"):
            print(f"  {f['filingDate']} | {f['form']:7s} | rpt={f['reportDate']} | {f['accession']} | {f['primaryDoc']}")

    print("\nRecent 8-Ks (2025-2026):")
    for f in filings:
        if f["filingDate"] >= "2025-01-01" and f["form"] in ("8-K", "8-K/A"):
            print(f"  {f['filingDate']} | {f['form']:7s} | rpt={f['reportDate']} | {f['accession']} | {f['primaryDoc']}")

    # Download key 10-K, 10-Q, DEF 14A documents
    targets = []
    seen_forms = {}
    for f in filings:
        fm = f["form"]
        dt = f["filingDate"]
        if fm == "10-K" and dt >= "2024-01-01":
            yr = f["reportDate"][:4] if f["reportDate"] else dt[:4]
            targets.append((f"fy{yr}_10k.txt", f))
        elif fm == "10-Q" and dt >= "2026-01-01":
            q_map = {"03": "q1", "06": "q2", "09": "q3"}
            mo = f["reportDate"][5:7] if len(f["reportDate"]) >= 7 else "xx"
            yr = f["reportDate"][:4] if f["reportDate"] else dt[:4]
            qname = q_map.get(mo, mo)
            targets.append((f"{qname}_{yr}_10q.txt", f))
        elif fm == "DEF 14A" and dt >= "2026-01-01" and "def14a" not in seen_forms:
            seen_forms["def14a"] = True
            targets.append(("def14a_2026.txt", f))

    print("\nDownloading primary filings...")
    for fname, f in targets:
        acc_nodash = f["accession"].replace("-", "")
        url = f"https://www.sec.gov/Archives/edgar/data/{CIK_INT}/{acc_nodash}/{f['primaryDoc']}"
        try:
            raw = fetch_url(url)
            txt = html_to_text(raw)
            (DATA_DIR / fname).write_text(txt, encoding="utf-8")
            print(f"  Saved {fname} ({len(txt):,} chars) from {url}")
            time.sleep(0.2)
        except Exception as e:
            print(f"  ERROR downloading {fname}: {e}")

    print("\n=== 2. Live yfinance Market Data & Peer Data ===")
    tickers = ["CMCSA", "CHTR", "VZ", "T", "TMUS", "DIS", "WBD", "PSKY", "PARA", "FOXA", "NFLX", "FUN", "^TNX", "^GSPC"]
    mkt = {"as_of": "2026-11-30", "tickers": {}}
    for tk in tickers:
        try:
            t = yf.Ticker(tk)
            info = t.info or {}
            hist = t.history(period="2y")
            last_dt = str(hist.index[-1].date()) if len(hist) > 0 else None
            last_close = float(hist["Close"].iloc[-1]) if len(hist) > 0 else None
            hi_52 = float(hist.tail(252)["High"].max()) if len(hist) > 0 else None
            lo_52 = float(hist.tail(252)["Low"].min()) if len(hist) > 0 else None
            mkt["tickers"][tk] = {
                "shortName": info.get("shortName"),
                "price": info.get("currentPrice") or info.get("regularMarketPrice") or last_close,
                "last_close": last_close,
                "last_date": last_dt,
                "marketCap": info.get("marketCap"),
                "enterpriseValue": info.get("enterpriseValue"),
                "sharesOutstanding": info.get("sharesOutstanding"),
                "beta": info.get("beta"),
                "trailingPE": info.get("trailingPE"),
                "forwardPE": info.get("forwardPE"),
                "enterpriseToRevenue": info.get("enterpriseToRevenue"),
                "enterpriseToEbitda": info.get("enterpriseToEbitda"),
                "dividendRate": info.get("dividendRate"),
                "dividendYield": info.get("dividendYield"),
                "totalRevenue": info.get("totalRevenue"),
                "ebitda": info.get("ebitda"),
                "freeCashflow": info.get("freeCashflow"),
                "operatingCashflow": info.get("operatingCashflow"),
                "totalDebt": info.get("totalDebt"),
                "totalCash": info.get("totalCash"),
                "trailingEps": info.get("trailingEps"),
                "forwardEps": info.get("forwardEps"),
                "targetMeanPrice": info.get("targetMeanPrice"),
                "52w_high": hi_52,
                "52w_low": lo_52,
                "recommendationKey": info.get("recommendationKey"),
            }
            if tk == "CMCSA":
                hist.to_csv(DATA_DIR / "cmcsa_price_history.csv")
            elif tk == "^GSPC":
                hist.to_csv(DATA_DIR / "sp500_price_history.csv")
            px = mkt["tickers"][tk]["last_close"]
            mcap = info.get("marketCap")
            ev = info.get("enterpriseValue")
            sh = info.get("sharesOutstanding")
            b = info.get("beta")
            fpe = info.get("forwardPE")
            eve = info.get("enterpriseToEbitda")
            print(f"  {tk:6s} | px={px} ({last_dt}) | mcap={mcap} | ev={ev} | sh={sh} | beta={b} | fwdPE={fpe} | ev/ebitda={eve}")
        except Exception as e:
            print(f"  {tk}: ERROR {e}")

    (DATA_DIR / "market_data_2026-11-30.json").write_text(json.dumps(mkt, indent=2), encoding="utf-8")
    print("Saved market_data_2026-11-30.json")


if __name__ == "__main__":
    main()
