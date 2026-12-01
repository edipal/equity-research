#!/usr/bin/env python3
"""Fetch primary SEC EDGAR filings and live yfinance market/peer data for Starbucks (SBUX)."""

import json
import os
import re
import time
from pathlib import Path
import urllib.request
from bs4 import BeautifulSoup
import yfinance as yf
import pandas as pd

DATA_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/SBUX/data")
DATA_DIR.mkdir(parents=True, exist_ok=True)

CIK = "0000829224"
CIK_INT = "829224"
UA = os.environ.get("SEC_EDGAR_USER_AGENT", "EquityResearchHarness research@example.com")
HEADERS = {"User-Agent": UA, "Accept-Encoding": "gzip, deflate"}


def fetch_url(url: str, out_path: Path | None = None, as_json: bool = False):
    req = urllib.request.Request(url, headers={"User-Agent": UA})
    with urllib.request.urlopen(req, timeout=30) as resp:
        raw = resp.read()
    if out_path is not None:
        out_path.write_bytes(raw)
    if as_json:
        return json.loads(raw.decode("utf-8"))
    return raw


def html_to_text(html_bytes: bytes) -> str:
    soup = BeautifulSoup(html_bytes, "html.parser")
    for tag in soup(["script", "style"]):
        tag.decompose()
    text = soup.get_text("\n")
    lines = [re.sub(r"\s+", " ", line).strip() for line in text.splitlines()]
    return "\n".join(line for line in lines if line)


def main():
    print("1. Fetching SEC EDGAR submissions & companyfacts for CIK", CIK)
    sub_url = f"https://data.sec.gov/submissions/CIK{CIK}.json"
    cf_url = f"https://data.sec.gov/api/xbrl/companyfacts/CIK{CIK}.json"

    subs = fetch_url(sub_url, DATA_DIR / "sec_submissions.json", as_json=True)
    time.sleep(0.25)
    cf = fetch_url(cf_url, DATA_DIR / "sec_companyfacts.json", as_json=True)
    time.sleep(0.25)

    print("Entity Name:", subs.get("name"), "| FYE:", subs.get("fiscalYearEnd"), "| SIC:", subs.get("sic"), subs.get("sicDescription"))

    recent = subs["filings"]["recent"]
    forms = recent["form"]
    dates = recent["filingDate"]
    reports = recent["reportDate"]
    accs = recent["accessionNumber"]
    docs = recent["primaryDocument"]
    descs = recent["primaryDocDescription"]

    print("\nRecent 10-K, 10-Q, DEF 14A, and 2025-2026 8-K filings:")
    target_filings = []
    k_count = 0
    q_count = 0
    def_count = 0
    for i in range(len(forms)):
        f = forms[i]
        d = dates[i]
        r = reports[i]
        acc = accs[i]
        doc = docs[i]
        if f == "10-K" and k_count < 3:
            k_count += 1
            target_filings.append(("10-K", d, r, acc, doc))
        elif f == "10-Q" and q_count < 4:
            q_count += 1
            target_filings.append(("10-Q", d, r, acc, doc))
        elif f == "DEF 14A" and def_count < 1:
            def_count += 1
            target_filings.append(("DEF14A", d, r, acc, doc))
        elif f == "8-K" and d >= "2025-07-01":
            target_filings.append(("8-K", d, r, acc, doc))

    for f, d, r, acc, doc in target_filings:
        print(f"  {f:7s} | filed={d} | period={r} | acc={acc} | doc={doc}")

    # Download key filings (10-Ks, DEF 14A, and 8-Ks index/docs)
    for f, d, r, acc, doc in target_filings:
        acc_clean = acc.replace("-", "")
        if f in ("10-K", "DEF14A") or (f == "10-Q" and d >= "2026-01-01"):
            tag = f"{f}_{r or d}".replace("-", "")
            out_htm = DATA_DIR / f"{tag}.htm"
            out_txt = DATA_DIR / f"{tag}.txt"
            if not out_htm.exists():
                url = f"https://www.sec.gov/Archives/edgar/data/{CIK_INT}/{acc_clean}/{doc}"
                print(f"  Downloading {tag} from {url} ...")
                try:
                    raw = fetch_url(url, out_htm)
                    out_txt.write_text(html_to_text(raw), encoding="utf-8")
                    time.sleep(0.25)
                except Exception as e:
                    print(f"    WARN failed {tag}: {e}")
        elif f == "8-K":
            # Fetch index.json to see exhibits (e.g., ex99.1 earnings release / China JV deal)
            idx_url = f"https://www.sec.gov/Archives/edgar/data/{CIK_INT}/{acc_clean}/index.json"
            tag = f"8K_{d.replace('-', '')}_{acc_clean[-6:]}"
            try:
                idx = fetch_url(idx_url, as_json=True)
                time.sleep(0.15)
                items = idx.get("directory", {}).get("item", [])
                # Download primary doc
                out_htm = DATA_DIR / f"{tag}.htm"
                if not out_htm.exists():
                    url = f"https://www.sec.gov/Archives/edgar/data/{CIK_INT}/{acc_clean}/{doc}"
                    raw = fetch_url(url, out_htm)
                    (DATA_DIR / f"{tag}.txt").write_text(html_to_text(raw), encoding="utf-8")
                    time.sleep(0.15)
                # Download EX-99.1 or EX-99.2 html if present
                for it in items:
                    nm = it.get("name", "")
                    if re.search(r"(99[-_.]?1|99[-_.]?2|earnings|release|press)", nm, re.I) and nm.lower().endswith((".htm", ".html")):
                        ex_out = DATA_DIR / f"{tag}_{nm}"
                        if not ex_out.exists():
                            ex_url = f"https://www.sec.gov/Archives/edgar/data/{CIK_INT}/{acc_clean}/{nm}"
                            raw_ex = fetch_url(ex_url, ex_out)
                            (DATA_DIR / f"{tag}_{nm}.txt").write_text(html_to_text(raw_ex), encoding="utf-8")
                            time.sleep(0.15)
            except Exception as e:
                print(f"    WARN 8-K {tag}: {e}")

    print("\n2. Fetching yfinance market & peer data as of 2026-11-27...")
    tickers = ["SBUX", "MCD", "CMG", "YUM", "QSR", "DPZ", "DRI", "WING", "BROS", "LKNCY", "DNUT", "CAVA"]
    benchmarks = ["^TNX", "^GSPC", "SPY", "XLY"]

    # Fetch 5Y history for SBUX and benchmarks
    for sym, fname in [("SBUX", "sbux_history_5y.csv"), ("^GSPC", "sp500_5y.csv"), ("SPY", "spy_5y.csv"), ("XLY", "xly_5y.csv"), ("^TNX", "tnx_5y.csv")]:
        df = yf.download(sym, start="2021-11-26", end="2026-11-30", auto_adjust=False, progress=False)
        if isinstance(df.columns, pd.MultiIndex):
            df.columns = [c[0] for c in df.columns]
        df.to_csv(DATA_DIR / fname)
        last_row = df.iloc[-1] if len(df) else None
        print(f"  {sym:6s}: {len(df)} rows | last date={df.index[-1].strftime('%Y-%m-%d') if len(df) else 'N/A'} | close={last_row['Close'] if last_row is not None else 'N/A'}")

    # Fetch info snapshots for SBUX and all peers
    peer_data = {}
    for sym in tickers:
        try:
            t = yf.Ticker(sym)
            info = t.info or {}
            hist = t.history(period="1y")
            last_close = float(hist["Close"].iloc[-1]) if len(hist) else info.get("currentPrice")
            last_date = hist.index[-1].strftime("%Y-%m-%d") if len(hist) else None
            peer_data[sym] = {
                "shortName": info.get("shortName"),
                "longName": info.get("longName"),
                "currency": info.get("currency"),
                "financialCurrency": info.get("financialCurrency"),
                "lastClose": last_close,
                "lastDate": last_date,
                "currentPrice": info.get("currentPrice"),
                "previousClose": info.get("previousClose"),
                "fiftyTwoWeekHigh": info.get("fiftyTwoWeekHigh"),
                "fiftyTwoWeekLow": info.get("fiftyTwoWeekLow"),
                "marketCap": info.get("marketCap"),
                "enterpriseValue": info.get("enterpriseValue"),
                "sharesOutstanding": info.get("sharesOutstanding"),
                "beta": info.get("beta"),
                "totalRevenue": info.get("totalRevenue"),
                "revenueGrowth": info.get("revenueGrowth"),
                "grossMargins": info.get("grossMargins"),
                "ebitda": info.get("ebitda"),
                "ebitdaMargins": info.get("ebitdaMargins"),
                "operatingMargins": info.get("operatingMargins"),
                "profitMargins": info.get("profitMargins"),
                "netIncomeToCommon": info.get("netIncomeToCommon"),
                "totalDebt": info.get("totalDebt"),
                "totalCash": info.get("totalCash"),
                "freeCashflow": info.get("freeCashflow"),
                "operatingCashflow": info.get("operatingCashflow"),
                "trailingPE": info.get("trailingPE"),
                "forwardPE": info.get("forwardPE"),
                "trailingEps": info.get("trailingEps"),
                "forwardEps": info.get("forwardEps"),
                "enterpriseToRevenue": info.get("enterpriseToRevenue"),
                "enterpriseToEbitda": info.get("enterpriseToEbitda"),
                "dividendYield": info.get("dividendYield"),
                "dividendRate": info.get("dividendRate"),
                "payoutRatio": info.get("payoutRatio"),
                "targetMeanPrice": info.get("targetMeanPrice"),
                "recommendationKey": info.get("recommendationKey"),
                "numberOfAnalystOpinions": info.get("numberOfAnalystOpinions"),
            }
            print(f"  {sym:6s}: px=${last_close:.2f} ({last_date}) | MktCap=${(info.get('marketCap') or 0)/1e9:.2f}B | Beta={info.get('beta')} | FwdPE={info.get('forwardPE')}")
        except Exception as e:
            print(f"  WARN peer {sym}: {e}")

    (DATA_DIR / "market_and_peers.json").write_text(json.dumps(peer_data, indent=2), encoding="utf-8")
    print("Done! Saved all filings and market_and_peers.json.")


if __name__ == "__main__":
    main()
