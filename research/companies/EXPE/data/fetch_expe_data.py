#!/usr/bin/env python3
"""Fetch SEC EDGAR submissions, companyfacts, key filings, and live yfinance market data for EXPE and peers."""

import json
import time
import urllib.request
from pathlib import Path
import yfinance as yf
import pandas as pd

OUT_DIR = Path("research/companies/EXPE/data")
OUT_DIR.mkdir(parents=True, exist_ok=True)
HEADERS = {"User-Agent": "EquityResearchHarness research@example.com", "Accept": "application/json"}
CIK = "0001324424"
CIK_INT = str(int(CIK))


def fetch_url(url: str, dest: Path) -> bytes:
    req = urllib.request.Request(url, headers=HEADERS)
    with urllib.request.urlopen(req, timeout=45) as resp:
        raw = resp.read()
    dest.write_bytes(raw)
    return raw


def main():
    print("=== 1. Fetching SEC EDGAR Submissions & CompanyFacts ===")
    sub_bytes = fetch_url(
        f"https://data.sec.gov/submissions/CIK{CIK}.json",
        OUT_DIR / "sec_submissions.json",
    )
    cf_bytes = fetch_url(
        f"https://data.sec.gov/api/xbrl/companyfacts/CIK{CIK}.json",
        OUT_DIR / "sec_companyfacts.json",
    )
    print(f"Saved sec_submissions.json ({len(sub_bytes):,} B), sec_companyfacts.json ({len(cf_bytes):,} B)")

    sub = json.loads(sub_bytes)
    print(
        f"Entity: {sub.get('name')} | CIK: {sub.get('cik')} | FYE: {sub.get('fiscalYearEnd')} "
        f"| SIC: {sub.get('sic')} ({sub.get('sicDescription')})"
    )

    rec = sub["filings"]["recent"]
    filings_log = []
    target_downloads = []

    print("\nRecent 10-K / 10-Q / DEF 14A / 8-K:")
    cnt = 0
    for i, form in enumerate(rec["form"]):
        fdate = rec["filingDate"][i]
        rdate = rec["reportDate"][i]
        acc = rec["accessionNumber"][i]
        doc = rec["primaryDocument"][i]
        desc = rec["primaryDocDescription"][i] if "primaryDocDescription" in rec else ""
        if form in ("10-K", "10-Q", "DEF 14A", "8-K"):
            if cnt < 45:
                print(f"  {form:8s} filed={fdate} report={rdate} acc={acc} doc={doc}")
                cnt += 1
            filings_log.append(
                {
                    "form": form,
                    "filingDate": fdate,
                    "reportDate": rdate,
                    "accessionNumber": acc,
                    "primaryDocument": doc,
                    "description": desc,
                }
            )
            acc_nodash = acc.replace("-", "")
            url = f"https://www.sec.gov/Archives/edgar/data/{CIK_INT}/{acc_nodash}/{doc}"
            # Download FY2025, FY2024, FY2023 10-K, Q1-Q3 2026 10-Q, 2026 DEF 14A
            if form == "10-K" and rdate[:4] in ("2025", "2024", "2023"):
                target_downloads.append((f"fy{rdate[:4]}_10k.htm", url))
            elif form == "10-Q" and rdate[:4] == "2026":
                q_map = {"03": "q1", "06": "q2", "09": "q3"}
                q = q_map.get(rdate[5:7], rdate)
                target_downloads.append((f"{q}_2026_10q.htm", url))
            elif form == "DEF 14A" and fdate[:4] == "2026":
                target_downloads.append(("def14a_2026.htm", url))

    (OUT_DIR / "sec_filings_index.json").write_text(json.dumps(filings_log[:100], indent=2))

    # Deduplicate downloads
    seen = set()
    for fname, url in target_downloads:
        if fname in seen:
            continue
        seen.add(fname)
        try:
            time.sleep(0.2)
            raw = fetch_url(url, OUT_DIR / fname)
            print(f"Downloaded {fname}: {len(raw):,} B from {url}")
        except Exception as e:
            print(f"WARN: failed {fname}: {e}")

    print("\n=== 2. Fetching Live yfinance Market & Peer Data ===")
    tickers = ["EXPE", "BKNG", "ABNB", "TCOM", "TRIP", "MMYT", "UBER", "DASH", "MAR", "HLT", "TRVG", "^TNX", "^GSPC"]
    market_data = {}
    for t in tickers:
        tk = yf.Ticker(t)
        info = tk.info or {}
        hist = tk.history(period="5y", interval="1d")
        if t == "EXPE" and len(hist):
            hist.to_csv(OUT_DIR / "expe_price_history_5y.csv")
        elif t == "^GSPC" and len(hist):
            hist.to_csv(OUT_DIR / "sp500_price_history_5y.csv")

        last_date = str(hist.index[-1].date()) if len(hist) else None
        last_close = float(hist["Close"].iloc[-1]) if len(hist) else None
        # Close on or before 2026-11-27
        if len(hist):
            hist_idx_dates = hist.index.tz_localize(None) if hist.index.tz is not None else hist.index
            sub_h = hist[hist_idx_dates <= pd.Timestamp("2026-11-27")]
            d27 = str(sub_h.index[-1].date()) if len(sub_h) else last_date
            c27 = float(sub_h["Close"].iloc[-1]) if len(sub_h) else last_close
            # 52W range ending at latest date
            sub_52w = hist.iloc[-252:] if len(hist) >= 252 else hist
            hi52 = float(sub_52w["High"].max())
            lo52 = float(sub_52w["Low"].min())
        else:
            d27, c27, hi52, lo52 = None, None, None, None

        market_data[t] = {
            "shortName": info.get("shortName"),
            "longName": info.get("longName"),
            "currency": info.get("currency"),
            "financialCurrency": info.get("financialCurrency"),
            "last_date": last_date,
            "last_close": last_close,
            "close_2026_11_27_date": d27,
            "close_2026_11_27": c27,
            "fiftyTwoWeekHigh_info": info.get("fiftyTwoWeekHigh"),
            "fiftyTwoWeekLow_info": info.get("fiftyTwoWeekLow"),
            "fiftyTwoWeekHigh_hist": hi52,
            "fiftyTwoWeekLow_hist": lo52,
            "marketCap": info.get("marketCap"),
            "enterpriseValue": info.get("enterpriseValue"),
            "sharesOutstanding": info.get("sharesOutstanding"),
            "impliedSharesOutstanding": info.get("impliedSharesOutstanding"),
            "floatShares": info.get("floatShares"),
            "beta": info.get("beta"),
            "trailingPE": info.get("trailingPE"),
            "forwardPE": info.get("forwardPE"),
            "trailingEps": info.get("trailingEps"),
            "forwardEps": info.get("forwardEps"),
            "totalRevenue": info.get("totalRevenue"),
            "ebitda": info.get("ebitda"),
            "totalDebt": info.get("totalDebt"),
            "totalCash": info.get("totalCash"),
            "freeCashflow": info.get("freeCashflow"),
            "operatingCashflow": info.get("operatingCashflow"),
            "revenueGrowth": info.get("revenueGrowth"),
            "grossMargins": info.get("grossMargins"),
            "ebitdaMargins": info.get("ebitdaMargins"),
            "operatingMargins": info.get("operatingMargins"),
            "profitMargins": info.get("profitMargins"),
            "dividendRate": info.get("dividendRate"),
            "dividendYield": info.get("dividendYield"),
            "targetMeanPrice": info.get("targetMeanPrice"),
            "targetHighPrice": info.get("targetHighPrice"),
            "targetLowPrice": info.get("targetLowPrice"),
            "numberOfAnalystOpinions": info.get("numberOfAnalystOpinions"),
            "recommendationKey": info.get("recommendationKey"),
            "enterpriseToRevenue": info.get("enterpriseToRevenue"),
            "enterpriseToEbitda": info.get("enterpriseToEbitda"),
        }
        print(
            f"  {t:6s}: last={last_close} ({last_date}) | 11/27={c27} ({d27}) | "
            f"MCap={info.get('marketCap')} | Beta={info.get('beta')} | FwdPE={info.get('forwardPE')} | Div={info.get('dividendRate')}"
        )

    (OUT_DIR / "yfinance_market_snapshot.json").write_text(json.dumps(market_data, indent=2))
    print("Saved yfinance_market_snapshot.json")


if __name__ == "__main__":
    main()
