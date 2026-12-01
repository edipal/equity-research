#!/usr/bin/env python3
"""Fetch live SEC EDGAR filings and yfinance market/peer data for RCL (CIK 0000884887)."""

import json
import os
import re
import time
from pathlib import Path
from urllib.request import Request, urlopen
from bs4 import BeautifulSoup
import yfinance as yf
import pandas as pd

DATA_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/RCL/data")
DATA_DIR.mkdir(parents=True, exist_ok=True)

CIK = "0000884887"
CIK_INT = str(int(CIK))
UA = os.environ.get("SEC_EDGAR_USER_AGENT", "EquityResearchHarness research@example.com")
HEADERS = {"User-Agent": UA, "Accept-Encoding": "gzip, deflate"}


def fetch_url(url: str, binary: bool = False) -> bytes | str:
    req = Request(url, headers={"User-Agent": UA})
    with urlopen(req, timeout=30) as resp:
        raw = resp.read()
    time.sleep(0.15)
    return raw if binary else raw.decode("utf-8", errors="replace")


def html_to_clean_text(html_str: str) -> str:
    soup = BeautifulSoup(html_str, "lxml")
    for tag in soup(["script", "style"]):
        tag.decompose()
    text = soup.get_text("\n")
    lines = [re.sub(r"\s+", " ", ln).strip() for ln in text.splitlines()]
    return "\n".join(ln for ln in lines if ln)


def main():
    print("1. Fetching SEC EDGAR submissions & companyfacts for CIK", CIK)
    sub_url = f"https://data.sec.gov/submissions/CIK{CIK}.json"
    sub_raw = fetch_url(sub_url)
    (DATA_DIR / f"CIK{CIK}_submissions.json").write_text(sub_raw)
    sub = json.loads(sub_raw)
    print(f"   Entity: {sub.get('name')} | FYE: {sub.get('fiscalYearEnd')} | SIC: {sub.get('sic')} {sub.get('sicDescription')}")

    cf_url = f"https://data.sec.gov/api/xbrl/companyfacts/CIK{CIK}.json"
    cf_raw = fetch_url(cf_url)
    (DATA_DIR / f"CIK{CIK}_companyfacts.json").write_text(cf_raw)
    print(f"   Saved companyfacts ({len(cf_raw):,} bytes)")

    recent = sub["filings"]["recent"]
    forms = recent["form"]
    dates = recent["filingDate"]
    reports = recent["reportDate"]
    accs = recent["accessionNumber"]
    docs = recent["primaryDocument"]
    descs = recent["primaryDocDescription"]

    print("\n   Recent Filings (10-K, 10-Q, DEF 14A, 8-K since 2025-01-01):")
    targets = []
    seen_10k = 0
    seen_10q = 0
    seen_def14a = 0
    seen_8k = 0
    for i, form in enumerate(forms):
        fdate = dates[i]
        rdate = reports[i]
        acc = accs[i]
        doc = docs[i]
        if form == "10-K" and seen_10k < 3:
            seen_10k += 1
            targets.append((f"10k_{rdate[:4]}", form, fdate, rdate, acc, doc))
        elif form == "10-Q" and fdate >= "2025-01-01" and seen_10q < 6:
            seen_10q += 1
            targets.append((f"10q_{rdate}", form, fdate, rdate, acc, doc))
        elif form == "DEF 14A" and seen_def14a < 2:
            seen_def14a += 1
            targets.append((f"def14a_{fdate[:4]}", form, fdate, rdate, acc, doc))
        elif form == "8-K" and fdate >= "2025-07-01" and seen_8k < 20:
            seen_8k += 1
            targets.append((f"8k_{fdate}_{seen_8k}", form, fdate, rdate, acc, doc))

    filing_log = []
    for tag, form, fdate, rdate, acc, doc in targets:
        acc_nodash = acc.replace("-", "")
        url = f"https://www.sec.gov/Archives/edgar/data/{CIK_INT}/{acc_nodash}/{doc}"
        print(f"   - {form:8s} | filed {fdate} | period {rdate} | {doc}")
        filing_log.append({
            "tag": tag, "form": form, "filingDate": fdate, "reportDate": rdate,
            "accession": acc, "primaryDoc": doc, "url": url
        })
        # Download 10-Ks, 2026 10-Qs, latest DEF 14A, and 2026 8-Ks (plus index for 8-Ks to grab earnings exhibits!)
        if form in ("10-K", "DEF 14A") or (form == "10-Q" and fdate >= "2026-01-01"):
            html = fetch_url(url)
            (DATA_DIR / f"{tag}.htm").write_text(html)
            txt = html_to_clean_text(html)
            (DATA_DIR / f"{tag}.txt").write_text(txt)
            print(f"     Saved {tag}.txt ({len(txt):,} chars)")
        elif form == "8-K" and fdate >= "2026-01-01":
            idx_url = f"https://www.sec.gov/Archives/edgar/data/{CIK_INT}/{acc_nodash}/index.json"
            try:
                idx_raw = fetch_url(idx_url)
                idx = json.loads(idx_raw)
                items = idx.get("directory", {}).get("item", [])
                ex_names = [it["name"] for it in items if it["name"].endswith((".htm", ".html")) and not it["name"].startswith("R")]
                filing_log[-1]["exhibits"] = ex_names
                # Download primary and any ex99 / earnings exhibits
                for ename in ex_names:
                    if ename == doc or "99" in ename.lower() or "earn" in ename.lower() or "press" in ename.lower() or "release" in ename.lower():
                        eurl = f"https://www.sec.gov/Archives/edgar/data/{CIK_INT}/{acc_nodash}/{ename}"
                        ehtml = fetch_url(eurl)
                        etxt = html_to_clean_text(ehtml)
                        safe = re.sub(r"[^a-zA-Z0-9._-]", "_", ename)
                        (DATA_DIR / f"{tag}_{safe}.txt").write_text(etxt)
                        print(f"     Saved 8-K exhibit {tag}_{safe}.txt ({len(etxt):,} chars)")
            except Exception as e:
                print(f"     Warn 8-K index {tag}: {e}")

    (DATA_DIR / "sec_filing_log.json").write_text(json.dumps(filing_log, indent=2))

    print("\n2. Fetching live yfinance market data (RCL, ^GSPC, ^TNX, and peers)...")
    tickers = ["RCL", "CCL", "NCLH", "VIK", "MAR", "HLT", "H", "BKNG", "EXPE", "ABNB", "DIS"]
    market = {}
    for tk in tickers:
        try:
            t = yf.Ticker(tk)
            info = t.info
            hist = t.history(period="5y", auto_adjust=False)
            if tk == "RCL":
                hist.to_csv(DATA_DIR / "rcl_price_history_5y.csv")
            last_close = float(hist["Close"].iloc[-1]) if len(hist) else None
            last_date = str(hist.index[-1].date()) if len(hist) else None
            h52 = float(hist["High"].tail(252).max()) if len(hist) else None
            l52 = float(hist["Low"].tail(252).min()) if len(hist) else None
            market[tk] = {
                "shortName": info.get("shortName"),
                "longName": info.get("longName"),
                "sector": info.get("sector"),
                "industry": info.get("industry"),
                "currency": info.get("currency"),
                "lastClose": last_close,
                "lastDate": last_date,
                "currentPrice": info.get("currentPrice") or info.get("regularMarketPrice"),
                "fiftyTwoWeekHigh": info.get("fiftyTwoWeekHigh") or h52,
                "fiftyTwoWeekLow": info.get("fiftyTwoWeekLow") or l52,
                "marketCap": info.get("marketCap"),
                "enterpriseValue": info.get("enterpriseValue"),
                "sharesOutstanding": info.get("sharesOutstanding"),
                "beta": info.get("beta"),
                "trailingPE": info.get("trailingPE"),
                "forwardPE": info.get("forwardPE"),
                "enterpriseToRevenue": info.get("enterpriseToRevenue"),
                "enterpriseToEbitda": info.get("enterpriseToEbitda"),
                "totalRevenue": info.get("totalRevenue"),
                "ebitda": info.get("ebitda"),
                "netIncomeToCommon": info.get("netIncomeToCommon"),
                "totalDebt": info.get("totalDebt"),
                "totalCash": info.get("totalCash"),
                "freeCashflow": info.get("freeCashflow"),
                "operatingCashflow": info.get("operatingCashflow"),
                "revenueGrowth": info.get("revenueGrowth"),
                "grossMargins": info.get("grossMargins"),
                "ebitdaMargins": info.get("ebitdaMargins"),
                "operatingMargins": info.get("operatingMargins"),
                "dividendRate": info.get("dividendRate"),
                "dividendYield": info.get("dividendYield"),
                "trailingEps": info.get("trailingEps"),
                "forwardEps": info.get("forwardEps"),
                "targetMeanPrice": info.get("targetMeanPrice"),
                "numberOfAnalystOpinions": info.get("numberOfAnalystOpinions"),
                "recommendationKey": info.get("recommendationKey"),
            }
            print(f"   {tk:5s}: Close=${last_close:.2f} ({last_date}) | MCap=${(info.get('marketCap') or 0)/1e9:.2f}B | Beta={info.get('beta')} | FwdPE={info.get('forwardPE')} | EV/EBITDA={info.get('enterpriseToEbitda')}")
        except Exception as e:
            print(f"   ERROR {tk}: {e}")

    # Benchmark ^GSPC & ^TNX
    gspc = yf.Ticker("^GSPC").history(period="5y", auto_adjust=False)
    gspc.to_csv(DATA_DIR / "gspc_price_history_5y.csv")
    tnx = yf.Ticker("^TNX").history(period="1y", auto_adjust=False)
    tnx.to_csv(DATA_DIR / "tnx_history_1y.csv")
    rf_val = float(tnx["Close"].iloc[-1]) / 100.0
    rf_date = str(tnx.index[-1].date())
    print(f"   ^TNX (10Y UST): {rf_val*100:.2f}% as of {rf_date}")

    # Compute 5Y monthly OLS beta for RCL vs ^GSPC
    rcl_m = pd.read_csv(DATA_DIR / "rcl_price_history_5y.csv", index_col=0, parse_dates=True)["Close"].resample("ME").last().pct_change().dropna()
    spx_m = pd.read_csv(DATA_DIR / "gspc_price_history_5y.csv", index_col=0, parse_dates=True)["Close"].resample("ME").last().pct_change().dropna()
    aligned = pd.concat([rcl_m, spx_m], axis=1, join="inner").dropna()
    aligned.columns = ["RCL", "SPX"]
    cov = aligned["RCL"].cov(aligned["SPX"])
    var = aligned["SPX"].var()
    raw_beta_5y = float(cov / var)
    blume_beta_5y = (2.0 / 3.0) * raw_beta_5y + (1.0 / 3.0) * 1.0
    # Also 3Y weekly beta
    rcl_w = pd.read_csv(DATA_DIR / "rcl_price_history_5y.csv", index_col=0, parse_dates=True)["Close"].tail(756).resample("W-FRI").last().pct_change().dropna()
    spx_w = pd.read_csv(DATA_DIR / "gspc_price_history_5y.csv", index_col=0, parse_dates=True)["Close"].tail(756).resample("W-FRI").last().pct_change().dropna()
    aligned_w = pd.concat([rcl_w, spx_w], axis=1, join="inner").dropna()
    aligned_w.columns = ["RCL", "SPX"]
    raw_beta_3y = float(aligned_w["RCL"].cov(aligned_w["SPX"]) / aligned_w["SPX"].var())
    blume_beta_3y = (2.0 / 3.0) * raw_beta_3y + (1.0 / 3.0) * 1.0

    meta = {
        "as_of_market_close": market["RCL"]["lastDate"],
        "report_date": "2026-11-30",
        "rf_10y_ust": rf_val,
        "rf_date": rf_date,
        "raw_beta_5y_monthly": round(raw_beta_5y, 4),
        "blume_beta_5y_monthly": round(blume_beta_5y, 4),
        "raw_beta_3y_weekly": round(raw_beta_3y, 4),
        "blume_beta_3y_weekly": round(blume_beta_3y, 4),
        "yfinance_beta": market["RCL"]["beta"],
        "peers": market,
    }
    (DATA_DIR / "market_data_peers.json").write_text(json.dumps(meta, indent=2))
    print(f"   OLS 5Y Monthly Beta: raw={raw_beta_5y:.3f}, Blume={blume_beta_5y:.3f} | 3Y Weekly: raw={raw_beta_3y:.3f}, Blume={blume_beta_3y:.3f}")
    print("DONE!")


if __name__ == "__main__":
    main()
