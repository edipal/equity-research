#!/usr/bin/env python3
"""Fetch primary SEC EDGAR filings and live yfinance market/commodity/peer data for COP."""

import json
import os
import re
import time
from pathlib import Path
from urllib.request import Request, urlopen

import pandas as pd
import yfinance as yf

DATA_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/COP/data")
DATA_DIR.mkdir(parents=True, exist_ok=True)

CIK = "0001163165"
CIK_INT = "1163165"
UA = os.environ.get("SEC_EDGAR_USER_AGENT", "EquityResearchHarness research@example.com")
HEADERS = {"User-Agent": UA, "Accept-Encoding": "identity"}


def fetch_url(url: str) -> bytes:
    req = Request(url, headers=HEADERS)
    with urlopen(req, timeout=45) as resp:
        return resp.read()


def html_to_text(raw: bytes) -> str:
    text = raw.decode("utf-8", errors="ignore")
    text = re.sub(r"(?is)<script.*?>.*?</script>", " ", text)
    text = re.sub(r"(?is)<style.*?>.*?</style>", " ", text)
    text = re.sub(r"(?i)<br\s*/?>|</p>|</tr>|</div>|</h[1-6]>|</li>", "\n", text)
    text = re.sub(r"(?i)</td>|</th>", " | ", text)
    text = re.sub(r"<[^>]+>", " ", text)
    import html as html_lib
    text = html_lib.unescape(text)
    lines = [re.sub(r"[ \t]+", " ", ln).strip() for ln in text.splitlines()]
    lines = [ln for ln in lines if ln]
    return "\n".join(lines)


def fetch_sec_data():
    print("Fetching SEC submissions & companyfacts for CIK", CIK)
    sub_url = f"https://data.sec.gov/submissions/CIK{CIK}.json"
    cf_url = f"https://data.sec.gov/api/xbrl/companyfacts/CIK{CIK}.json"

    sub_bytes = fetch_url(sub_url)
    (DATA_DIR / "sec_submissions.json").write_bytes(sub_bytes)
    time.sleep(0.25)

    cf_bytes = fetch_url(cf_url)
    (DATA_DIR / "sec_companyfacts.json").write_bytes(cf_bytes)
    time.sleep(0.25)

    subs = json.loads(sub_bytes)
    recent = subs["filings"]["recent"]
    forms = recent["form"]
    dates = recent["filingDate"]
    accns = recent["accessionNumber"]
    docs = recent["primaryDocument"]
    descs = recent.get("primaryDocDescription", [""] * len(forms))
    report_dates = recent.get("reportDate", [""] * len(forms))

    print("Recent 2025-2026 filings:")
    filing_urls = {}
    targets = []
    for i, (f, dt, acc, doc, rdt) in enumerate(zip(forms, dates, accns, docs, report_dates)):
        if dt >= "2025-01-01" and f in ("10-K", "10-Q", "DEF 14A", "8-K"):
            print(f"  {dt} | {f:7s} | rpt={rdt:10s} | {acc} | {doc}")
            targets.append((f, dt, rdt, acc, doc))

    # Download key filings: latest 10-K, FY2024 10-K if needed, Q1/Q2/Q3 2026 10-Qs, 2026 DEF 14A, and key 2026 8-Ks
    downloaded = {}
    for f, dt, rdt, acc, doc in targets:
        acc_clean = acc.replace("-", "")
        url = f"https://www.sec.gov/Archives/edgar/data/{CIK_INT}/{acc_clean}/{doc}"
        key = None
        if f == "10-K" and dt >= "2026-01-01" and "fy2025_10k" not in downloaded:
            key = "fy2025_10k"
        elif f == "10-Q" and rdt.startswith("2026-09") and "q3_2026_10q" not in downloaded:
            key = "q3_2026_10q"
        elif f == "10-Q" and rdt.startswith("2026-06") and "q2_2026_10q" not in downloaded:
            key = "q2_2026_10q"
        elif f == "10-Q" and rdt.startswith("2026-03") and "q1_2026_10q" not in downloaded:
            key = "q1_2026_10q"
        elif f == "DEF 14A" and dt >= "2026-01-01" and "def14a_2026" not in downloaded:
            key = "def14a_2026"
        elif f == "8-K" and dt >= "2026-01-01":
            key = f"8k_{dt.replace('-', '')}_{acc_clean[-6:]}"

        if key:
            try:
                raw = fetch_url(url)
                txt = html_to_text(raw)
                (DATA_DIR / f"{key}.txt").write_text(txt, encoding="utf-8")
                downloaded[key] = {"form": f, "filing_date": dt, "report_date": rdt, "accession": acc, "url": url, "chars": len(txt)}
                print(f"    -> Saved {key}.txt ({len(txt):,} chars)")
                time.sleep(0.25)

                # For 8-Ks in 2026, check index.json for Exhibit 99.1 (earnings releases)
                if f == "8-K" and ("2.02" in txt or "Earnings" in txt or "Quarterly" in txt or "Dividend" in txt or "Guidance" in txt or "99.1" in txt or "Exhibit 99" in txt):
                    idx_url = f"https://www.sec.gov/Archives/edgar/data/{CIK_INT}/{acc_clean}/index.json"
                    try:
                        idx_data = json.loads(fetch_url(idx_url))
                        for item in idx_data.get("directory", {}).get("item", []):
                            name = item.get("name", "")
                            if ("99" in name.lower() or "ex99" in name.lower()) and name.lower().endswith((".htm", ".html")):
                                ex_url = f"https://www.sec.gov/Archives/edgar/data/{CIK_INT}/{acc_clean}/{name}"
                                ex_raw = fetch_url(ex_url)
                                ex_txt = html_to_text(ex_raw)
                                ex_key = f"{key}_ex_{name.replace('.htm', '').replace('.html', '')}"
                                (DATA_DIR / f"{ex_key}.txt").write_text(ex_txt, encoding="utf-8")
                                downloaded[ex_key] = {"form": "8-K EX", "filing_date": dt, "url": ex_url, "chars": len(ex_txt)}
                                print(f"       -> Saved exhibit {ex_key}.txt ({len(ex_txt):,} chars)")
                                time.sleep(0.2)
                    except Exception as e:
                        print(f"       (index.json skipped: {e})")
            except Exception as e:
                print(f"    !! Failed {key}: {e}")

    (DATA_DIR / "sec_filing_urls.json").write_text(json.dumps(downloaded, indent=2), encoding="utf-8")
    print("Saved sec_filing_urls.json")


def fetch_market_data():
    print("\nFetching yfinance market, benchmark, commodity, and peer data...")
    # Histories (5Y through 2026-11-30)
    hist_tickers = {
        "COP": "cop_history.csv",
        "^GSPC": "gspc_history.csv",
        "XLE": "xle_history.csv",
        "XOP": "xop_history.csv",
        "^TNX": "tnx_history.csv",
        "CL=F": "cl_f_history.csv",
        "BZ=F": "bz_f_history.csv",
        "NG=F": "ng_f_history.csv",
    }
    summary = {}
    for sym, fname in hist_tickers.items():
        t = yf.Ticker(sym)
        df = t.history(period="5y", auto_adjust=False)
        df.to_csv(DATA_DIR / fname)
        # Filter up to 2026-11-27 (last trading close before 2026-11-30)
        df_sub = df[df.index.strftime("%Y-%m-%d") <= "2026-11-28"]
        last_dt = df_sub.index[-1].strftime("%Y-%m-%d") if len(df_sub) else None
        last_close = float(df_sub["Close"].iloc[-1]) if len(df_sub) else None
        # 52W high/low (trailing 252 trading days)
        w52 = df_sub.tail(252)
        summary[sym] = {
            "last_date": last_dt,
            "last_close": last_close,
            "high_52w": float(w52["High"].max()) if len(w52) else None,
            "low_52w": float(w52["Low"].min()) if len(w52) else None,
            "rows": len(df),
        }
        print(f"  {sym:6s} | last={last_dt} close={last_close:.2f} | 52W={summary[sym]['low_52w']:.2f}-{summary[sym]['high_52w']:.2f}")

    # Peer group + COP detailed info
    peers = ["COP", "EOG", "FANG", "DVN", "OXY", "APA", "CTRA", "CNQ", "XOM", "CVX", "SHEL"]
    peer_data = {}
    for sym in peers:
        t = yf.Ticker(sym)
        info = t.info or {}
        hist = t.history(period="1mo", auto_adjust=False)
        hist_sub = hist[hist.index.strftime("%Y-%m-%d") <= "2026-11-28"]
        close_27 = float(hist_sub["Close"].iloc[-1]) if len(hist_sub) else info.get("currentPrice")
        close_dt = hist_sub.index[-1].strftime("%Y-%m-%d") if len(hist_sub) else None

        # Pull latest financials summary from yfinance for peers
        peer_data[sym] = {
            "ticker": sym,
            "shortName": info.get("shortName"),
            "longName": info.get("longName"),
            "currency": info.get("currency"),
            "financialCurrency": info.get("financialCurrency"),
            "close_date": close_dt,
            "close_price": close_27,
            "currentPrice": info.get("currentPrice"),
            "previousClose": info.get("previousClose"),
            "fiftyTwoWeekLow": info.get("fiftyTwoWeekLow"),
            "fiftyTwoWeekHigh": info.get("fiftyTwoWeekHigh"),
            "marketCap": info.get("marketCap"),
            "enterpriseValue": info.get("enterpriseValue"),
            "sharesOutstanding": info.get("sharesOutstanding"),
            "beta": info.get("beta"),
            "dividendRate": info.get("dividendRate"),
            "dividendYield": info.get("dividendYield"),
            "totalRevenue": info.get("totalRevenue"),
            "ebitda": info.get("ebitda"),
            "operatingCashflow": info.get("operatingCashflow"),
            "freeCashflow": info.get("freeCashflow"),
            "netIncomeToCommon": info.get("netIncomeToCommon"),
            "totalDebt": info.get("totalDebt"),
            "totalCash": info.get("totalCash"),
            "trailingPE": info.get("trailingPE"),
            "forwardPE": info.get("forwardPE"),
            "trailingEps": info.get("trailingEps"),
            "forwardEps": info.get("forwardEps"),
            "enterpriseToRevenue": info.get("enterpriseToRevenue"),
            "enterpriseToEbitda": info.get("enterpriseToEbitda"),
            "revenueGrowth": info.get("revenueGrowth"),
            "ebitdaMargins": info.get("ebitdaMargins"),
            "operatingMargins": info.get("operatingMargins"),
            "profitMargins": info.get("profitMargins"),
            "returnOnEquity": info.get("returnOnEquity"),
            "targetMeanPrice": info.get("targetMeanPrice"),
            "numberOfAnalystOpinions": info.get("numberOfAnalystOpinions"),
            "recommendationKey": info.get("recommendationKey"),
        }
        print(f"  PEER {sym:5s} | px={close_27:.2f} | mcap=${(info.get('marketCap') or 0)/1e9:.1f}B | ev=${(info.get('enterpriseValue') or 0)/1e9:.1f}B | ev/ebitda={info.get('enterpriseToEbitda')} | fwdPE={info.get('forwardPE')}")

    # Compute 5Y monthly beta for COP vs ^GSPC
    cop_df = pd.read_csv(DATA_DIR / "cop_history.csv", index_col=0, parse_dates=True)
    spx_df = pd.read_csv(DATA_DIR / "gspc_history.csv", index_col=0, parse_dates=True)
    cop_df.index = pd.to_datetime(cop_df.index, utc=True)
    spx_df.index = pd.to_datetime(spx_df.index, utc=True)
    cop_m = cop_df["Adj Close"].resample("ME").last().pct_change().dropna()
    spx_m = spx_df["Adj Close"].resample("ME").last().pct_change().dropna()
    joined = pd.concat([cop_m.rename("cop"), spx_m.rename("spx")], axis=1).dropna().tail(60)
    raw_beta = float(joined["cop"].cov(joined["spx"]) / joined["spx"].var())
    blume_beta = (2.0 / 3.0) * raw_beta + (1.0 / 3.0) * 1.0
    summary["cop_beta_5y_monthly"] = {
        "months": len(joined),
        "raw_beta": raw_beta,
        "blume_beta": blume_beta,
        "yf_beta": peer_data["COP"]["beta"],
    }
    print(f"\n  COP 5Y Monthly Raw Beta = {raw_beta:.4f} | Blume Adjusted Beta = {blume_beta:.4f} | yf beta = {peer_data['COP']['beta']}")

    out = {"benchmarks": summary, "peers": peer_data}
    (DATA_DIR / "market_peers_raw.json").write_text(json.dumps(out, indent=2), encoding="utf-8")
    print("Saved market_peers_raw.json")


if __name__ == "__main__":
    fetch_sec_data()
    fetch_market_data()
