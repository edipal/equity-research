#!/usr/bin/env python3
"""Fetch primary SEC EDGAR filings and live yfinance market/peer data for CRL."""
from __future__ import annotations

import json
import os
import re
import time
import urllib.request
from pathlib import Path

from bs4 import BeautifulSoup
import yfinance as yf

CIK = "0001100682"
CIK_INT = "1100682"
UA = os.environ.get("SEC_EDGAR_USER_AGENT", "EquityResearchHarness research@example.com")
DATA_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/CRL/data")
DATA_DIR.mkdir(parents=True, exist_ok=True)


def fetch_url(url: str, dest: Path | None = None) -> bytes:
    req = urllib.request.Request(url, headers={"User-Agent": UA, "Accept-Encoding": "identity"})
    with urllib.request.urlopen(req, timeout=30) as resp:
        data = resp.read()
    if dest is not None:
        dest.write_bytes(data)
    time.sleep(0.15)
    return data


def html_to_text(html_bytes: bytes) -> str:
    soup = BeautifulSoup(html_bytes, "lxml")
    for tag in soup(["script", "style", "ix:header", "ix:hidden"]):
        tag.decompose()
    text = soup.get_text("\n")
    lines = [re.sub(r"\s+", " ", ln).strip() for ln in text.splitlines()]
    lines = [ln for ln in lines if ln]
    return "\n".join(lines)


def main() -> None:
    print("=== 1. Fetching SEC EDGAR submissions & companyfacts ===")
    sub_bytes = fetch_url(
        f"https://data.sec.gov/submissions/CIK{CIK}.json",
        DATA_DIR / "sec_submissions.json",
    )
    fetch_url(
        f"https://data.sec.gov/api/xbrl/companyfacts/CIK{CIK}.json",
        DATA_DIR / "sec_companyfacts.json",
    )
    subs = json.loads(sub_bytes.decode("utf-8"))
    recent = subs["filings"]["recent"]
    forms = recent["form"]
    dates = recent["filingDate"]
    report_dates = recent["reportDate"]
    accessions = recent["accessionNumber"]
    primary_docs = recent["primaryDocument"]
    descs = recent.get("primaryDocDescription", [""] * len(forms))

    print(f"Entity: {subs.get('name')} | SIC: {subs.get('sic')} ({subs.get('sicDescription')}) | FYE: {subs.get('fiscalYearEnd')}")
    print("\nRecent 10-K, 10-Q, DEF 14A, 8-K (2024-2026):")
    target_filings = []
    for i, form in enumerate(forms):
        fdate = dates[i]
        rdate = report_dates[i]
        acc = accessions[i]
        doc = primary_docs[i]
        if form in ("10-K", "10-Q", "DEF 14A", "8-K", "10-K/A") and fdate >= "2024-01-01":
            print(f"  {form:8s} | filed={fdate} | report={rdate} | acc={acc} | doc={doc}")
            target_filings.append((form, fdate, rdate, acc, doc))

    # Download key 10-K, 10-Q, DEF 14A, and 2025-2026 8-Ks
    downloaded = []
    for form, fdate, rdate, acc, doc in target_filings:
        acc_nodash = acc.replace("-", "")
        url = f"https://www.sec.gov/Archives/edgar/data/{CIK_INT}/{acc_nodash}/{doc}"
        should_dl = False
        fname = None
        if form == "10-K" and fdate >= "2024-01-01":
            yr = rdate[:4] if rdate else fdate[:4]
            fname = f"10K_FY{yr}"
            should_dl = True
        elif form == "10-Q" and fdate >= "2026-01-01":
            fname = f"10Q_{rdate}"
            should_dl = True
        elif form == "DEF 14A" and fdate >= "2026-01-01":
            fname = f"DEF14A_{fdate[:4]}"
            should_dl = True
        elif form == "8-K" and fdate >= "2025-05-01":
            fname = f"8K_{fdate.replace('-', '')}_{acc_nodash[-6:]}"
            should_dl = True

        if should_dl and fname:
            try:
                raw = fetch_url(url, DATA_DIR / f"{fname}.htm")
                txt = html_to_text(raw)
                (DATA_DIR / f"{fname}.txt").write_text(txt, encoding="utf-8")
                downloaded.append((form, fdate, fname, len(txt)))
                # Also check 8-K index for EX-99.1 press releases in 2025-2026
                if form == "8-K" and fdate >= "2025-05-01":
                    idx_url = f"https://www.sec.gov/Archives/edgar/data/{CIK_INT}/{acc_nodash}/index.json"
                    idx_bytes = fetch_url(idx_url)
                    idx_data = json.loads(idx_bytes.decode("utf-8"))
                    items = idx_data.get("directory", {}).get("item", [])
                    for it in items:
                        nm = it.get("name", "")
                        if re.search(r"(ex99|99[-_]?1|ex-?99|release|press)", nm, re.I) and nm.endswith((".htm", ".html")):
                            ex_url = f"https://www.sec.gov/Archives/edgar/data/{CIK_INT}/{acc_nodash}/{nm}"
                            ex_raw = fetch_url(ex_url, DATA_DIR / f"{fname}_{nm}")
                            ex_txt = html_to_text(ex_raw)
                            (DATA_DIR / f"{fname}_{nm}.txt").write_text(ex_txt, encoding="utf-8")
                            print(f"    -> Downloaded 8-K exhibit: {fname}_{nm} ({len(ex_txt)} chars)")
            except Exception as e:
                print(f"  WARN failed {fname}: {e}")

    print(f"\nDownloaded {len(downloaded)} filings.")

    print("\n=== 2. Fetching live yfinance Market & Peer Data ===")
    # Price histories (5Y + buffer)
    for sym, out_csv in [
        ("CRL", "crl_5y.csv"),
        ("^GSPC", "gspc_5y.csv"),
        ("SPY", "spy_5y.csv"),
        ("XLV", "xlv_5y.csv"),
        ("^TNX", "tnx_5y.csv"),
    ]:
        df = yf.download(sym, period="6y", interval="1d", auto_adjust=False, progress=False)
        df.to_csv(DATA_DIR / out_csv)
        print(f"  Saved {out_csv}: {len(df)} rows, last={df.index[-1] if len(df) else 'empty'}")

    # Detailed quote & fundamental snapshot for CRL + peers
    tickers = ["CRL", "IQV", "ICLR", "MEDP", "LH", "DGX", "TMO", "DHR", "WAT", "A", "CERT", "LONN.SW", "RVTY", "MTD"]
    market_data = {}
    for tk in tickers:
        try:
            t = yf.Ticker(tk)
            info = t.info or {}
            hist_1y = t.history(period="1y", auto_adjust=False)
            hist_5y = t.history(period="5y", interval="1mo", auto_adjust=False)
            last_close = float(hist_1y["Close"].iloc[-1]) if len(hist_1y) else info.get("regularMarketPrice")
            last_date = str(hist_1y.index[-1].date()) if len(hist_1y) else None
            hi_52w = float(hist_1y["High"].max()) if len(hist_1y) else info.get("fiftyTwoWeekHigh")
            lo_52w = float(hist_1y["Low"].min()) if len(hist_1y) else info.get("fiftyTwoWeekLow")
            market_data[tk] = {
                "shortName": info.get("shortName"),
                "longName": info.get("longName"),
                "currency": info.get("currency"),
                "exchange": info.get("exchange"),
                "last_close": last_close,
                "last_date": last_date,
                "previousClose": info.get("previousClose"),
                "regularMarketPrice": info.get("regularMarketPrice"),
                "52w_high": hi_52w,
                "52w_low": lo_52w,
                "marketCap": info.get("marketCap"),
                "enterpriseValue": info.get("enterpriseValue"),
                "sharesOutstanding": info.get("sharesOutstanding"),
                "impliedSharesOutstanding": info.get("impliedSharesOutstanding"),
                "beta": info.get("beta"),
                "totalRevenue": info.get("totalRevenue"),
                "ebitda": info.get("ebitda"),
                "totalDebt": info.get("totalDebt"),
                "totalCash": info.get("totalCash"),
                "trailingPE": info.get("trailingPE"),
                "forwardPE": info.get("forwardPE"),
                "trailingEps": info.get("trailingEps"),
                "forwardEps": info.get("forwardEps"),
                "enterpriseToRevenue": info.get("enterpriseToRevenue"),
                "enterpriseToEbitda": info.get("enterpriseToEbitda"),
                "grossMargins": info.get("grossMargins"),
                "ebitdaMargins": info.get("ebitdaMargins"),
                "operatingMargins": info.get("operatingMargins"),
                "revenueGrowth": info.get("revenueGrowth"),
                "targetMeanPrice": info.get("targetMeanPrice"),
                "targetHighPrice": info.get("targetHighPrice"),
                "targetLowPrice": info.get("targetLowPrice"),
                "numberOfAnalystOpinions": info.get("numberOfAnalystOpinions"),
                "recommendationKey": info.get("recommendationKey"),
                "dividendYield": info.get("dividendYield"),
                "5y_mo_rows": len(hist_5y),
            }
            print(f"  {tk:8s} | px={last_close} ({last_date}) | mcap={info.get('marketCap')} | EV/EBITDA={info.get('enterpriseToEbitda')} | fwdPE={info.get('forwardPE')}")
        except Exception as e:
            print(f"  WARN peer {tk}: {e}")

    # Also grab FX for CHF->USD if LONN.SW included
    try:
        chf = yf.Ticker("CHFUSD=X").history(period="5d")
        market_data["CHFUSD=X"] = {"last_close": float(chf["Close"].iloc[-1]), "last_date": str(chf.index[-1].date())}
    except Exception:
        pass

    # Also grab latest ^TNX close
    tnx = yf.Ticker("^TNX").history(period="1mo")
    market_data["^TNX"] = {
        "last_close": float(tnx["Close"].iloc[-1]),
        "last_date": str(tnx.index[-1].date()),
    }
    print(f"  ^TNX latest close: {market_data['^TNX']}")

    (DATA_DIR / "market_and_peers.json").write_text(json.dumps(market_data, indent=2), encoding="utf-8")
    print("\nDONE fetching CRL primary data.")


if __name__ == "__main__":
    main()
