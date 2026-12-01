#!/usr/bin/env python3
"""Fetch primary SEC EDGAR filings and live yfinance market/peer data for NIKE, Inc. (NKE)."""

from __future__ import annotations

import json
import os
import re
import time
from datetime import datetime
from pathlib import Path
from urllib.request import Request, urlopen

from bs4 import BeautifulSoup
import yfinance as yf

CIK_INT = 320187
CIK_PAD = f"{CIK_INT:010d}"
USER_AGENT = os.environ.get("SEC_EDGAR_USER_AGENT", "EquityResearchHarness research@example.com")
DATA_DIR = Path("research/companies/NKE/data")
DATA_DIR.mkdir(parents=True, exist_ok=True)


def sec_get(url: str) -> bytes:
    req = Request(url, headers={"User-Agent": USER_AGENT, "Accept-Encoding": "identity"})
    with urlopen(req, timeout=30) as resp:
        return resp.read()


def html_to_text(html_bytes: bytes) -> str:
    soup = BeautifulSoup(html_bytes, "html.parser")
    for tag in soup(["script", "style"]):
        tag.decompose()
    text = soup.get_text("\n")
    lines = [re.sub(r"\s+", " ", ln).strip() for ln in text.splitlines()]
    return "\n".join(ln for ln in lines if ln)


def fetch_sec_data() -> dict:
    print("Fetching SEC submissions & companyfacts for CIK", CIK_PAD)
    sub_url = f"https://data.sec.gov/submissions/CIK{CIK_PAD}.json"
    sub_bytes = sec_get(sub_url)
    (DATA_DIR / "sec_submissions.json").write_bytes(sub_bytes)
    sub = json.loads(sub_bytes)
    time.sleep(0.2)

    cf_url = f"https://data.sec.gov/api/xbrl/companyfacts/CIK{CIK_PAD}.json"
    cf_bytes = sec_get(cf_url)
    (DATA_DIR / "sec_companyfacts.json").write_bytes(cf_bytes)
    print(f"Saved sec_companyfacts.json ({len(cf_bytes):,} bytes)")
    time.sleep(0.2)

    recent = sub["filings"]["recent"]
    forms = recent["form"]
    dates = recent["filingDate"]
    reports = recent["reportDate"]
    accs = recent["accessionNumber"]
    docs = recent["primaryDocument"]

    downloaded = []
    counts = {"10-K": 0, "10-Q": 0, "DEF 14A": 0, "8-K": 0}
    limits = {"10-K": 3, "10-Q": 4, "DEF 14A": 2, "8-K": 10}

    for i, form in enumerate(forms):
        if form not in limits or counts[form] >= limits[form]:
            continue
        fdate = dates[i]
        rdate = reports[i] or fdate
        if form == "8-K" and fdate < "2025-06-01":
            continue
        acc = accs[i]
        acc_nodash = acc.replace("-", "")
        doc = docs[i]
        url = f"https://www.sec.gov/Archives/edgar/data/{CIK_INT}/{acc_nodash}/{doc}"
        clean_form = form.replace(" ", "").replace("-", "")
        tag = f"{clean_form}_{rdate.replace('-', '')}"
        if form == "8-K":
            tag = f"8K_{fdate.replace('-', '')}_{acc_nodash[-6:]}"
        try:
            raw = sec_get(url)
            (DATA_DIR / f"{tag}.htm").write_bytes(raw)
            txt = html_to_text(raw)
            (DATA_DIR / f"{tag}.txt").write_text(txt, encoding="utf-8")
            downloaded.append({
                "form": form,
                "filing_date": fdate,
                "report_date": rdate,
                "accession": acc,
                "url": url,
                "file": f"{tag}.txt",
                "chars": len(txt),
            })
            print(f"  Downloaded {form} filed {fdate} (period {rdate}) -> {tag}.txt ({len(txt):,} chars)")
            counts[form] += 1
            time.sleep(0.15)

            # For recent 8-Ks, also check index for Exhibit 99.1 (earnings releases)
            if form == "8-K":
                idx_url = f"https://www.sec.gov/Archives/edgar/data/{CIK_INT}/{acc_nodash}/index.json"
                try:
                    idx_data = json.loads(sec_get(idx_url))
                    for item in idx_data.get("directory", {}).get("item", []):
                        nm = item.get("name", "")
                        if re.search(r"(99|ex99|release|earn)", nm, re.I) and nm.endswith((".htm", ".html")):
                            ex_url = f"https://www.sec.gov/Archives/edgar/data/{CIK_INT}/{acc_nodash}/{nm}"
                            ex_raw = sec_get(ex_url)
                            ex_txt = html_to_text(ex_raw)
                            ex_tag = f"{tag}_{nm.replace('/', '_')}"
                            (DATA_DIR / f"{ex_tag}.txt").write_text(ex_txt, encoding="utf-8")
                            downloaded.append({
                                "form": "8-K Ex",
                                "filing_date": fdate,
                                "report_date": rdate,
                                "accession": acc,
                                "url": ex_url,
                                "file": f"{ex_tag}.txt",
                                "chars": len(ex_txt),
                            })
                            print(f"    Downloaded 8-K exhibit {nm} ({len(ex_txt):,} chars)")
                            time.sleep(0.15)
                except Exception as exc:
                    print(f"    (Skipped 8-K index check for {acc}: {exc})")
        except Exception as exc:
            print(f"  Error downloading {form} {fdate}: {exc}")

    (DATA_DIR / "sec_filings_index.json").write_text(json.dumps(downloaded, indent=2), encoding="utf-8")
    return {"entity": sub.get("name"), "cik": CIK_PAD, "fy_end": sub.get("fiscalYearEnd"), "downloaded": downloaded}


def fetch_market_data() -> dict:
    print("Fetching yfinance market data for NKE, benchmarks, FX, and peers...")
    out: dict = {"fetched_at": datetime.utcnow().isoformat() + "Z", "market_anchor": "2026-11-27"}

    # NKE 5Y history and info
    nke = yf.Ticker("NKE")
    hist = nke.history(period="5y", auto_adjust=False)
    hist.to_csv(DATA_DIR / "nke_history_5y.csv")
    info = nke.info or {}

    # Slice up to 2026-11-27
    hist_idx = hist.copy()
    hist_idx.index = hist_idx.index.tz_localize(None)
    h_anchor = hist_idx.loc[: "2026-11-27"]
    last_row = h_anchor.iloc[-1]
    last_date = str(h_anchor.index[-1].date())
    h_52w = h_anchor.tail(252)

    out["NKE"] = {
        "ticker": "NKE",
        "last_date": last_date,
        "close": float(last_row["Close"]),
        "high_52w": float(h_52w["High"].max()),
        "low_52w": float(h_52w["Low"].min()),
        "avg_vol_3m": float(h_anchor.tail(63)["Volume"].mean()),
        "marketCap": info.get("marketCap"),
        "enterpriseValue": info.get("enterpriseValue"),
        "sharesOutstanding": info.get("sharesOutstanding"),
        "impliedSharesOutstanding": info.get("impliedSharesOutstanding"),
        "beta": info.get("beta"),
        "dividendRate": info.get("dividendRate"),
        "dividendYield": info.get("dividendYield"),
        "trailingPE": info.get("trailingPE"),
        "forwardPE": info.get("forwardPE"),
        "forwardEps": info.get("forwardEps"),
        "trailingEps": info.get("trailingEps"),
        "targetMeanPrice": info.get("targetMeanPrice"),
        "targetHighPrice": info.get("targetHighPrice"),
        "targetLowPrice": info.get("targetLowPrice"),
        "numberOfAnalystOpinions": info.get("numberOfAnalystOpinions"),
        "recommendationKey": info.get("recommendationKey"),
        "52WeekChange": info.get("52WeekChange"),
    }

    # Benchmarks & 10Y Treasury
    for sym, fname in [("^GSPC", "sp500_5y.csv"), ("SPY", "spy_5y.csv"), ("XLY", "xly_5y.csv"), ("^TNX", "tnx_5y.csv")]:
        try:
            df = yf.Ticker(sym).history(period="5y", auto_adjust=False)
            df.to_csv(DATA_DIR / fname)
            df_n = df.copy()
            df_n.index = df_n.index.tz_localize(None)
            df_a = df_n.loc[: "2026-11-27"]
            if len(df_a):
                out[sym] = {
                    "last_date": str(df_a.index[-1].date()),
                    "close": float(df_a.iloc[-1]["Close"]),
                }
        except Exception as exc:
            out[sym] = {"error": str(exc)}

    # FX Rates
    fx_pairs = ["EURUSD=X", "HKDUSD=X", "JPY=X", "USDHKD=X", "GBPUSD=X"]
    out["fx"] = {}
    for fx in fx_pairs:
        try:
            df = yf.Ticker(fx).history(period="1mo")
            df.index = df.index.tz_localize(None)
            df_a = df.loc[: "2026-11-27"]
            if len(df_a):
                out["fx"][fx] = {
                    "last_date": str(df_a.index[-1].date()),
                    "close": float(df_a.iloc[-1]["Close"]),
                }
        except Exception as exc:
            out["fx"][fx] = {"error": str(exc)}

    # Peers
    peers = ["ADS.DE", "ONON", "DECK", "LULU", "PUM.DE", "AS", "UAA", "SKX", "2020.HK", "7936.T", "CROX", "BIRK", "VFC"]
    out["peers"] = {}
    for p in peers:
        try:
            tk = yf.Ticker(p)
            pinfo = tk.info or {}
            ph = tk.history(period="1y")
            last_close = None
            last_dt = None
            if len(ph):
                ph.index = ph.index.tz_localize(None)
                ph_a = ph.loc[: "2026-11-27"]
                if len(ph_a):
                    last_close = float(ph_a.iloc[-1]["Close"])
                    last_dt = str(ph_a.index[-1].date())
            out["peers"][p] = {
                "shortName": pinfo.get("shortName"),
                "currency": pinfo.get("currency"),
                "financialCurrency": pinfo.get("financialCurrency"),
                "last_date": last_dt,
                "price": last_close or pinfo.get("currentPrice") or pinfo.get("regularMarketPrice"),
                "marketCap": pinfo.get("marketCap"),
                "enterpriseValue": pinfo.get("enterpriseValue"),
                "totalRevenue": pinfo.get("totalRevenue"),
                "revenueGrowth": pinfo.get("revenueGrowth"),
                "grossMargins": pinfo.get("grossMargins"),
                "ebitda": pinfo.get("ebitda"),
                "ebitdaMargins": pinfo.get("ebitdaMargins"),
                "operatingMargins": pinfo.get("operatingMargins"),
                "netIncomeToCommon": pinfo.get("netIncomeToCommon"),
                "totalDebt": pinfo.get("totalDebt"),
                "totalCash": pinfo.get("totalCash"),
                "freeCashflow": pinfo.get("freeCashflow"),
                "trailingPE": pinfo.get("trailingPE"),
                "forwardPE": pinfo.get("forwardPE"),
                "enterpriseToRevenue": pinfo.get("enterpriseToRevenue"),
                "enterpriseToEbitda": pinfo.get("enterpriseToEbitda"),
                "beta": pinfo.get("beta"),
                "dividendYield": pinfo.get("dividendYield"),
                "sharesOutstanding": pinfo.get("sharesOutstanding"),
                "forwardEps": pinfo.get("forwardEps"),
                "trailingEps": pinfo.get("trailingEps"),
            }
            print(f"  Peer {p}: price={out['peers'][p]['price']} {pinfo.get('currency')} | MCap={pinfo.get('marketCap')}")
        except Exception as exc:
            out["peers"][p] = {"error": str(exc)}
            print(f"  Peer {p}: ERROR {exc}")

    (DATA_DIR / "market_and_peers.json").write_text(json.dumps(out, indent=2), encoding="utf-8")
    return out


if __name__ == "__main__":
    sec_meta = fetch_sec_data()
    mkt_meta = fetch_market_data()
    print("\n=== SUMMARY ===")
    print("Entity:", sec_meta["entity"], "FYE:", sec_meta["fy_end"])
    print("NKE Anchor:", mkt_meta["NKE"]["last_date"], "Close:", mkt_meta["NKE"]["close"])
    print("10Y TNX:", mkt_meta.get("^TNX"))
