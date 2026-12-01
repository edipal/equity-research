#!/usr/bin/env python3
"""Download primary SEC EDGAR filings and live market data for AMD (CIK 0000002488)."""
import json
import os
import re
import time
import urllib.request
from pathlib import Path
from bs4 import BeautifulSoup
import yfinance as yf

DATA_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/AMD/data")
DATA_DIR.mkdir(parents=True, exist_ok=True)
UA = os.environ.get("SEC_EDGAR_USER_AGENT", "EquityResearchHarness research@example.com")
CIK = "2488"

def fetch_text(url: str) -> str:
    req = urllib.request.Request(url, headers={"User-Agent": UA})
    with urllib.request.urlopen(req, timeout=45) as resp:
        raw = resp.read().decode("utf-8", errors="ignore")
    soup = BeautifulSoup(raw, "html.parser")
    for tag in soup(["script", "style"]):
        tag.decompose()
    text = soup.get_text(separator="\n")
    lines = [re.sub(r"\s+", " ", ln).strip() for ln in text.splitlines()]
    return "\n".join(ln for ln in lines if ln)

FILINGS = [
    ("fy2025_10k.txt", "0000002488-26-000018", "amd-20251227.htm"),
    ("q1_2026_10q.txt", "0000002488-26-000076", "amd-20260328.htm"),
    ("q2_2026_10q.txt", "0000002488-26-000123", "amd-20260627.htm"),
    ("q3_2026_10q.txt", "0000002488-26-000191", "amd-20260926.htm"),
    ("def14a_2026.txt", "0001193125-26-129057", "d85856ddef14a.htm"),
    ("8k_2026-11-03_q3_earnings.txt", "0000002488-26-000188", "amd-20261103.htm"),
    ("8k_2026-09-28_item302.txt", "0000002488-26-000182", "amd-20260926.htm"),
    ("8k_2026-08-17_debt.txt", "0001193125-26-354029", "d142696d8k.htm"),
    ("8k_2026-02-24_strategic.txt", "0000002488-26-000045", "amd-20260223.htm"),
    ("8k_2025-10-27_zt_divest.txt", "0001193125-25-250803", "d917887d8k.htm"),
    ("8k_2025-10-06_openai_warrant.txt", "0001193125-25-230895", "d28189d8k.htm"),
    ("8k_2025-05-19_sanmina.txt", "0001193125-25-122121", "d831221d8k.htm"),
    ("8k_2025-03-31_zt_close.txt", "0001193125-25-067902", "d943962d8k.htm"),
    ("8k_2025-04-16_export.txt", "0000002488-25-000039", "amd-20250415.htm"),
]

for fname, acc, doc in FILINGS:
    out = DATA_DIR / fname
    acc_clean = acc.replace("-", "")
    url = f"https://www.sec.gov/Archives/edgar/data/{CIK}/{acc_clean}/{doc}"
    try:
        txt = fetch_text(url)
        out.write_text(txt, encoding="utf-8")
        print(f"OK {fname:35s} ({len(txt):>9,} chars)")
    except Exception as e:
        print(f"ERR {fname}: {e}")
    time.sleep(0.18)

# Also fetch Q3 2026 earnings release Exhibit 99.1 from index.json
for acc, prefix in [
    ("0000002488-26-000188", "8k_2026-11-03_q3"),
    ("0000002488-26-000045", "8k_2026-02-24"),
    ("0001193125-25-230895", "8k_2025-10-06"),
]:
    acc_clean = acc.replace("-", "")
    idx_url = f"https://www.sec.gov/Archives/edgar/data/{CIK}/{acc_clean}/index.json"
    req = urllib.request.Request(idx_url, headers={"User-Agent": UA})
    with urllib.request.urlopen(req, timeout=30) as resp:
        idx = json.loads(resp.read().decode())
    for item in idx["directory"]["item"]:
        name = item["name"]
        if ("99" in name or "ex99" in name.lower()) and name.endswith((".htm", ".html")):
            url = f"https://www.sec.gov/Archives/edgar/data/{CIK}/{acc_clean}/{name}"
            txt = fetch_text(url)
            out = DATA_DIR / f"{prefix}_{name}.txt"
            out.write_text(txt, encoding="utf-8")
            print(f"EXH {out.name:40s} ({len(txt):>9,} chars)")
            time.sleep(0.18)

# Fetch 3-year price histories for charts and beta verification
for sym, fname in [
    ("AMD", "amd_price_history.csv"),
    ("^GSPC", "sp500_price_history.csv"),
    ("SOXX", "soxx_price_history.csv"),
    ("NVDA", "nvda_price_history.csv"),
    ("AVGO", "avgo_price_history.csv"),
    ("^TNX", "tnx_history.csv"),
]:
    df = yf.Ticker(sym).history(start="2021-11-25", end="2026-12-01")
    df.to_csv(DATA_DIR / fname)
    print(f"HIST {fname:28s} rows={len(df)} last={df.index[-1].date()} close={df['Close'].iloc[-1]:.4f}")
