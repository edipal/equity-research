#!/usr/bin/env python3
"""Pure local parser: compute KO 5Y beta from CSV, download Nov 23 CFO 8-K, convert SEC HTMLs to text, and extract key financial tables & footnotes."""
import json
import re
import urllib.request
from pathlib import Path
from bs4 import BeautifulSoup
import pandas as pd

DATA = Path("research/companies/KO/data")
HEADERS = {"User-Agent": "EquityResearchHarness research@example.com"}

# 1. Empirical 5Y monthly beta from CSV
ko_df = pd.read_csv(DATA / "ko_history_5y.csv", index_col=0)
sp_df = pd.read_csv(DATA / "sp500_history_5y.csv", index_col=0)
ko_df.index = pd.to_datetime(ko_df.index, utc=True)
sp_df.index = pd.to_datetime(sp_df.index, utc=True)
ko_m = ko_df["Close"].resample("ME").last().pct_change().dropna()
sp_m = sp_df["Close"].resample("ME").last().pct_change().dropna()
aligned = pd.concat([ko_m, sp_m], axis=1, keys=["KO", "SP500"]).dropna()
beta_5y = aligned["KO"].cov(aligned["SP500"]) / aligned["SP500"].var()
print(f"Empirical 5Y monthly beta (n={len(aligned)}): raw={beta_5y:.4f} | Blume={0.667*beta_5y + 0.333:.4f}")
print(f"KO 52W range: low={ko_df.tail(252)['Low'].min():.2f}, high={ko_df.tail(252)['High'].max():.2f}, last={ko_df['Close'].iloc[-1]:.2f} ({ko_df.index[-1].date()})")
print(f"KO 1Y return: {(ko_df['Close'].iloc[-1]/ko_df['Close'].iloc[-252]-1)*100:.2f}% | S&P 500 1Y return: {(sp_df['Close'].iloc[-1]/sp_df['Close'].iloc[-252]-1)*100:.2f}%")

# 2. Download Nov 23, 2026 CFO 8-K
if not (DATA / "8K_CFO_2026_11_23.htm").exists():
    url_8k = "https://www.sec.gov/Archives/edgar/data/21344/000155278126000567/e26458_ko-8k.htm"
    req = urllib.request.Request(url_8k, headers=HEADERS)
    (DATA / "8K_CFO_2026_11_23.htm").write_bytes(urllib.request.urlopen(req, timeout=30).read())
    print("Downloaded 8K_CFO_2026_11_23.htm")

# 3. Convert HTML filings to plain text
def html_to_text(path):
    soup = BeautifulSoup(path.read_bytes(), "lxml")
    for t in soup(["script", "style"]):
        t.decompose()
    lines = [re.sub(r"\s+", " ", ln).strip() for ln in soup.get_text("\n").splitlines()]
    return "\n".join(ln for ln in lines if ln)

for fname in ["10K_2025.htm", "10Q_Q3_2026.htm", "Q3_2026_Earnings_Release.htm", "DEF14A_2026.htm", "8K_CFO_2026_11_23.htm"]:
    p = DATA / fname
    out = DATA / fname.replace(".htm", ".txt")
    if p.exists() and not out.exists():
        txt = html_to_text(p)
        out.write_text(txt)
        print(f"Converted {fname} -> {out.name} ({len(txt):,} chars)")

# 4. Print Q3 2026 Earnings Release highlights + 8-K CFO text
print("\n=== 8-K CFO (2026-11-23) ===")
print((DATA / "8K_CFO_2026_11_23.txt").read_text()[:4000])
