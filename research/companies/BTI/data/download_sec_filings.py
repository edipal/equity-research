#!/usr/bin/env python3
"""Download and extract key SEC EDGAR filings & XBRL facts for BTI (CIK 0001303523)."""
import json
import re
import time
import urllib.request
from pathlib import Path
from bs4 import BeautifulSoup

BASE = Path("/home/antigravity/edipal/equity-research/research/companies/BTI/data")
HEADERS = {"User-Agent": "EquityResearchHarness research@example.com", "Accept-Encoding": "identity"}
CIK_NUM = "1303523"

def download_file(url, out_path):
    if out_path.exists() and out_path.stat().st_size > 500:
        return out_path.read_bytes()
    req = urllib.request.Request(url, headers=HEADERS)
    with urllib.request.urlopen(req, timeout=60) as resp:
        raw = resp.read()
    out_path.write_bytes(raw)
    time.sleep(0.25)
    return raw

# 1. Inspect ALL filings since July 2026
sub = json.loads((BASE / "sec_submissions.json").read_text())
rec = sub["filings"]["recent"]
print("=== ALL 2026 Filings from Sep-Nov 2026 ===")
recent_6ks = []
for i, form in enumerate(rec["form"]):
    fdate = rec["filingDate"][i]
    if fdate >= "2026-09-25" and form == "6-K":
        acc = rec["accessionNumber"][i]
        pdoc = rec["primaryDocument"][i]
        recent_6ks.append((fdate, acc, pdoc))
        print(f"  {fdate} | {acc} | {pdoc}")

# Fetch index JSON for recent 6-Ks (Nov + late Oct + Sep 29 CMD + Apr 9 CFO + Sep 1 CFO)
def get_filing_docs(acc):
    acc_nodash = acc.replace("-", "")
    url = f"https://www.sec.gov/Archives/edgar/data/{CIK_NUM}/{acc_nodash}/index.json"
    req = urllib.request.Request(url, headers=HEADERS)
    with urllib.request.urlopen(req, timeout=30) as resp:
        data = json.loads(resp.read())
    time.sleep(0.2)
    return data["directory"]["item"]

print("\n=== Checking key 6-Ks (Nov 2026, Oct 2026, Sep 29, Sep 1, Apr 9) ===")
key_dates_accs = []
for i, form in enumerate(rec["form"]):
    fdate = rec["filingDate"][i]
    acc = rec["accessionNumber"][i]
    if fdate >= "2026-10-01" or fdate in ("2026-09-29", "2026-09-01", "2026-06-02", "2026-04-09"):
        if form == "6-K":
            key_dates_accs.append((fdate, acc, rec["primaryDocument"][i]))

for fdate, acc, pdoc in key_dates_accs:
    try:
        items = get_filing_docs(acc)
        htm_files = [x["name"] for x in items if x["name"].endswith(".htm") and "index" not in x["name"].lower()]
        # Fetch primary doc or exhibit to get title
        acc_nodash = acc.replace("-", "")
        titles = []
        for hf in htm_files[:3]:
            raw = download_file(
                f"https://www.sec.gov/Archives/edgar/data/{CIK_NUM}/{acc_nodash}/{hf}",
                BASE / f"6k_{fdate}_{acc_nodash[-6:]}_{hf}"
            )
            txt = BeautifulSoup(raw, "html.parser").get_text(" ", strip=True)
            titles.append(f"{hf}: {txt[:200]}")
        print(f"  {fdate} ({acc}):")
        for t in titles:
            print(f"    -> {t}")
    except Exception as e:
        print(f"  {fdate} ({acc}): ERR {e}")

# 2. Download FY2025 20-F and H1 2026 6-K
print("\n=== Downloading FY2025 20-F and H1 2026 6-K ===")
f20_url = "https://www.sec.gov/Archives/edgar/data/1303523/000130352326000017/bti-20251231.htm"
raw_20f = download_file(f20_url, BASE / "fy2025_20f.htm")
print(f"Downloaded fy2025_20f.htm: {len(raw_20f):,} bytes")

# Check H1 2026 6-K files
for acc_h1 in ("0001303523-26-000025", "0001303523-26-000027"):
    items = get_filing_docs(acc_h1)
    htm_files = [(x["name"], x.get("size")) for x in items if x["name"].endswith(".htm")]
    print(f"H1 2026 {acc_h1} htm files: {htm_files}")
    acc_nodash = acc_h1.replace("-", "")
    for name, sz in htm_files:
        if "index" not in name.lower():
            raw = download_file(
                f"https://www.sec.gov/Archives/edgar/data/{CIK_NUM}/{acc_nodash}/{name}",
                BASE / f"h1_2026_{name}"
            )
            print(f"  Downloaded h1_2026_{name}: {len(raw):,} bytes")

print("\nDone downloading SEC filings.")
