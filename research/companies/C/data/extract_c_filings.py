#!/usr/bin/env python3
"""Download and parse Citigroup (CIK 0000831001) key SEC filings, exhibits, and XBRL summary."""

import json
import os
import re
import time
from pathlib import Path
from bs4 import BeautifulSoup
import requests

OUT_DIR = Path("research/companies/C/data")
FILINGS_DIR = OUT_DIR / "filings"
FILINGS_DIR.mkdir(parents=True, exist_ok=True)

HEADERS = {"User-Agent": os.environ.get("SEC_EDGAR_USER_AGENT", "EquityResearchHarness research@example.com")}
CIK_INT = 831001


def fetch_text(url: str, dest: Path) -> str:
    if dest.exists() and dest.stat().st_size > 1000:
        return dest.read_text(errors="ignore")
    print(f"Downloading {url} ...")
    r = requests.get(url, headers=HEADERS, timeout=90)
    r.raise_for_status()
    dest.write_bytes(r.content)
    time.sleep(0.18)
    return r.text


def html_to_clean_text(html: str) -> str:
    soup = BeautifulSoup(html, "lxml")
    for tag in soup(["script", "style", "ix:header", "ix:hidden"]):
        tag.decompose()
    text = soup.get_text("\n")
    lines = [re.sub(r"\s+", " ", ln).strip() for ln in text.splitlines()]
    lines = [ln for ln in lines if ln]
    return "\n".join(lines)


def fetch_filing_exhibits(acc: str, tag: str):
    acc_nodash = acc.replace("-", "")
    idx_url = f"https://www.sec.gov/Archives/edgar/data/{CIK_INT}/{acc_nodash}/index.json"
    r = requests.get(idx_url, headers=HEADERS, timeout=30)
    if r.status_code != 200:
        return []
    time.sleep(0.15)
    items = r.json().get("directory", {}).get("item", [])
    saved = []
    for it in items:
        name = it.get("name", "")
        if name.lower().endswith((".htm", ".html")) and not name.startswith("R") and "index" not in name.lower():
            if any(k in name.lower() for k in ["99", "8k", "ex", "release", "supp", "pres", "c-"]):
                url = f"https://www.sec.gov/Archives/edgar/data/{CIK_INT}/{acc_nodash}/{name}"
                raw_path = FILINGS_DIR / f"{tag}_{name}"
                try:
                    html = fetch_text(url, raw_path)
                    txt = html_to_clean_text(html)
                    txt_path = OUT_DIR / f"{tag}_{Path(name).stem}.txt"
                    txt_path.write_text(txt)
                    saved.append((name, len(txt), url))
                except Exception as e:
                    print(f"  skip {name}: {e}")
    return saved


def main():
    filings = json.loads((OUT_DIR / "recent_filings_index.json").read_text())

    # Download core filings: FY25 10-K, Q3 26 10-Q, Q2 26 10-Q, Q1 26 10-Q, DEF 14A
    targets = {
        "fy25_10k": next(f for f in filings if f["form"] == "10-K" and f["reportDate"].startswith("2025")),
        "q3_26_10q": next(f for f in filings if f["form"] == "10-Q" and f["reportDate"] == "2026-09-30"),
        "q2_26_10q": next(f for f in filings if f["form"] == "10-Q" and f["reportDate"] == "2026-06-30"),
        "q1_26_10q": next(f for f in filings if f["form"] == "10-Q" and f["reportDate"] == "2026-03-31"),
        "def14a_2026": next(f for f in filings if f["form"] == "DEF 14A"),
    }

    filing_urls = {}
    for key, f in targets.items():
        filing_urls[key] = f["url"]
        raw_p = FILINGS_DIR / f"{key}.htm"
        html = fetch_text(f["url"], raw_p)
        txt = html_to_clean_text(html)
        (OUT_DIR / f"{key}.txt").write_text(txt)
        print(f"  Saved {key}.txt ({len(txt):,} chars) from {f['url']}")

    # Download recent 8-Ks (all from late 2025 through Nov 2026)
    eight_ks = [f for f in filings if f["form"] == "8-K" and f["filingDate"] >= "2025-12-01"]
    print(f"\nFetching {len(eight_ks)} recent 8-Ks and exhibits...")
    eight_k_summary = []
    for f in eight_ks:
        tag = f"8k_{f['filingDate'].replace('-', '_')}"
        saved = fetch_filing_exhibits(f["accessionNumber"], tag)
        eight_k_summary.append({"filingDate": f["filingDate"], "accession": f["accessionNumber"], "url": f["url"], "files": saved})
        for nm, ln, u in saved:
            print(f"  [{f['filingDate']}] {nm}: {ln:,} chars")

    filing_urls["eight_ks"] = eight_k_summary
    (OUT_DIR / "filing_urls.json").write_text(json.dumps(filing_urls, indent=2))
    print("\nDone downloading Citigroup filings!")


if __name__ == "__main__":
    main()
