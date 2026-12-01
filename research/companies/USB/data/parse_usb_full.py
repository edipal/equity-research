#!/usr/bin/env python3
"""
Download usb-20251231_d2.htm (FY2025 Annual Report Exhibit 13, 5.4 MB) and extract
all exact financial statements, segments, fee lines, balance sheet, cash flow,
regulatory capital, credit quality, CRE Office, BTIG details, and DEF 14A governance/bios.
"""

from __future__ import annotations

import json
import os
import re
import urllib.request
from pathlib import Path
from bs4 import BeautifulSoup

DATA = Path("/home/antigravity/edipal/equity-research/research/companies/USB/data")
UA = os.environ.get("SEC_EDGAR_USER_AGENT", "EquityResearchHarness research@example.com")


def download_fy25_ar():
    ar_txt = DATA / "fy25_ar_full.txt"
    if ar_txt.exists():
        print(f"fy25_ar_full.txt already exists ({ar_txt.stat().st_size:,} bytes)")
        return ar_txt.read_text(encoding="utf-8")
    urls = json.loads((DATA / "filing_urls.json").read_text())
    acc = urls["fy25_10k"]["accessionNumber"].replace("-", "")
    url = f"https://www.sec.gov/Archives/edgar/data/36104/{acc}/usb-20251231_d2.htm"
    print(f"Downloading FY2025 Annual Report: {url}")
    raw = urllib.request.urlopen(urllib.request.Request(url, headers={"User-Agent": UA}), timeout=60).read()
    (DATA / "filings" / "usb-20251231_d2.htm").write_bytes(raw)
    soup = BeautifulSoup(raw, "lxml")
    for tag in soup(["script", "style", "ix:hidden"]):
        tag.decompose()
    lines = [re.sub(r"\s+", " ", ln).strip() for ln in soup.get_text("\n").splitlines()]
    txt = "\n".join(ln for ln in lines if ln)
    ar_txt.write_text(txt, encoding="utf-8")
    print(f"Saved fy25_ar_full.txt ({len(txt):,} chars)")
    return txt


def extract_sections(txt: str, patterns: list[tuple[str, str, int]], out_path: Path):
    lines = txt.splitlines()
    chunks = []
    for title, pat, nlines in patterns:
        chunks.append(f"\n{'='*80}\nSECTION: {title} (pattern: {pat})\n{'='*80}")
        found = 0
        for i, ln in enumerate(lines):
            if re.search(pat, ln, re.I):
                found += 1
                chunks.append(f"\n--- Hit {found} at line {i+1} ---")
                chunks.append("\n".join(lines[max(0, i-2):min(len(lines), i+nlines)]))
                if found >= 3:
                    break
        if found == 0:
            chunks.append("[NO HITS]")
    out_path.write_text("\n".join(chunks), encoding="utf-8")
    print(f"Wrote {out_path.name} ({out_path.stat().st_size:,} bytes)")


def main():
    ar_txt = download_fy25_ar()
    q3_10q = (DATA / "q3_26_10q.txt").read_text(encoding="utf-8")
    def14a = (DATA / "def14a_2026.txt").read_text(encoding="utf-8")

    extract_sections(ar_txt, [
        ("Consolidated Statement of Income (FY23-FY25)", r"Consolidated Statements? of Income", 140),
        ("Consolidated Balance Sheet (FY24-FY25)", r"Consolidated Balance Sheets?", 140),
        ("Consolidated Statement of Cash Flows (FY23-FY25)", r"Consolidated Statements? of Cash Flows?", 160),
        ("Table 1 / Selected Financial Data / Financial Summary", r"Table\s+1\b|Financial Summary|Selected Financial Data", 120),
        ("Noninterest Income Breakdown", r"Table\s+[456]\b.*Noninterest Income|Noninterest Income\s+Table|Card revenue", 120),
        ("Noninterest Expense Breakdown", r"Noninterest Expense|Compensation and employee benefits", 100),
        ("Line of Business / Segment Reporting", r"Line of Business Financial Performance|Wealth, Corporate, Commercial and Institutional Banking", 160),
        ("Regulatory Capital / CET1 / RWA", r"Common equity tier 1 capital|Table\s+2[0-5]\b.*Capital|Basel III Standardized", 120),
        ("Credit Quality / ACL / NCO / CRE Office", r"Allowance for Credit Losses|Commercial Real Estate|office", 120),
        ("Geographic Revenue / International", r"geographic|outside the United States|international revenue|Europe", 80),
        ("Diluted Shares / Stock-Based Comp", r"Share-Based Compensation|Earnings Per Share|restricted stock", 100),
    ], DATA / "fy25_ar_extracts.txt")

    extract_sections(q3_10q, [
        ("Q3 2026 Consolidated Statement of Income", r"Consolidated Statements? of Income", 140),
        ("Q3 2026 Consolidated Balance Sheet", r"Consolidated Balance Sheets?", 140),
        ("Q3 2026 Consolidated Statement of Cash Flows", r"Consolidated Statements? of Cash Flows?", 160),
        ("Q3 2026 Line of Business Segment Results", r"Line of Business Financial Performance|Business Segments|Note\s+1[5-9].*Business", 160),
        ("Q3 2026 BTIG Acquisition Note", r"BTIG|Condor Trading|Business Combination", 100),
        ("Q3 2026 Regulatory Capital", r"Common equity tier 1 capital|Regulatory Capital", 100),
        ("Q3 2026 Credit Quality / CRE Office / ACL", r"Allowance for Credit Losses|office properties|Commercial Real Estate", 110),
        ("Q3 2026 Shares / EPS / Buybacks / Dividends", r"Earnings Per Share|Share Repurchases|Common stock repurchased", 100),
    ], DATA / "q3_26_10q_extracts.txt")

    extract_sections(def14a, [
        ("Executive Officers & CEO Gunjan Kedia", r"Gunjan Kedia|John C\. Stern|Stephen Philipson|Executive Officers", 90),
        ("Board Composition & Governance", r"Board of Directors|Independent Directors|Technology Committee|Chair", 100),
        ("Beneficial Ownership / Insider Ownership", r"Security Ownership of Certain Beneficial Owners|All directors and executive officers as a group", 100),
        ("Executive Compensation Summary Table", r"Summary Compensation Table|Target Total Direct Compensation", 100),
    ], DATA / "def14a_extracts.txt")


if __name__ == "__main__":
    main()
