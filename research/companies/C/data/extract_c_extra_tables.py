#!/usr/bin/env python3
"""Extract exact FY2021-FY2025 + 9M26 Consolidated BS/CF, USCC/All Other recast segments, and Peer Bank SEC Comps."""

import json
import os
import re
import time
from pathlib import Path
from bs4 import BeautifulSoup
import requests
import warnings
from bs4 import XMLParsedAsHTMLWarning
warnings.filterwarnings("ignore", category=XMLParsedAsHTMLWarning)

DATA = Path("research/companies/C/data")
FILINGS = DATA / "filings"


def dump_tables_matching(htm_path: Path, must_list: list[list[str]], labels: list[str]):
    soup = BeautifulSoup(htm_path.read_text(errors="ignore"), "lxml")
    tbls = []
    for idx, tbl in enumerate(soup.find_all("table")):
        rows = []
        for tr in tbl.find_all("tr"):
            cells = [re.sub(r"\s+", " ", td.get_text(" ", strip=True)).strip() for td in tr.find_all(["td", "th"])]
            cells = [c for c in cells if c and c not in ("$", "%")]
            if cells:
                rows.append(" | ".join(cells))
        if rows:
            tbls.append((idx, "\n".join(rows)))

    out = []
    for label, must in zip(labels, must_list):
        found = False
        for idx, blob in tbls:
            if all(re.search(p, blob, re.IGNORECASE) for p in must):
                out.append(f"\n{'='*75}\n{label} [{htm_path.name} #{idx}]\n{'='*75}\n{blob[:6500]}")
                found = True
                break
        if not found:
            out.append(f"\n[NOT FOUND] {label}")
    return "\n".join(out)


def main():
    parts = []
    # 1. FY25 10-K Consolidated IS, BS, CF
    parts.append(dump_tables_matching(
        FILINGS / "fy25_10k.htm",
        [
            [r"Total interest revenue", r"Total interest expense", r"Total revenues, net of interest expense", r"Basic earnings per share"],
            [r"Cash and due from banks", r"Deposits with banks", r"Total assets", r"Total liabilities", r"Preferred stock"],
            [r"Net cash provided by \(used in\) operating activities of continuing operations", r"Net cash provided by \(used in\) investing activities", r"Deposits, net", r"Long-term debt"],
        ],
        ["FY25 10-K CONSOLIDATED IS", "FY25 10-K CONSOLIDATED BS", "FY25 10-K CONSOLIDATED CF"]
    ))

    # 2. Recast 5-Yr Supplement: USCC, All Other, Balance Sheet, Capital/TBVPS/Shares, Payouts
    recast_htm = next(FILINGS.glob("8k_2026_04_03_*ex99d1*"))
    parts.append(dump_tables_matching(
        recast_htm,
        [
            [r"Interchange fees", r"Card rewards", r"2025", r"2024", r"2023"],
            [r"Mexico Consumer/SBMM", r"Asia Consumer", r"Corporate/Other", r"2025", r"2024"],
            [r"Common stockholders' equity", r"Tangible common equity", r"2025", r"2024", r"2023"],
            [r"Common Equity Tier 1", r"Risk-Weighted Assets", r"2025", r"2024", r"2023"],
            [r"Total assets", r"Total deposits", r"Total liabilities", r"2025", r"2024"],
        ],
        ["RECAST 5YR USCC", "RECAST 5YR ALL OTHER", "RECAST 5YR TCE/TBVPS", "RECAST 5YR CAPITAL/CET1", "RECAST 5YR CONSOL BS"]
    ))

    # 3. Q3 2026 Supplement: Segment Summary (9M26, Q1/Q2/Q3 26, Q4 25) + Capital + BS + NIM/Yields
    supp_htm = next(FILINGS.glob("8k_2026_10_13_*ex99d2*"))
    parts.append(dump_tables_matching(
        supp_htm,
        [
            [r"Total assets", r"Total deposits", r"Total liabilities", r"3Q", r"2026"],
            [r"Average interest-earning assets|Net interest margin", r"3Q", r"2026"],
            [r"Services", r"Markets", r"Banking", r"Wealth", r"USCC", r"3Q"],
            [r"Allowance for credit losses on loans", r"3Q", r"2026"],
        ],
        ["Q3 26 SUPP CONSOL BS", "Q3 26 SUPP NIM & YIELDS", "Q3 26 SUPP SEGMENTS OVERVIEW", "Q3 26 SUPP ACL & CREDIT"]
    ))

    dest = DATA / "c_extra_tables.txt"
    dest.write_text("\n".join(parts))
    print(f"Wrote {dest} ({len(dest.read_text()):,} chars)")


if __name__ == "__main__":
    main()
