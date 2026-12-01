#!/usr/bin/env python3
"""Compile exact verified Citigroup financials from Q3 2026 10-Q, FY25 10-K, Q3 26 Supplement, and 5-Yr Recast Supplement."""

import re
from pathlib import Path
from bs4 import BeautifulSoup
import warnings
from bs4 import XMLParsedAsHTMLWarning
warnings.filterwarnings("ignore", category=XMLParsedAsHTMLWarning)

DATA = Path("research/companies/C/data")
FILINGS = DATA / "filings"


def get_tables(htm_path: Path):
    soup = BeautifulSoup(htm_path.read_text(errors="ignore"), "lxml")
    res = []
    for idx, tbl in enumerate(soup.find_all("table")):
        rows = []
        for tr in tbl.find_all("tr"):
            cells = [re.sub(r"\s+", " ", td.get_text(" ", strip=True)).strip() for td in tr.find_all(["td", "th"])]
            cells = [c for c in cells if c and c not in ("$", "%")]
            if cells:
                rows.append(" | ".join(cells))
        if rows:
            res.append((idx, "\n".join(rows)))
    return res


def find_table(tables, must_have: list[str], min_rows=5):
    hits = []
    for idx, blob in tables:
        if blob.count("\n") + 1 < min_rows:
            continue
        if all(re.search(pat, blob, re.IGNORECASE) for pat in must_have):
            hits.append((idx, blob))
    return hits


def main():
    out = []
    def add(title, blob):
        out.append(f"\n{'='*78}\n{title}\n{'='*78}\n{blob}")

    # 1. Q3 2026 10-Q Core Statements & Capital
    q3_tbls = get_tables(FILINGS / "q3_26_10q.htm")
    for title, pats in [
        ("Q3 2026 10-Q: CONSOLIDATED STATEMENT OF INCOME", [r"Total interest revenue", r"Net interest income", r"Total revenues, net of interest expense", r"Citigroup’s net income|Citigroup's net income"]),
        ("Q3 2026 10-Q: CONSOLIDATED BALANCE SHEET", [r"Cash and due from banks", r"Total assets", r"Total liabilities", r"Total Citigroup stockholders"]),
        ("Q3 2026 10-Q: CONSOLIDATED CASH FLOWS", [r"Operating activities", r"Net cash.*operating activities", r"Investing activities", r"Financing activities"]),
        ("Q3 2026 10-Q: REGULATORY CAPITAL RATIOS", [r"CET1 Capital", r"Risk-weighted assets", r"Supplementary Leverage"]),
        ("Q3 2026 10-Q: EPS & DILUTED SHARES", [r"Weighted-average common shares", r"Diluted EPS|Diluted earnings per share"]),
        ("Q3 2026 10-Q: SEGMENT SUMMARY (NOTE 3)", [r"Services", r"Markets", r"Banking", r"Wealth", r"All Other"]),
    ]:
        hits = find_table(q3_tbls, pats, min_rows=6)
        for i, (idx, b) in enumerate(hits[:2]):
            add(f"{title} [Table #{idx}]", b[:5000])

    # 2. FY2025 10-K Core Statements, Geo, SBC, DTA
    k_tbls = get_tables(FILINGS / "fy25_10k.htm")
    for title, pats in [
        ("FY2025 10-K: CONSOLIDATED STATEMENT OF INCOME", [r"Total interest revenue", r"Net interest income", r"Total revenues, net of interest expense", r"Basic earnings per share"]),
        ("FY2025 10-K: CONSOLIDATED BALANCE SHEET", [r"Cash and due from banks", r"Total assets", r"Total liabilities", r"Total Citigroup stockholders"]),
        ("FY2025 10-K: CONSOLIDATED CASH FLOWS", [r"Net cash.*operating activities", r"Net cash.*investing activities", r"Net cash.*financing activities"]),
        ("FY2025 10-K: GEOGRAPHIC REVENUES", [r"North America", r"International|EMEA|Latin America|Asia", r"2025", r"2024"]),
        ("FY2025 10-K: REGULATORY CAPITAL", [r"CET1 Capital", r"Risk-weighted assets", r"2025", r"2024"]),
        ("FY2025 10-K: STOCK-BASED COMPENSATION", [r"Stock-based compensation|Deferred stock|Stock award", r"2025", r"2024"]),
        ("FY2025 10-K: DEFERRED TAX ASSETS", [r"Deferred tax assets|Gross DTAs|Valuation allowance", r"2025", r"2024"]),
    ]:
        hits = find_table(k_tbls, pats, min_rows=5)
        for i, (idx, b) in enumerate(hits[:2]):
            add(f"{title} [Table #{idx}]", b[:5000])

    # 3. 5-Year Recast Supplement (2021-2025 recast segments & consolidated)
    recast_htm = next(FILINGS.glob("8k_2026_04_03_*ex99d1*"))
    r_tbls = get_tables(recast_htm)
    for title, pats in [
        ("RECAST 5YR: FINANCIAL SUMMARY", [r"2025", r"2024", r"2023", r"Tangible book value per share"]),
        ("RECAST 5YR: CONSOLIDATED IS", [r"2025", r"2024", r"2023", r"Net interest income", r"Total operating expenses"]),
        ("RECAST 5YR: SERVICES", [r"2025", r"2024", r"2023", r"Treasury and Trade Solutions", r"Securities Services"]),
        ("RECAST 5YR: MARKETS", [r"2025", r"2024", r"2023", r"Fixed Income markets", r"Equity markets"]),
        ("RECAST 5YR: BANKING", [r"2025", r"2024", r"2023", r"Investment Banking", r"Corporate Lending"]),
        ("RECAST 5YR: WEALTH", [r"2025", r"2024", r"2023", r"Citigold and Retail Banking", r"Private Bank"]),
        ("RECAST 5YR: USCC", [r"2025", r"2024", r"2023", r"Branded Cards|U\.S\. Consumer Cards|Net interest income", r"Net credit losses"]),
        ("RECAST 5YR: ALL OTHER", [r"2025", r"2024", r"2023", r"Legacy Franchises", r"Corporate/Other"]),
    ]:
        hits = find_table(r_tbls, pats, min_rows=5)
        for i, (idx, b) in enumerate(hits[:1]):
            add(f"{title} [Table #{idx}]", b[:4500])

    # 4. Q3 2026 Supplement: Financial Summary, Capital, TBVPS, Payouts
    supp_htm = next(FILINGS.glob("8k_2026_10_13_*ex99d2*"))
    s_tbls = get_tables(supp_htm)
    for title, pats in [
        ("Q3 2026 SUPP: FINANCIAL SUMMARY", [r"3Q26|3Q'26|3Q 26", r"Tangible book value per share", r"RoTCE"]),
        ("Q3 2026 SUPP: CAPITAL & RWA", [r"Common Equity Tier 1", r"Risk-Weighted Assets|Risk-weighted assets", r"3Q26|3Q'26|3Q 26"]),
        ("Q3 2026 SUPP: TCE & TBVPS RECONCILIATION", [r"Tangible common equity", r"Goodwill", r"3Q26|3Q'26|3Q 26"]),
    ]:
        hits = find_table(s_tbls, pats, min_rows=5)
        for i, (idx, b) in enumerate(hits[:2]):
            add(f"{title} [Table #{idx}]", b[:4500])

    dest = DATA / "c_verified_tables.txt"
    dest.write_text("\n".join(out))
    print(f"Wrote {dest} ({len(dest.read_text()):,} chars)")


if __name__ == "__main__":
    main()
