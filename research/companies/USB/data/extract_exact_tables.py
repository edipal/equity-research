#!/usr/bin/env python3
"""Parse exact HTML tables from USB FY2025 Annual Report, Q3 2026 10-Q, and Q3 2026 Supplement."""

from pathlib import Path
import re
from bs4 import BeautifulSoup

DATA = Path("/home/antigravity/edipal/equity-research/research/companies/USB/data")
FILINGS = DATA / "filings"


def dump_matching_tables(html_path: Path, keywords: list[str], out_path: Path, max_per_kw: int = 3):
    raw = html_path.read_bytes()
    soup = BeautifulSoup(raw, "lxml")
    tables = soup.find_all("table")
    out = [f"FILE: {html_path.name} | Total tables: {len(tables)}\n"]
    used = set()
    for kw in keywords:
        out.append(f"\n{'#'*80}\nKEYWORD: {kw}\n{'#'*80}")
        hits = 0
        for idx, tbl in enumerate(tables):
            txt = re.sub(r"\s+", " ", tbl.get_text(" ")).strip()
            if len(txt) < 80:
                continue
            if re.search(kw, txt, re.I):
                hits += 1
                used.add(idx)
                out.append(f"\n--- Table #{idx} ---")
                for tr in tbl.find_all("tr"):
                    cells = [re.sub(r"\s+", " ", td.get_text(" ")).strip() for td in tr.find_all(["td", "th"])]
                    cells = [c for c in cells if c and c != "$"]
                    if cells:
                        out.append(" | ".join(cells))
                if hits >= max_per_kw:
                    break
    out_path.write_text("\n".join(out), encoding="utf-8")
    print(f"Wrote {out_path.name} ({out_path.stat().st_size:,} bytes)")


if __name__ == "__main__":
    dump_matching_tables(
        FILINGS / "usb-20251231_d2.htm",
        [
            r"Interest Income.*Loans.*Taxable investment securities",
            r"Noninterest Income.*Card.*Corporate payment products.*Merchant processing",
            r"Cash and due from banks.*Investment securities.*Loans.*Allowance for loan losses",
            r"Operating Activities.*Net income.*Provision for credit losses.*Depreciation and amortization",
            r"Wealth, Corporate, Commercial and Institutional Banking.*Consumer and Business Banking.*Payment Services",
            r"Common equity tier 1 capital.*Tier 1 capital.*Total risk-based capital",
            r"Net charge-offs.*Commercial mortgages.*Commercial real estate",
            r"Basic earnings per common share.*Diluted earnings per common share",
            r"Share-based compensation|stock-based compensation|restricted stock units",
            r"Office.*Multi-family|Commercial Real Estate.*Office",
        ],
        DATA / "fy25_exact_tables.txt",
        max_per_kw=2,
    )

    dump_matching_tables(
        FILINGS / "q3_26_10q.htm",
        [
            r"Interest Income.*Loans.*Taxable investment securities",
            r"Cash and due from banks.*Investment securities.*Loans.*Allowance for loan losses",
            r"Operating Activities.*Net income.*Provision for credit losses",
            r"Wealth, Corporate, Commercial and Institutional Banking.*Consumer and Business Banking.*Payment Services",
            r"Common equity tier 1 capital.*Tier 1 capital.*Total risk-based capital",
            r"Diluted earnings per common share.*Weighted-average diluted",
            r"BTIG|Condor Trading",
        ],
        DATA / "q3_26_exact_tables.txt",
        max_per_kw=2,
    )

    dump_matching_tables(
        FILINGS / "q3_26_8k_a3q26earningssupplement.htm",
        [
            r"Card.*Corporate payment products.*Merchant processing",
            r"Wealth, Corporate, Commercial and Institutional Banking",
            r"Common equity tier 1|Tangible book value",
            r"Allowance for credit losses|Net charge-offs",
        ],
        DATA / "q3_26_supp_tables.txt",
        max_per_kw=3,
    )
