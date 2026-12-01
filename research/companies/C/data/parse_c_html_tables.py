#!/usr/bin/env python3
"""Parse exact HTML tables from Citigroup FY25 10-K, Q3 26 10-Q, and Q3 26 Financial Supplement."""

import re
from pathlib import Path
from bs4 import BeautifulSoup

DATA = Path("research/companies/C/data")
FILINGS = DATA / "filings"


def dump_matching_tables(htm_path: Path, keywords: list[str], out_path: Path, max_tables=60):
    soup = BeautifulSoup(htm_path.read_text(errors="ignore"), "lxml")
    tables = soup.find_all("table")
    out = []
    matched = 0
    for idx, tbl in enumerate(tables):
        rows = []
        for tr in tbl.find_all("tr"):
            cells = [re.sub(r"\s+", " ", td.get_text(" ", strip=True)).strip() for td in tr.find_all(["td", "th"])]
            cells = [c for c in cells if c and c not in ("$", "%")]
            if cells:
                rows.append(" | ".join(cells))
        if not rows:
            continue
        blob = "\n".join(rows)
        if any(re.search(kw, blob, re.IGNORECASE) for kw in keywords):
            # Grab preceding heading context
            prev_txt = ""
            prev = tbl.find_previous(["p", "div", "span"])
            if prev:
                prev_txt = re.sub(r"\s+", " ", prev.get_text(" ", strip=True))[:160]
            out.append(f"\n--- TABLE #{idx} ({len(rows)} rows) | ctx: {prev_txt} ---")
            out.append(blob)
            matched += 1
            if matched >= max_tables:
                break
    out_path.write_text("\n".join(out))
    print(f"{htm_path.name} -> {out_path.name}: matched {matched} tables ({len(out_path.read_text()):,} chars)")


def main():
    # 1. Q3 2026 Financial Supplement (all major tables)
    supp_htm = next(FILINGS.glob("8k_2026_10_13_*ex99d2*"), None)
    if supp_htm:
        dump_matching_tables(
            supp_htm,
            [
                r"Total revenues, net of interest expense",
                r"Net interest income",
                r"Common Equity Tier 1",
                r"Tangible book value per share",
                r"Tangible Common Equity",
                r"Treasury and Trade Solutions",
                r"Fixed Income markets",
                r"Investment Banking",
                r"Citigold and Retail Banking",
                r"Branded Cards|U\.S\. Consumer Cards|USCC",
                r"Legacy Franchises",
                r"Allowance for credit losses",
                r"End of period loans|Average loans",
                r"Common share repurchases|Payout ratio",
            ],
            DATA / "q3_26_supp_tables.txt",
            max_tables=80,
        )

    # 2. Q3 2026 10-Q core statements, segments, capital, EPS
    dump_matching_tables(
        FILINGS / "q3_26_10q.htm",
        [
            r"Total revenues, net of interest expense",
            r"Total interest revenue",
            r"Total assets.*Total liabilities|Cash and due from banks",
            r"Net cash provided by \(used in\) operating activities",
            r"Common Equity Tier 1.*Risk-weighted assets|Stress Capital Buffer",
            r"Weighted-average common shares",
            r"Services.*Markets.*Banking.*Wealth",
            r"Tangible common equity|Book value per share",
            r"Net credit losses|Allowance for credit losses on loans",
        ],
        DATA / "q3_26_10q_tables.txt",
        max_tables=60,
    )

    # 3. FY2025 10-K core statements, segments, geography, capital, SBC, DTA
    dump_matching_tables(
        FILINGS / "fy25_10k.htm",
        [
            r"Total revenues, net of interest expense",
            r"Total assets.*Total liabilities|Cash and due from banks",
            r"Net cash provided by \(used in\) operating activities",
            r"North America.*International|Latin America.*Asia",
            r"Stock-based compensation|Incentive Plans|restricted.*stock",
            r"Deferred tax assets.*Valuation allowance|Net DTAs",
            r"Common Equity Tier 1.*Risk-weighted assets",
            r"Weighted-average common shares",
        ],
        DATA / "fy25_10k_tables.txt",
        max_tables=65,
    )


if __name__ == "__main__":
    main()
