#!/usr/bin/env python3
"""Deep extraction of COF primary SEC filings: Q3 2026 earnings release & supplement, Q3 10-Q, FY25 10-K, DEF 14A, Nov 8-Ks."""

import re
from pathlib import Path

DATA_DIR = Path("research/companies/COF/data")


def grep_sections(text: str, patterns: list[tuple[str, str, int, int]]) -> str:
    out = []
    for title, pat, before, after in patterns:
        out.append(f"\n{'='*80}\nSECTION: {title}\n{'='*80}")
        matches = list(re.finditer(pat, text, re.IGNORECASE))
        out.append(f"(Found {len(matches)} matches for /{pat}/)")
        shown = 0
        last_end = -1
        for m in matches:
            if m.start() < last_end:
                continue
            s = max(0, m.start() - before)
            e = min(len(text), m.end() + after)
            out.append(f"\n--- Match @{m.start()} ---\n" + text[s:e])
            last_end = e
            shown += 1
            if shown >= 4:
                break
    return "\n".join(out)


def main():
    # 1. Print full Q3 2026 earnings release, Oct 2026 credit metrics, Nov 10 8-K, May 2025 Discover closing PR
    for fname in [
        "8k_2026-10-20_0142_ex991q32026earningsrelease.txt",
        "8k_2026-11-16_0160_ex991october2026creditmetr.txt",
        "8k_2026-11-10_0157_cof-20261110.txt",
        "8k_2025-05-19_2059_d934475dex991.txt",
    ]:
        p = DATA_DIR / fname
        if p.exists():
            print(f"\n{'#'*80}\nFILE: {fname}\n{'#'*80}")
            print(p.read_text(encoding="utf-8")[:15000])

    # 2. Extract Q3 2026 supplement completely to file for inspection
    supp = (DATA_DIR / "8k_2026-10-20_0142_ex992q32026earningsrelease.txt").read_text(encoding="utf-8")
    (DATA_DIR / "q3_26_supplement_clean.txt").write_text(supp, encoding="utf-8")
    print(f"\nSaved q3_26_supplement_clean.txt ({len(supp):,} chars)")

    # 3. Deep extract Q3 2026 10-Q
    q3 = (DATA_DIR / "q3_26_10q.txt").read_text(encoding="utf-8")
    q3_ext = grep_sections(q3, [
        ("Consolidated Statements of Income", r"Consolidated Statements of Income", 100, 5500),
        ("Consolidated Balance Sheets", r"Consolidated Balance Sheets", 100, 5500),
        ("Consolidated Statements of Cash Flows", r"Consolidated Statements of Cash Flows", 100, 6000),
        ("Acquisitions / Discover / Brex / Goodwill", r"(?:Note 2\s*[-—]?\s*Acquisitions|Brex|Discover Financial Services|purchase price allocation|synergies)", 200, 5000),
        ("Segment Information", r"Note \d+\s*[-—]?\s*Business Segments|Segment Results|Credit Card Business|Consumer Banking Business|Commercial Banking Business|Global Network", 200, 5500),
        ("Regulatory Capital / CET1 / RWA / SCB", r"Common Equity Tier 1|Stress Capital Buffer|Standardized Approach|Basel III", 200, 4500),
        ("Preferred Stock & Share Repurchases", r"Preferred Stock|Stock Repurchase Program|\$16\s*billion|share repurchase", 200, 4000),
        ("Credit Quality / FICO / Delinquencies", r"FICO|660 or below|Subprime|Net charge-off rate", 200, 3500),
        ("Legal / CFPB / Contingencies", r"CFPB|late fee|litigation|interchange|Durbin", 200, 3000),
    ])
    (DATA_DIR / "q3_26_deep_extract.txt").write_text(q3_ext, encoding="utf-8")
    print(f"Saved q3_26_deep_extract.txt ({len(q3_ext):,} chars)")

    # 4. Deep extract FY2025 10-K
    k25 = (DATA_DIR / "fy25_10k.txt").read_text(encoding="utf-8")
    k25_ext = grep_sections(k25, [
        ("Item 1 Business Overview & Employees & Locations", r"Human Capital|full-time|employees|Capital One Caf", 300, 4500),
        ("Discover Acquisition Accounting & Synergies", r"On May 18, 2025|May 2025|Discover acquisition|PCD loans|non-PCD", 300, 5500),
        ("Consolidated Statements of Income FY23-FY25", r"Consolidated Statements of Income\s*\(Dollars in millions", 100, 5500),
        ("Consolidated Balance Sheets FY24-FY25", r"Consolidated Balance Sheets\s*\(Dollars in millions", 100, 5500),
        ("Segment Financial Data FY23-FY25", r"Business Segments\s+We maintain|Segment Results|Credit Card\s+Consumer Banking", 200, 6000),
        ("Geographic Revenue Breakdown (US / Canada / UK)", r"United Kingdom|Canada|Geographic|International Card", 200, 3500),
        ("Capital Ratios / CET1 / RWA FY24-FY25", r"Common Equity Tier 1|Risk-weighted assets|Tangible common equity", 200, 4500),
        ("Preferred Stock Schedule FY25", r"Series I|Series J|Series K|Series L|Series M|Series N|Series O|Preferred Stock", 200, 4000),
        ("Risk Factors Summary", r"Item 1A\.\s*Risk Factors", 100, 6000),
    ])
    (DATA_DIR / "fy25_10k_deep_extract.txt").write_text(k25_ext, encoding="utf-8")
    print(f"Saved fy25_10k_deep_extract.txt ({len(k25_ext):,} chars)")

    # 5. Deep extract 2026 DEF 14A
    proxy = (DATA_DIR / "def14a_2026.txt").read_text(encoding="utf-8")
    proxy_ext = grep_sections(proxy, [
        ("Executive Officers & Richard Fairbank / Andrew Young", r"Richard D\. Fairbank|Andrew M\. Young|Executive Officers|Named Executive Officers", 200, 5000),
        ("Board of Directors & Governance", r"Board of Directors|Director Nominees|Lead Independent Director", 200, 4500),
        ("Beneficial Ownership / Insider Ownership", r"Security Ownership of Certain Beneficial Owners|All directors and executive officers as a group", 200, 4500),
        ("Executive Compensation Summary Table", r"Summary Compensation Table", 200, 5000),
    ])
    (DATA_DIR / "def14a_deep_extract.txt").write_text(proxy_ext, encoding="utf-8")
    print(f"Saved def14a_deep_extract.txt ({len(proxy_ext):,} chars)")


if __name__ == "__main__":
    main()
