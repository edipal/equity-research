#!/usr/bin/env python3
"""Deep extraction of Citigroup financial statements, segments, capital, Banamex, consent orders, and leadership."""

import re
from pathlib import Path

DATA = Path("research/companies/C/data")


def clean_txt(path: Path) -> str:
    txt = path.read_text(errors="ignore")
    txt = re.sub(r"[\u200b\xa0]+", " ", txt)
    txt = re.sub(r"\n\s*\n+", "\n", txt)
    return txt


def find_snippets(txt: str, pattern: str, before=200, after=3000, max_hits=3):
    hits = []
    for m in re.finditer(pattern, txt, re.IGNORECASE):
        s = max(0, m.start() - before)
        e = min(len(txt), m.end() + after)
        hits.append(txt[s:e])
        if len(hits) >= max_hits:
            break
    return hits


def main():
    q3_10q = clean_txt(DATA / "q3_26_10q.txt")
    fy25_10k = clean_txt(DATA / "fy25_10k.txt")
    q3_supp = clean_txt(DATA / "8k_2026_10_13_c-ex99d2.txt")
    q3_rel = clean_txt(DATA / "8k_2026_10_13_c-ex99d1.txt")
    def14a = clean_txt(DATA / "def14a_2026.txt")

    out = []
    def add(title, content):
        out.append(f"\n{'='*80}\n### {title}\n{'='*80}\n{content}\n")

    # 1. Q3 2026 Earnings Release Top (Jane Fraser Commentary + Consolidated Table + Banking)
    add("Q3 2026 RELEASE: TOP (CEO COMMENTARY & CONSOLIDATED)", q3_rel[:7500])
    idx_bk = q3_rel.find("Banking\n($ in millions")
    if idx_bk == -1:
        idx_bk = q3_rel.find("Investment Banking")
    add("Q3 2026 RELEASE: BANKING", q3_rel[max(0, idx_bk-300):idx_bk+4500])

    # 2. Q3 2026 10-Q: Consolidated Statements (IS, BS, CF)
    for label, pat, span in [
        ("Q3 2026 10-Q: CONSOLIDATED STATEMENT OF INCOME", r"CONSOLIDATED STATEMENT OF INCOME\s*\(Unaudited\)", 5500),
        ("Q3 2026 10-Q: CONSOLIDATED BALANCE SHEET", r"CONSOLIDATED BALANCE SHEET\s*\(Unaudited\)", 6500),
        ("Q3 2026 10-Q: CONSOLIDATED STATEMENT OF CASH FLOWS", r"CONSOLIDATED STATEMENT OF CASH FLOWS\s*\(Unaudited\)", 6500),
        ("Q3 2026 10-Q: REGULATORY CAPITAL & SCB", r"Stress Capital Buffer|Standardized Approach.*CET1|CET1 Capital ratio", 4500),
        ("Q3 2026 10-Q: SEGMENT REORGANIZATION & NOTE 3", r"Realignment|U\.S\. Consumer Cards|Operating Segments", 5500),
        ("Q3 2026 10-Q: BANAMEX / MEXICO / RUSSIA / POLAND", r"Banamex|Grupo Financiero Banamex|Chico Pardo|Fernando Chico", 5000),
        ("Q3 2026 10-Q: CONSENT ORDER / TRANSFORMATION", r"Consent Order|OCC|Federal Reserve Board.*order", 3500),
        ("Q3 2026 10-Q: DILUTED EPS & SHARES (NOTE)", r"EARNINGS PER SHARE|Weighted-average common shares", 3500),
        ("Q3 2026 10-Q: DTA / INCOME TAXES", r"Deferred Tax Assets|DTAs", 3000),
    ]:
        hits = find_snippets(q3_10q, pat, before=150, after=span, max_hits=2)
        for i, h in enumerate(hits):
            add(f"{label} [hit {i+1}]", h)

    # 3. Q3 2026 Supplement: Key summary pages (pages 1-8 + capital + TBV + segments)
    add("Q3 2026 SUPPLEMENT: FIRST 14000 CHARS", q3_supp[:14000])
    for label, pat, span in [
        ("Q3 2026 SUPPLEMENT: CAPITAL / CET1 / RWA / TBVPS", r"Tangible Common Equity|Common Equity Tier 1 Capital|Risk-Weighted Assets", 5500),
        ("Q3 2026 SUPPLEMENT: SHARE REPURCHASES & PAYOUT", r"Common share repurchases|Payout ratio", 3000),
    ]:
        hits = find_snippets(q3_supp, pat, before=200, after=span, max_hits=2)
        for i, h in enumerate(hits):
            add(f"{label} [hit {i+1}]", h)

    # 4. FY2025 10-K: Consolidated IS, BS, CF, Segment Note, Geographic Revenue, SBC, DTA, Risk Factors
    for label, pat, span in [
        ("FY2025 10-K: CONSOLIDATED STATEMENT OF INCOME", r"CONSOLIDATED STATEMENT OF INCOME\n", 5500),
        ("FY2025 10-K: CONSOLIDATED BALANCE SHEET", r"CONSOLIDATED BALANCE SHEET\n", 6500),
        ("FY2025 10-K: CONSOLIDATED STATEMENT OF CASH FLOWS", r"CONSOLIDATED STATEMENT OF CASH FLOWS\n", 6500),
        ("FY2025 10-K: GEOGRAPHIC REVENUES", r"North America.*International|Geographic Distribution|Revenues by region", 4000),
        ("FY2025 10-K: STOCK-BASED COMPENSATION", r"Incentive Plans|Share-based compensation|stock-based compensation expense", 3000),
        ("FY2025 10-K: DEFERRED TAX ASSETS", r"Deferred Tax Assets.*valuation allowance|Components of Net Deferred Tax", 3500),
        ("FY2025 10-K: REGULATORY CAPITAL TABLE", r"Citigroup’s Regulatory Capital|Basel III Standardized", 4500),
    ]:
        hits = find_snippets(fy25_10k, pat, before=150, after=span, max_hits=2)
        for i, h in enumerate(hits):
            add(f"{label} [hit {i+1}]", h)

    # 5. DEF 14A 2026: Executive Officers & Compensation
    for label, pat, span in [
        ("DEF 14A 2026: NAMED EXECUTIVE OFFICERS / LEADERSHIP", r"Jane Fraser|Mark Mason|Gonzalo Luchetti|Viswas Raghavan|Andy Sieg|Shahmir Khaliq", 4500),
    ]:
        hits = find_snippets(def14a, pat, before=200, after=span, max_hits=3)
        for i, h in enumerate(hits):
            add(f"{label} [hit {i+1}]", h)

    dest = DATA / "c_deep_extracts.txt"
    dest.write_text("\n".join(out))
    print(f"Wrote {dest} ({len(dest.read_text()):,} chars)")


if __name__ == "__main__":
    main()
