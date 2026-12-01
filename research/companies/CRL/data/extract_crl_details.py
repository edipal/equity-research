#!/usr/bin/env python3
"""Extract complete FY2021-FY2025 financial statements, segment/geo breakdowns, equity awards, debt, legal, and DEF14A details."""
from __future__ import annotations

import re
from pathlib import Path

DATA_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/CRL/data")

def show_matching_tables(path: Path, patterns: list[str], max_chars: int = 40000):
    txt = path.read_text(encoding="utf-8")
    blocks = txt.split("\n=== TABLE ")
    out = []
    for b in blocks[1:]:
        if any(re.search(p, b, re.I) for p in patterns):
            out.append("=== TABLE " + b)
    res = "\n".join(out)
    return res[:max_chars]

def grep_context(path: Path, pattern: str, before: int = 2, after: int = 25, max_hits: int = 5):
    lines = path.read_text(encoding="utf-8").splitlines()
    hits = []
    for i, ln in enumerate(lines):
        if re.search(pattern, ln, re.I):
            s = max(0, i - before)
            e = min(len(lines), i + after)
            hits.append(f"--- LINE {i+1} ---\n" + "\n".join(lines[s:e]))
            if len(hits) >= max_hits:
                break
    return "\n\n".join(hits)

def main():
    # 1. FY2025 10-K core statements + segment + geo + equity awards + debt
    t25 = DATA_DIR / "tables_10K_FY2025.txt"
    t23 = DATA_DIR / "tables_10K_FY2023.txt"

    (DATA_DIR / "extracted_10K_FY2025_core.txt").write_text(
        show_matching_tables(t25, [
            r"Service revenue",
            r"Cash and cash equivalents",
            r"Cash flows relating to operating",
            r"United States",
            r"Europe",
            r"Discovery and Safety Assessment",
            r"4\.25.*Senior Notes",
            r"Weighted-Average Exercise Price",
            r"Nonvested",
            r"Restricted Stock",
            r"Performance Share",
        ], max_chars=90000),
        encoding="utf-8",
    )

    (DATA_DIR / "extracted_10K_FY2023_core.txt").write_text(
        show_matching_tables(t23, [
            r"Service revenue",
            r"Cash and cash equivalents",
            r"Cash flows relating to operating",
            r"United States",
            r"Discovery and Safety Assessment",
        ], max_chars=60000),
        encoding="utf-8",
    )

    # 2. Extract specific prose sections from 10K_FY2025.txt and 10Q_2026-09-26.txt
    k25 = DATA_DIR / "10K_FY2025.txt"
    q3 = DATA_DIR / "10Q_2026-09-26.txt"
    d14 = DATA_DIR / "DEF14A_2026.txt"

    notes = []
    notes.append("### Q3 2026 10-Q COVER PAGE SHARES ###\n" + grep_context(q3, r"shares of common stock outstanding|Common stock.*outstanding", 2, 10, 3))
    notes.append("### Q3 2026 10-Q BACKLOG / DSA BOOKINGS ###\n" + grep_context(q3, r"backlog|book-to-bill|remaining performance obligation", 2, 15, 5))
    notes.append("### Q3 2026 10-Q CREDIT FACILITY & DEBT RATES ###\n" + grep_context(q3, r"Revolving Facility|Credit Facility|weighted.average interest rate|SOFR", 2, 20, 5))
    notes.append("### Q3 2026 10-Q SHARE REPURCHASE ###\n" + grep_context(q3, r"repurchase program|authorization", 2, 15, 4))
    notes.append("### FY2025 10-K DOJ / NHP / LEGAL ###\n" + grep_context(k25, r"Department of Justice|Cambodia|subpoena|non-human primate", 2, 20, 6))
    notes.append("### FY2025 10-K EMPLOYEES & FACILITIES ###\n" + grep_context(k25, r"employees|science professionals|facilities", 2, 15, 5))
    notes.append("### FY2025 10-K GEOGRAPHIC REVENUE ###\n" + grep_context(k25, r"Geographic Information|United States.*Canada.*Europe", 2, 30, 3))
    notes.append("### FY2025 10-K CUSTOMERS & CONCENTRATION ###\n" + grep_context(k25, r"single customer|top 20|biotechnology|global biopharmaceutical", 2, 15, 4))
    notes.append("### FY2025 10-K STOCK OPTIONS / RSUs / PSUs ###\n" + grep_context(k25, r"Stock Options|Restricted Stock Units|Performance Share Units", 2, 30, 5))
    notes.append("### FY2025 10-K GOODWILL IMPAIRMENT 2024 & 2025 ###\n" + grep_context(k25, r"goodwill impairment|CDMO.*impairment", 2, 20, 4))

    (DATA_DIR / "extracted_key_notes.txt").write_text("\n\n".join(notes), encoding="utf-8")

    # 3. Extract DEF 14A executive & board info
    def_notes = []
    def_notes.append("### DEF14A EXECUTIVES ###\n" + grep_context(d14, r"Birgit Girshick|Glenn Coleman|James C\. Foster|Shannon Parisotto|Matthew L\. Daniel|Joseph W\. LaPlume", 2, 25, 8))
    def_notes.append("### DEF14A BOARD & ELLIOTT ###\n" + grep_context(d14, r"Martin Mackay|Elliott|Cooperation Agreement|independent", 2, 20, 6))
    def_notes.append("### DEF14A BENEFICIAL OWNERSHIP ###\n" + grep_context(d14, r"Beneficial Ownership|all directors and executive officers as a group|BlackRock|Vanguard", 2, 30, 4))
    (DATA_DIR / "extracted_def14a.txt").write_text("\n\n".join(def_notes), encoding="utf-8")
    print("DONE extracting core tables and notes.")

if __name__ == "__main__":
    main()
