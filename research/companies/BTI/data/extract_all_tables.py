#!/usr/bin/env python3
"""Extract exact audited financial tables, category/region splits, ITC stake, CCAA, shares, debt, and governance."""
import re
from pathlib import Path

BASE = Path("/home/antigravity/edipal/equity-research/research/companies/BTI/data")
h1 = (BASE / "h1_2026_full.txt").read_text().splitlines()
f20 = (BASE / "fy2025_20f_full.txt").read_text().splitlines()

out = []
def add(title, lines_slice):
    out.append(f"\n{'='*80}\n{title}\n{'='*80}")
    out.extend(lines_slice)

# 1. Nov 2, 2026 TVR
add("1. TVR Nov 2, 2026", (BASE / "6k_2026-11-02_001150_ex99-1.htm.txt").read_text().splitlines())

# 2. H1 2026 Income Statement (lines 695-765)
add("2. H1 2026 GROUP INCOME STATEMENT", [f"{i}: {h1[i]}" for i in range(695, 765)])

# 3. H1 2026 Category Revenue & Volumes (lines 2285-2388)
add("3. H1 2026 CATEGORY REVENUE & VOLUMES & ADJ OP PROFIT", [f"{i}: {h1[i]}" for i in range(2285, 2388)])

# 4. H1 2026 Category Performance Modern Oral & Vapour (lines 290-370)
add("4. H1 2026 MODERN ORAL & VAPOUR COMMENTARY", [f"{i}: {h1[i]}" for i in range(290, 370)])

# 5. H1 2026 Segmental & Adjusting Items & Notes (lines 980-1200)
add("5. H1 2026 SEGMENTAL & ADJUSTING ITEMS & ITC", [f"{i}: {h1[i]}" for i in range(980, 1200)])

# 6. H1 2026 Borrowings, Lease Liabilities, Cash Generated from Operations, Canada CCAA (search)
def search_context(lines, pattern, before=2, after=28, max_hits=6):
    res = []
    hits = 0
    for idx, l in enumerate(lines):
        if re.search(pattern, l, re.I):
            res.append(f"--- Hit L{idx} ---")
            for j in range(max(0, idx - before), min(len(lines), idx + after)):
                res.append(f"{j}: {lines[j]}")
            hits += 1
            if hits >= max_hits:
                break
    return res

add("6. H1 2026 FREE CASH FLOW & ADJ NET DEBT & LEVERAGE", search_context(h1, r"Adjusted net debt|Free cash flow|Cash conversion", before=1, after=25, max_hits=6))

# 7. FY2025 20-F Key Searches
add("7. FY2025 20-F GROUP INCOME STATEMENT", search_context(f20, r"^Group Income Statement$|^For the years ended 31 December.*2025.*2024", before=2, after=45, max_hits=3))
add("8. FY2025 20-F GROUP BALANCE SHEET", search_context(f20, r"^Group Balance Sheet$", before=1, after=65, max_hits=2))
add("9. FY2025 20-F GROUP CASH FLOW STATEMENT", search_context(f20, r"^Group Statement of Cash Flows$", before=1, after=65, max_hits=2))
add("10. FY2025 20-F CATEGORY REVENUE & VOLUMES", search_context(f20, r"Disaggregation of revenue|Revenue by category|New Categories.*Vapour|Combustibles.*9,", before=2, after=40, max_hits=5))
add("11. FY2025 20-F SEGMENTAL REGION REV & PROFIT", search_context(f20, r"Segmental analyses|U\.S\.\s*\|\s*AME\s*\|\s*APMEA|Total Group.*25,610", before=2, after=45, max_hits=5))
add("12. FY2025 20-F ITC LIMITED & ITC HOTELS NOTE", search_context(f20, r"ITC Ltd|ITC Limited|Tobacco Manufacturers \(India\)|313\.0 million|percentage.*ITC", before=2, after=25, max_hits=8))
add("13. FY2025 20-F BORROWINGS & HYBRID BONDS & LEASE", search_context(f20, r"Perpetual hybrid bonds|Weighted average interest rate|Maturity.*borrowings|Lease liabilities", before=2, after=25, max_hits=6))
add("14. FY2025 20-F EMPLOYEES & SHARES & RSU", search_context(f20, r"average number of employees|Weighted average number of shares|Share-based payments|Diluted earnings per share", before=2, after=20, max_hits=6))

summary_path = BASE / "extracted_filings_summary.txt"
summary_path.write_text("\n".join(out))
print(f"Wrote {summary_path} ({len(out):,} lines, {summary_path.stat().st_size:,} bytes)")
