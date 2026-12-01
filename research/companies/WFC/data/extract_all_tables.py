#!/usr/bin/env python3
"""Print clean, complete historical WFC financial tables for FY21-FY25 + 9M26/Q3-26 from SEC filings & XBRL."""
import json
import re
from pathlib import Path

BASE = Path("/home/antigravity/edipal/equity-research/research/companies/WFC/data")
sup = (BASE / "q3_26_supplement.txt").read_text().splitlines()
fy25 = (BASE / "fy25_ar.txt").read_text().splitlines()
q3 = (BASE / "q3_26_10q.txt").read_text().splitlines()
def14a = (BASE / "def14a_2026.txt").read_text().splitlines()

def show_lines(lines, start, end, header):
    print(f"\n==================== {header} ====================")
    for i in range(start, min(end, len(lines))):
        if lines[i].strip():
            print(f"{i:04d}: {lines[i]}")

# 1. Supplement Consolidated IS (L123-173) and BS (L174-230)
show_lines(sup, 123, 174, "Q3 2026 SUP: CONSOLIDATED INCOME STATEMENT")
show_lines(sup, 174, 228, "Q3 2026 SUP: CONSOLIDATED BALANCE SHEET")

# 2. Supplement 4 Segments (CBL, CB, CIB)
show_lines(sup, 378, 425, "Q3 2026 SUP: CBL")
show_lines(sup, 470, 515, "Q3 2026 SUP: CB")
show_lines(sup, 520, 565, "Q3 2026 SUP: CIB")

# 3. Supplement Credit Quality (L730-810)
show_lines(sup, 730, 815, "Q3 2026 SUP: NCO & ACL")

# 4. Find FY25 AR Consolidated IS, BS, CF, Segments, Geography, Headcount, Branches, Reg Cap
def find_and_show(lines, pat, count=45, max_hits=1, header=""):
    hits = 0
    i = 0
    while i < len(lines) and hits < max_hits:
        if re.search(pat, lines[i], re.I):
            show_lines(lines, max(0, i-1), i+count, f"{header} (L{i})")
            hits += 1
            i += count
        else:
            i += 1

find_and_show(fy25, r"^Consolidated Statement of Income$", 60, 1, "FY25 AR: CONSOLIDATED IS (FY23-25)")
find_and_show(fy25, r"^Consolidated Balance Sheet$", 60, 1, "FY25 AR: CONSOLIDATED BS (FY24-25)")
find_and_show(fy25, r"^Consolidated Statement of Cash Flows$", 70, 1, "FY25 AR: CONSOLIDATED CF (FY23-25)")
find_and_show(fy25, r"Table\s+\d+:\s*Operating Segment Results|Operating Segment Results.*2025", 45, 2, "FY25 AR: OPERATING SEGMENTS (FY23-25)")
find_and_show(fy25, r"Table 1:\s*Summary Financial Data|Selected Financial Data", 55, 1, "FY25 AR: SUMMARY FINANCIAL DATA")
find_and_show(fy25, r"Foreign.*Revenue|International.*Revenue|Note\s+\d+.*Operating Segments|Revenue.*United States", 30, 2, "FY25 AR: GEOGRAPHIC / FOREIGN DISCLOSURE")
find_and_show(q3, r"Table 28: Risk-Based Capital Requirements", 35, 1, "Q3 10-Q: TABLE 28 SCB & GSIB")
find_and_show(q3, r"CRE office|Office.*allowance for credit losses|allowance for credit losses.*office", 25, 2, "Q3 10-Q: CRE OFFICE ACL")
find_and_show(def14a, r"Charles W\. Scharf.*Chief Executive|Our Executive Officers|2025 Summary Compensation Table", 40, 2, "DEF 14A: COMP & LEADERSHIP")
