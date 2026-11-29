import re

OUT = 'research/companies/PGR/data/filings'

# 1. Read Item 1 Business details (segments, employees, Snapshot, competition, reinsurance)
item1 = open(f'{OUT}/fy2025_10k_item1.txt').read()
print("=== ITEM 1 KEY SECTIONS ===")
for kw in ['Commercial Lines', 'Property', 'Snapshot', 'Human Capital', 'employees', 'Reinsurance', 'Competition', 'independent']:
    m = re.search(kw, item1, re.I)
    if m:
        start = max(0, m.start() - 100)
        print(f"\n--- Keyword: {kw} (pos {m.start()}) ---")
        print(item1[start:start+1400])

# 2. Executive Officers table from FY2025 10-K
txt10k = open(f'{OUT}/fy2025_10k.txt').read()
pos = txt10k.find('Susan Patricia Griffith')
if pos > 0:
    print("\n=== FY2025 10-K EXECUTIVE OFFICERS ===")
    print(txt10k[pos-200:pos+4500])

# 3. DEF 14A Beneficial Ownership, Board, Summary Comp (skip TOC by searching after pos 15000)
txtdef = open(f'{OUT}/def14a_2026.txt').read()
body = txtdef[15000:]
for kw in ['Security Ownership of Directors and Executive Officers', 'Summary Compensation Table', 'Board Diversity', 'Director Nominees', 'Annual Variable Dividend']:
    idx = body.lower().find(kw.lower())
    if idx >= 0:
        print(f"\n=== DEF 14A: {kw} ===")
        print(body[idx:idx+2800])
