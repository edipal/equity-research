import re

OUT = 'research/companies/PGR/data/filings'

print("=== 1. FY2025 10-K EXECUTIVE OFFICERS & ITEM 1 BUSINESS ===")
txt10k = open(f'{OUT}/fy2025_10k.txt').read()
m_exec = re.search(r'Information About Our Executive Officers.*?(?=ITEM 1A|Item 1A|ITEM 2|Item 2|PART II)', txt10k, re.S)
if m_exec:
    print("--- Executive Officers (10-K) ---")
    print(m_exec.group(0)[:5000])

m_item1 = re.search(r'ITEM 1\.\s*BUSINESS(.*?)(?=ITEM 1A\.|Item 1A\.)', txt10k, re.S | re.I)
if m_item1:
    with open(f'{OUT}/fy2025_10k_item1.txt', 'w') as f:
        f.write(m_item1.group(1))
    print(f"\nSaved Item 1 Business: {len(m_item1.group(1)):,} chars")
    print(m_item1.group(1)[:4000])

print("\n=== 2. 2026 DEF 14A: BOARD, OWNERSHIP, EXEC COMP ===")
txtdef = open(f'{OUT}/def14a_2026.txt').read()
for label, pat in [
    ('Security Ownership / Beneficial Ownership', r'SECURITY OWNERSHIP OF CERTAIN BENEFICIAL OWNERS.*?(?=EXECUTIVE COMPENSATION|COMPENSATION DISCUSSION|PROPOSAL)'),
    ('Summary Compensation Table', r'Summary Compensation Table.*?(?=Grants of Plan-Based|Outstanding Equity)'),
    ('Board Composition / Nominees', r'PROPOSAL 1.*?ELECTION OF DIRECTORS.*?(?=PROPOSAL 2|CORPORATE GOVERNANCE)'),
]:
    m = re.search(pat, txtdef, re.S | re.I)
    if m:
        print(f"\n--- {label} (len={len(m.group(0))}) ---")
        print(m.group(0)[:3500])
