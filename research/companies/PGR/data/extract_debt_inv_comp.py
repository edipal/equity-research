import re
from bs4 import BeautifulSoup

OUT = 'research/companies/PGR/data/filings'

# 1. Debt & Investment Portfolio & Share Repurchases from Q3 2026 10-Q text
q3txt = open(f'{OUT}/q3_2026_10q.txt').read()
for kw in ['Note 4', 'Debt', 'Fixed-Maturity Securities', 'Share Repurchases', 'Policyholder Credit', 'Reinsurance']:
    idx = q3txt.find(kw)
    if idx >= 0:
        print(f"\n=== Q3 10-Q [{kw}] (pos {idx}) ===")
        print(q3txt[idx:idx+1800])

# 2. DEF 14A Summary Comp Table (actual numbers) & Board Chair
def_txt = open(f'{OUT}/def14a_2026.txt').read()
# find second occurrence of Summary Compensation Table
idx1 = def_txt.find('Summary Compensation Table')
idx2 = def_txt.find('Summary Compensation Table', idx1 + 500)
if idx2 >= 0:
    print("\n=== DEF 14A SUMMARY COMP TABLE ===")
    print(def_txt[idx2:idx2+3500])

# Board Chair & Independence
idx_chair = def_txt.find('Lawton W. Fitt')
if idx_chair >= 0:
    print("\n=== DEF 14A BOARD CHAIR ===")
    print(def_txt[idx_chair-200:idx_chair+1200])

# 3. Employees & Agencies from FY2025 10-K Item 1
item1 = open(f'{OUT}/fy2025_10k_item1.txt').read()
for kw in ['Human Capital', 'independent insurance agencies', 'Snapshot', 'Catastrophe', 'Direct', 'Commercial Lines']:
    m = re.search(kw, item1, re.I)
    if m:
        print(f"\n=== ITEM 1 [{kw}] ===")
        print(item1[max(0,m.start()-100):m.start()+1200])
