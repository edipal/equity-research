import re
from bs4 import BeautifulSoup

OUT = 'research/companies/PGR/data/filings'

print("=== 1. FY2024 EX13: FY2022 IS/CF & FY2023 BS ===")
f24 = open(f'{OUT}/fy2024_core_and_2022.txt').read()
print(f24[:6500])

print("\n=== 2. FY2025 10-K EXECUTIVE OFFICERS ===")
txt10k = open(f'{OUT}/fy2025_10k.txt').read()
m = re.search(r'Information About Our Executive Officers.*?(?=Item 1A|ITEM 1A|Item 2)', txt10k, re.S | re.I)
if not m:
    pos = txt10k.find('Susan Patricia Griffith')
    print(txt10k[pos-100:pos+4000])
else:
    print(m.group(0)[:4500])

print("\n=== 3. DEF 14A OWNERSHIP & SUMMARY COMP (AFTER CHAR 40000) ===")
txtdef = open(f'{OUT}/def14a_2026.txt').read()
body = txtdef[40000:]
for kw in ['Security Ownership of Directors and Executive Officers', 'Summary Compensation Table', 'Board of Directors']:
    idx = body.find(kw)
    if idx >= 0:
        print(f"\n--- DEF 14A: {kw} ---")
        print(body[idx:idx+3000])
