import re
from bs4 import BeautifulSoup

OUT = 'research/companies/PGR/data/filings'

print("=== 1. Q3 2026 10-Q IS (TABLE 12) & BS (TABLE 13) & SEGMENT NPW/PIF ===")
q3t = open(f'{OUT}/q3_2026_10q_tables.txt').read()
m12 = re.search(r'--- TABLE 12 ---.*?(?=--- TABLE 15 ---)', q3t, re.S)
if m12: print(m12.group(0)[:5500])

m54 = re.search(r'--- TABLE 54 ---.*', q3t, re.S)
if m54: print("\n--- Q3 10-Q Tables 54-55 ---\n" + m54.group(0)[:3000])

print("\n=== 2. FY2024 EX13: FY2022 IS, FY2023 BS, FY2022 CF & SEGMENTS ===")
f24 = open(f'{OUT}/fy2024_core_and_2022.txt').read()
print(f24[:7500])

print("\n=== 3. FY2025 10-K EXECUTIVE OFFICERS TABLE (T17) ===")
t10k = open(f'{OUT}/fy2025_10k_tables.txt').read()
m17 = re.search(r'--- TABLE 17 ---.*?(?=--- TABLE 21 ---)', t10k, re.S)
if m17: print(m17.group(0)[:4000])
