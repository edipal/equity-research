import re
from bs4 import BeautifulSoup

OUT = 'research/companies/PGR/data/filings'

print("=== 1. Q3 2026 10-Q TABLE 12 (IS) & TABLE 13 (BS) ===")
q3t = open(f'{OUT}/q3_2026_10q_tables.txt').read()
t12 = q3t.split('--- TABLE 12 ---')[1].split('--- TABLE 13 ---')[0]
t13 = q3t.split('--- TABLE 13 ---')[1].split('--- TABLE 15 ---')[0]
print(t12[:3200])
print("\n--- TABLE 13 (BS) ---")
print(t13[:3200])

print("\n=== 2. Q3 2026 10-Q TABLE 54-55 (SEGMENT NPW/NPE/PIF) ===")
if '--- TABLE 54 ---' in q3t:
    print(q3t.split('--- TABLE 54 ---')[1][:3000])

print("\n=== 3. FY2022 TOP OF IS & SEGMENT NPE FROM FY2024 EX13 ===")
f24 = open(f'{OUT}/fy2024_core_and_2022.txt').read()
print(f24[:2000])

print("\n=== 4. EMPLOYEE COUNT & REINSURANCE & DEBT FROM 10-K / 10-Q ===")
item1 = open(f'{OUT}/fy2025_10k_item1.txt').read()
m_emp = re.search(r'.{0,200}employees.{0,400}', item1, re.I | re.S)
# find number near 'employees'
for m in re.finditer(r'\b\d{2},\d{3}\b', item1):
    print("Number in Item1:", item1[max(0,m.start()-80):m.end()+120].replace('\n',' '))

# Debt table in Q3 2026 10-Q
q3soup = BeautifulSoup(open(f'{OUT}/q3_2026_10q.htm', errors='replace').read(), 'html.parser')
for idx, t in enumerate(q3soup.find_all('table')):
    txt = ' '.join(t.get_text(' ').split())
    if ('4.60%' in txt or '5.15%' in txt) and ('2031' in txt or '2036' in txt or '2027' in txt):
        rows = [' | '.join([c for c in [' '.join(td.get_text(' ').split()) for td in tr.find_all(['td','th'])] if c not in ('','$','%')]) for tr in t.find_all('tr')]
        print(f"\n--- Q3 10-Q DEBT TABLE {idx} ---")
        print('\n'.join([r for r in rows if r])[:2500])
        break

# Investment portfolio table in Q3 2026 10-Q
for idx, t in enumerate(q3soup.find_all('table')):
    txt = ' '.join(t.get_text(' ').split())
    if 'u.s. government obligations' in txt.lower() and 'corporate debt' in txt.lower() and '94,372' in txt:
        rows = [' | '.join([c for c in [' '.join(td.get_text(' ').split()) for td in tr.find_all(['td','th'])] if c not in ('','$','%')]) for tr in t.find_all('tr')]
        print(f"\n--- Q3 10-Q INVESTMENT COMPOSITION TABLE {idx} ---")
        print('\n'.join([r for r in rows if r])[:2500])
        break

# Summary Comp Table in DEF 14A HTML
defsoup = BeautifulSoup(open(f'{OUT}/def14a_2026.htm', errors='replace').read(), 'html.parser')
for idx, t in enumerate(defsoup.find_all('table')):
    txt = ' '.join(t.get_text(' ').split())
    if 'Susan Patricia Griffith' in txt and 'Stock Awards' in txt and 'Salary' in txt:
        rows = [' | '.join([c for c in [' '.join(td.get_text(' ').split()) for td in tr.find_all(['td','th'])] if c not in ('','$','%')]) for tr in t.find_all('tr')]
        print(f"\n--- DEF 14A SUMMARY COMP TABLE {idx} ---")
        print('\n'.join([r for r in rows if r])[:2500])
        break
