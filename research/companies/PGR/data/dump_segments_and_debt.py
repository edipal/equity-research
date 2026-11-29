from bs4 import BeautifulSoup
import re

OUT = 'research/companies/PGR/data/filings'

def find_tables(html_path, patterns):
    soup = BeautifulSoup(open(html_path, errors='replace').read(), 'html.parser')
    for idx, t in enumerate(soup.find_all('table')):
        rows = []
        for tr in t.find_all('tr'):
            cells = [' '.join(td.get_text(' ').split()) for td in tr.find_all(['td','th'])]
            cells = [c for c in cells if c not in ('', '$', '%')]
            if cells: rows.append(' | '.join(cells))
        full = '\n'.join(rows)
        low = full.lower()
        for label, fn in patterns:
            if fn(low) and len(rows) >= 4:
                print(f"\n*** [{label}] Table {idx} ***")
                print(full[:2200])
                break

print("=== FY2025 EX13: SEGMENTS, PIF, DEBT, INVESTMENTS, DIVIDENDS ===")
find_tables(f'{OUT}/fy2025_d2.htm', [
    ('SEGMENT_NPW_NPE', lambda s: 'personal lines' in s and 'commercial lines' in s and 'net premiums written' in s and '2025' in s),
    ('SEGMENT_CR', lambda s: 'personal lines' in s and 'commercial lines' in s and 'combined ratio' in s and '2025' in s),
    ('PIF_TABLE', lambda s: 'policies in force' in s and 'agency' in s and 'direct' in s),
    ('DEBT_TABLE', lambda s: 'senior notes' in s and ('2027' in s or '2029' in s or '2030' in s or 'carrying value' in s)),
    ('INVESTMENT_COMP', lambda s: 'u.s. government obligations' in s and 'corporate debt' in s),
    ('DIVIDEND_HISTORY', lambda s: 'annual variable' in s and 'declared' in s),
])
