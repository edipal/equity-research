import urllib.request, json, re, os
from bs4 import BeautifulSoup

HEADERS = {'User-Agent': 'EquityResearchHarness research@example.com'}
OUT = 'research/companies/PGR/data/filings'

for yr, acc in [('2025', '0000080661-26-000086'), ('2024', '0000080661-25-000007')]:
    acc_nd = acc.replace('-', '')
    idx = json.loads(urllib.request.urlopen(urllib.request.Request(f'https://www.sec.gov/Archives/edgar/data/80661/{acc_nd}/index.json', headers=HEADERS), timeout=20).read().decode())
    print(f"\n=== FY{yr} 10-K large files (>80KB) ===")
    for it in idx['directory']['item']:
        sz = int(it.get('size') or 0)
        if sz > 80000 and it['name'].endswith(('.htm', '.html')):
            print(f"  {it['name']:45s} {sz:>10,d}")
            if '13' in it['name'] or 'shareholder' in it['name'].lower() or 'ar' in it['name'].lower() or (yr=='2024' and 'pgr-20241231.htm' in it['name']):
                html = urllib.request.urlopen(urllib.request.Request(f'https://www.sec.gov/Archives/edgar/data/80661/{acc_nd}/{it["name"]}', headers=HEADERS), timeout=30).read().decode('utf-8', errors='replace')
                with open(f'{OUT}/fy{yr}_{it["name"]}', 'w') as f:
                    f.write(html)
                soup = BeautifulSoup(html, 'html.parser')
                for s in soup(['script','style']): s.decompose()
                txt = '\n'.join([re.sub(r'\s+', ' ', l).strip() for l in soup.get_text('\n').splitlines() if l.strip()])
                with open(f'{OUT}/fy{yr}_{it["name"]}.txt', 'w') as f:
                    f.write(txt)
                print(f"    -> Downloaded {len(txt):,} chars")

# Also print chars 6500-14000 of oct 2026 8-K
oct_txt = open(f'{OUT}/oct2026_8k_pgr202610ex99earningsrelea.htm.txt').read()
print("\n=== OCT 2026 8-K PAGES 5-8 ===")
print(oct_txt[6500:15000])
