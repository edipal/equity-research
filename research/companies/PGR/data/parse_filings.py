import os, re, json, urllib.request
from bs4 import BeautifulSoup

OUT = 'research/companies/PGR/data/filings'
HEADERS = {'User-Agent': 'EquityResearchHarness research@example.com'}

# Check full 10-K directory listing for Exhibit 13
req = urllib.request.Request('https://www.sec.gov/Archives/edgar/data/80661/000008066126000086/index.json', headers=HEADERS)
idx = json.loads(urllib.request.urlopen(req, timeout=20).read().decode())
print("=== Large files in FY2025 10-K ===")
for it in idx['directory']['item']:
    sz = int(it.get('size') or 0)
    if sz > 50000 and it['name'].endswith('.htm'):
        print(f"  {it['name']:45s} {sz:>10,d}")

# Download Exhibit 13 if named something else (like pgr-20251231_ar or similar)
for it in idx['directory']['item']:
    n = it['name']
    if ('13' in n or 'annual' in n.lower() or 'ar' in n.lower()) and n.endswith('.htm') and int(it.get('size') or 0) > 100000:
        print("Downloading extra 10-K file:", n)
        html = urllib.request.urlopen(urllib.request.Request(f'https://www.sec.gov/Archives/edgar/data/80661/000008066126000086/{n}', headers=HEADERS), timeout=30).read().decode('utf-8', errors='replace')
        soup = BeautifulSoup(html, 'html.parser')
        for s in soup(['script','style']): s.decompose()
        txt = '\n'.join([re.sub(r'\s+', ' ', l).strip() for l in soup.get_text('\n').splitlines() if l.strip()])
        with open(f'{OUT}/fy2025_extra_{n}.txt', 'w') as f:
            f.write(txt)
        print("  Saved:", len(txt), "chars")

print("\n=== OTHER 2026 8-K BODIES ===")
for fn in sorted(os.listdir(OUT)):
    if fn.startswith('8k_2026'):
        txt = open(f'{OUT}/{fn}').read()
        # find Item
        m = re.search(r'Item\s+\d+\.\d+.*', txt, re.S)
        print(f"\n*** {fn} ***")
        print(m.group(0)[:1800] if m else txt[500:1800])

print("\n=== OCT 2026 MONTHLY EARNINGS RELEASE (EX 99) ===")
oct_txt = open(f'{OUT}/oct2026_8k_pgr202610ex99earningsrelea.htm.txt').read()
print(oct_txt[:7000])
