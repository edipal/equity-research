import urllib.request, json, re, os
from bs4 import BeautifulSoup
import openpyxl

HEADERS = {'User-Agent': 'EquityResearchHarness research@example.com'}
OUT = 'research/companies/PGR/data/filings'

def dl(url, path):
    req = urllib.request.Request(url, headers=HEADERS)
    data = urllib.request.urlopen(req, timeout=30).read()
    with open(path, 'wb') as f:
        f.write(data)
    return len(data)

# Check FY2025 10-K non-R files
idx25 = json.loads(urllib.request.urlopen(urllib.request.Request('https://www.sec.gov/Archives/edgar/data/80661/000008066126000086/index.json', headers=HEADERS), timeout=20).read().decode())
print("=== FY2025 10-K non-R large files ===")
for it in idx25['directory']['item']:
    n = it['name']
    sz = int(it.get('size') or 0)
    if not re.match(r'^R\d+\.htm$', n) and sz > 50000:
        print(f"  {n:45s} {sz:>10,d}")
        if n in ('Financial_Report.xlsx',) or '_d2.htm' in n or 'exhibit13' in n.lower():
            dl(f'https://www.sec.gov/Archives/edgar/data/80661/000008066126000086/{n}', f'{OUT}/fy2025_{n}')
            print(f"    -> Downloaded fy2025_{n}")

# Download Financial_Report.xlsx for Q3 2026 10-Q and FY2024 10-K and FY2023 10-K
for label, acc in [
    ('q3_2026', '0000080661-26-000379'),
    ('fy2024', '0000080661-25-000007'),
]:
    acc_nd = acc.replace('-', '')
    try:
        sz = dl(f'https://www.sec.gov/Archives/edgar/data/80661/{acc_nd}/Financial_Report.xlsx', f'{OUT}/{label}_Financial_Report.xlsx')
        print(f"Downloaded {label}_Financial_Report.xlsx: {sz:,d} bytes")
    except Exception as e:
        print(f"Failed {label}: {e}")

# Convert fy2025 d2 html to text if present
for fn in os.listdir(OUT):
    if fn.startswith('fy2025_') and '_d2.htm' in fn:
        html = open(f'{OUT}/{fn}', errors='replace').read()
        soup = BeautifulSoup(html, 'html.parser')
        for s in soup(['script','style']): s.decompose()
        txt = '\n'.join([re.sub(r'\s+', ' ', l).strip() for l in soup.get_text('\n').splitlines() if l.strip()])
        with open(f'{OUT}/fy2025_ex13_annual_report.txt', 'w') as f:
            f.write(txt)
        print(f"Converted {fn} -> fy2025_ex13_annual_report.txt ({len(txt):,} chars)")

# Print sheet names of fy2025_Financial_Report.xlsx and q3_2026_Financial_Report.xlsx
for fn in ['fy2025_Financial_Report.xlsx', 'q3_2026_Financial_Report.xlsx']:
    p = f'{OUT}/{fn}'
    if os.path.exists(p):
        wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
        print(f"\n=== Sheets in {fn} ({len(wb.sheetnames)}) ===")
        print(wb.sheetnames[:30])
        wb.close()
