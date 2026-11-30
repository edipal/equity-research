import urllib.request, json, re, os
from bs4 import BeautifulSoup

HEADERS = {'User-Agent': 'EquityResearchHarness research@example.com'}
OUT = 'research/companies/PGR/data/filings'
os.makedirs(OUT, exist_ok=True)

def fetch(url):
    req = urllib.request.Request(url, headers=HEADERS)
    with urllib.request.urlopen(req, timeout=30) as r:
        return r.read().decode('utf-8', errors='replace')

def get_filing_index(acc):
    acc_nodash = acc.replace('-', '')
    url = f"https://www.sec.gov/Archives/edgar/data/80661/{acc_nodash}/index.json"
    return json.loads(fetch(url))

def html_to_text(html):
    soup = BeautifulSoup(html, 'html.parser')
    for s in soup(['script', 'style']):
        s.decompose()
    text = soup.get_text('\n')
    lines = [re.sub(r'\s+', ' ', l).strip() for l in text.splitlines()]
    return '\n'.join([l for l in lines if l])

# 1. October 2026 monthly 8-K (2026-11-18: 0000080661-26-000384)
idx = get_filing_index('0000080661-26-000384')
print("=== Oct 2026 8-K files ===")
for item in idx['directory']['item']:
    name = item['name']
    if name.endswith('.htm') and ('ex' in name.lower() or '99' in name.lower() or 'pgr-' in name.lower()):
        print(" ", name)
        html = fetch(f"https://www.sec.gov/Archives/edgar/data/80661/000008066126000384/{name}")
        txt = html_to_text(html)
        with open(f"{OUT}/oct2026_8k_{name}.txt", 'w') as f:
            f.write(txt)

# 2. Check other 2026 non-monthly 8-Ks (leadership / debt / governance)
other_8ks = [
    ('2026-01-28', '0000080661-26-000071', 'pgr-20260126.htm'),
    ('2026-03-26', '0001193125-26-125238', 'd47915d8k.htm'),
    ('2026-05-12', '0000080661-26-000200', 'pgr-20260508.htm'),
    ('2026-06-17', '0000080661-26-000210', 'pgr-20260611.htm'),
    ('2026-08-10', '0000080661-26-000310', 'pgr-20260807.htm'),
]
print("\n=== Other 2026 8-Ks ===")
for dt, acc, doc in other_8ks:
    acc_nd = acc.replace('-', '')
    html = fetch(f"https://www.sec.gov/Archives/edgar/data/80661/{acc_nd}/{doc}")
    txt = html_to_text(html)
    with open(f"{OUT}/8k_{dt}_{doc}.txt", 'w') as f:
        f.write(txt)
    print(f"--- {dt} ({acc}) ---")
    print(txt[:700].replace('\n', ' | '))

# 3. Download Q3 2026 10-Q, FY2025 10-K (incl. Exhibit 13 if AR is Exhibit 13!), and 2026 DEF 14A
for label, acc, doc in [
    ('q3_2026_10q', '0000080661-26-000379', 'pgr-20260930.htm'),
    ('fy2025_10k', '0000080661-26-000086', 'pgr-20251231.htm'),
    ('def14a_2026', '0000080661-26-000099', 'pgr-20260318.htm'),
]:
    acc_nd = acc.replace('-', '')
    html = fetch(f"https://www.sec.gov/Archives/edgar/data/80661/{acc_nd}/{doc}")
    with open(f"{OUT}/{label}.htm", 'w') as f:
        f.write(html)
    txt = html_to_text(html)
    with open(f"{OUT}/{label}.txt", 'w') as f:
        f.write(txt)
    print(f"\nDownloaded {label}: {len(txt):,} chars")

# Check FY2025 10-K index for Exhibit 13 (Annual Report to Shareholders - Progressive often puts full MD&A & financials in Ex 13!)
idx10k = get_filing_index('0000080661-26-000086')
print("\n=== FY2025 10-K Exhibits ===")
for item in idx10k['directory']['item']:
    n = item['name']
    if n.endswith('.htm') and ('ex' in n.lower() or '13' in n.lower() or 'ar' in n.lower()):
        print(" ", n, item.get('size'))
        if '13' in n.lower() or 'ex' in n.lower():
            if int(item.get('size') or 0) > 100000:
                html = fetch(f"https://www.sec.gov/Archives/edgar/data/80661/000008066126000086/{n}")
                with open(f"{OUT}/fy2025_ex_{n}", 'w') as f:
                    f.write(html)
                txt = html_to_text(html)
                with open(f"{OUT}/fy2025_ex_{n}.txt", 'w') as f:
                    f.write(txt)
                print(f"   Downloaded {n}: {len(txt):,} chars")
