import os, re

OUT = 'research/companies/PGR/data/filings'

print("========== 1. REMAINDER OF OCT 2026 8-K ==========")
oct_txt = open(f'{OUT}/oct2026_8k_pgr202610ex99earningsrelea.htm.txt').read()
print(oct_txt[6800:])

print("\n========== 2. 2026 NON-MONTHLY 8-KS (FULL ITEMS) ==========")
for fn in sorted(os.listdir(OUT)):
    if fn.startswith('8k_2026'):
        txt = open(f'{OUT}/{fn}').read()
        m = re.search(r'Item\s+\d+\.\d+.*', txt, re.S)
        print(f"\n*** {fn} ***")
        if m:
            body = m.group(0)
            sig = body.find('SIGNATURES')
            print(body[:sig if sig > 0 else 2500])
