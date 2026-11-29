import re

OUT = 'research/companies/PGR/data/filings'

print("=== OCT 2026 8-K SECOND HALF ===")
oct_txt = open(f'{OUT}/oct2026_8k_pgr202610ex99earningsrelea.htm.txt').read()
print(oct_txt[6800:])

print("\n=== JAN 2026 8-K & MAR 2026 8-K ===")
for fn in ['8k_2026-01-28_pgr-20260126.htm.txt', '8k_2026-03-26_d47915d8k.htm.txt']:
    txt = open(f'{OUT}/{fn}').read()
    m = re.search(r'Item\s+\d+\.\d+.*', txt, re.S)
    print(f"*** {fn} ***")
    body = m.group(0) if m else txt
    print(body[:2000])
