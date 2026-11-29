from bs4 import BeautifulSoup
import re

OUT = 'research/companies/PGR/data/filings'

def extract_tables_by_keyword(html_path, keywords, max_tables=25):
    soup = BeautifulSoup(open(html_path, errors='replace').read(), 'html.parser')
    tables = soup.find_all('table')
    results = []
    for idx, t in enumerate(tables):
        txt = ' '.join(t.get_text(' ').split())
        if len(txt) < 80: continue
        low = txt.lower()
        if any(k.lower() in low for k in keywords):
            # parse rows
            rows = []
            for tr in t.find_all('tr'):
                cells = [' '.join(td.get_text(' ').split()) for td in tr.find_all(['td','th'])]
                cells = [c for c in cells if c not in ('', '$', '%')]
                if cells:
                    rows.append(' | '.join(cells))
            if len(rows) >= 4:
                results.append((idx, rows))
                if len(results) >= max_tables:
                    break
    return results

print("=== FY2025 10-K KEY TABLES ===")
t10k = extract_tables_by_keyword(
    f'{OUT}/fy2025_10k.htm',
    ['Net premiums earned', 'Total assets', 'Operating Activities', 'Policies in Force', 'Personal Lines', 'Long-term debt', 'Combined ratio', 'Fixed-maturity'],
    max_tables=40
)
with open(f'{OUT}/fy2025_10k_tables.txt', 'w') as f:
    for idx, rows in t10k:
        f.write(f"\n--- TABLE {idx} ---\n" + '\n'.join(rows) + '\n')
print(f"Extracted {len(t10k)} tables from FY2025 10-K")

print("=== Q3 2026 10-Q KEY TABLES ===")
t10q = extract_tables_by_keyword(
    f'{OUT}/q3_2026_10q.htm',
    ['Net premiums earned', 'Total assets', 'Operating Activities', 'Policies in Force', 'Personal Lines', 'Long-term debt', 'Combined ratio', 'Fixed-maturity', 'Share repurchases'],
    max_tables=40
)
with open(f'{OUT}/q3_2026_10q_tables.txt', 'w') as f:
    for idx, rows in t10q:
        f.write(f"\n--- TABLE {idx} ---\n" + '\n'.join(rows) + '\n')
print(f"Extracted {len(t10q)} tables from Q3 2026 10-Q")

# Print table summaries (first 2 rows of each)
print("\nFY2025 10-K table headers:")
for idx, rows in t10k:
    print(f"  T{idx}: {rows[0][:100]} // {rows[1][:80] if len(rows)>1 else ''}")

print("\nQ3 2026 10-Q table headers:")
for idx, rows in t10q:
    print(f"  T{idx}: {rows[0][:100]} // {rows[1][:80] if len(rows)>1 else ''}")
