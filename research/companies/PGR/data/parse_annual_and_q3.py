from bs4 import BeautifulSoup
import re

OUT = 'research/companies/PGR/data/filings'

def extract_all_tables(html_path):
    soup = BeautifulSoup(open(html_path, errors='replace').read(), 'html.parser')
    out = []
    for idx, t in enumerate(soup.find_all('table')):
        rows = []
        for tr in t.find_all('tr'):
            cells = [' '.join(td.get_text(' ').split()) for td in tr.find_all(['td','th'])]
            cells = [c for c in cells if c not in ('', '$', '%')]
            if cells:
                rows.append(' | '.join(cells))
        if len(rows) >= 4:
            full = '\n'.join(rows)
            out.append((idx, rows, full))
    return out

tables25 = extract_all_tables(f'{OUT}/fy2025_d2.htm')
print(f"FY2025 Exhibit 13 total tables: {len(tables25)}")

def dump_matching(tables, name, match_fn, out_file):
    with open(out_file, 'w') as f:
        cnt = 0
        for idx, rows, full in tables:
            low = full.lower()
            if match_fn(low):
                f.write(f"\n=== TABLE {idx} ===\n{full}\n")
                cnt += 1
    print(f"Wrote {cnt} tables to {out_file}")

# 1. Core Financial Statements (IS, BS, CF) in FY2025 Ex13
dump_matching(tables25, 'core_fs',
    lambda s: ('net premiums earned' in s and 'income before income taxes' in s)
           or ('total assets' in s and 'unearned premiums' in s and 'shareholders' in s)
           or ('operating activities' in s and 'investing activities' in s),
    f'{OUT}/fy2025_core_fs.txt')

# 2. Segment, PIF, Combined Ratio, Debt, Investments in FY2025 Ex13
dump_matching(tables25, 'segments_kpis',
    lambda s: ('policies in force' in s)
           or ('personal lines' in s and 'commercial lines' in s and ('combined ratio' in s or 'net premiums written' in s))
           or ('debt consisted of' in s or 'senior notes' in s and 'maturity' in s or 'carrying value' in s and '4.60' in s or '3.20%' in s)
           or ('weighted average credit' in s or 'fixed-maturity' in s and 'duration' in s)
           or ('net premiums written' in s and 'agency' in s and 'direct' in s),
    f'{OUT}/fy2025_segments_kpis.txt')

# 3. FY2024 Ex13 Core BS & Segment for FY2022/FY2023 historicals
tables24 = extract_all_tables(f'{OUT}/fy2024_d2.htm')
print(f"FY2024 Exhibit 13 total tables: {len(tables24)}")
dump_matching(tables24, 'fy24_core',
    lambda s: ('net premiums earned' in s and 'income before income taxes' in s and '2022' in s)
           or ('total assets' in s and 'unearned premiums' in s and '2023' in s)
           or ('operating activities' in s and '2022' in s)
           or ('policies in force' in s and '2022' in s)
           or ('agency' in s and 'direct' in s and '2022' in s and 'net premiums written' in s),
    f'{OUT}/fy2024_core_and_2022.txt')

print("\n--- Preview FY2025 Core FS ---")
print(open(f'{OUT}/fy2025_core_fs.txt').read()[:9000])
