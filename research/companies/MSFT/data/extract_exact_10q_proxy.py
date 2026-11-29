from pathlib import Path
import re

base = Path('research/companies/MSFT/data')
q = (base / '10q_q1fy27.txt').read_text().splitlines()
p = (base / 'def14a_2026.txt').read_text().splitlines()

def find_all(lines, pattern, start=0):
    return [i for i in range(start, len(lines)) if re.search(pattern, lines[i], re.I)]

def show(lines, idx, n=65, title=""):
    print(f"\n--- {title} (line {idx}) ---")
    print('\n'.join(lines[idx:min(len(lines), idx+n)]))

# Q1 FY27 10-Q
for pat, n, title in [
    (r'^CASH FLOWS STATEMENTS$', 68, '10-Q CF'),
    (r'NOTE \d+\s*[—–-]\s*OTHER INCOME', 35, '10-Q OTHER INCOME'),
    (r'NOTE \d+\s*[—–-]\s*DEBT', 50, '10-Q DEBT'),
    (r'NOTE \d+\s*[—–-]\s*UNEARNED', 40, '10-Q UNEARNED & RPO'),
    (r'NOTE \d+\s*[—–-]\s*LEASES', 60, '10-Q LEASES'),
    (r'significant product and service offerings', 40, '10-Q PRODUCT REVENUE'),
]:
    idxs = find_all(q, pat, 1300)
    if idxs:
        show(q, idxs[0], n, title)

# OpenAI in 10-Q (body text after line 1400)
oa_q = find_all(q, r'OpenAI', 1400)
print(f"\n10-Q OpenAI lines: {oa_q}")
for idx in oa_q[:5]:
    show(q, max(0, idx-2), 20, f'10-Q OpenAI @ {idx}')

# Proxy DEF 14A: Executive Officers, Comp, Ownership, Board
for pat, n, title in [
    (r'NAMED EXECUTIVE OFFICERS|Summary Compensation Table', 55, 'DEF14A COMP'),
    (r'SECURITY OWNERSHIP|Beneficial Ownership|Principal Shareholders', 65, 'DEF14A OWNERSHIP'),
    (r'Director Nominees|Board of Directors', 55, 'DEF14A BOARD'),
    (r'Satya Nadella', 25, 'DEF14A NADELLA'),
]:
    idxs = find_all(p, pat, 50)
    if idxs:
        show(p, idxs[0], n, title)
