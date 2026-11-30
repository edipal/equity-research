from pathlib import Path
import re

base = Path('research/companies/MSFT/data')
k = (base / '10k_fy26.txt').read_text().splitlines()
q = (base / '10q_q1fy27.txt').read_text().splitlines()
p = (base / 'def14a_2026.txt').read_text().splitlines()

def find_all(lines, pattern, start=0):
    return [i for i in range(start, len(lines)) if re.search(pattern, lines[i], re.I)]

print("=== 10-K FY26: INCOME / CF / BS LOCATIONS ===")
for pat in [r'^INCOME STATEMENTS$', r'^CASH FLOWS STATEMENTS$', r'^BALANCE SHEETS$', r'NOTE \d+\s*[—–-]\s*SEGMENT', r'NOTE \d+\s*[—–-]\s*LEASES', r'NOTE \d+\s*[—–-]\s*EMPLOYEE STOCK', r'NOTE \d+\s*[—–-]\s*UNEARNED REVENUE', r'NOTE \d+\s*[—–-]\s*OTHER INCOME']:
    idxs = find_all(k, pat, 1500)
    print(f"10-K {pat}: {idxs}")

print("\n=== 10-Q Q1FY27: LOCATIONS ===")
for pat in [r'^CASH FLOWS STATEMENTS$', r'NOTE \d+\s*[—–-]\s*DEBT', r'NOTE \d+\s*[—–-]\s*LEASES', r'NOTE \d+\s*[—–-]\s*UNEARNED', r'NOTE \d+\s*[—–-]\s*OTHER INCOME', r'NOTE \d+\s*[—–-]\s*SEGMENT']:
    idxs = find_all(q, pat, 1200)
    print(f"10-Q {pat}: {idxs}")

def show(lines, idx, n=65, title=""):
    print(f"\n--- {title} (line {idx}) ---")
    print('\n'.join(lines[idx:min(len(lines), idx+n)]))

# Dump exact 10-K sections
for pat, n, title in [
    (r'^CASH FLOWS STATEMENTS$', 70, '10-K CF'),
    (r'NOTE \d+\s*[—–-]\s*SEGMENT', 175, '10-K SEGMENTS & GEO & PRODUCTS'),
    (r'NOTE \d+\s*[—–-]\s*LEASES', 75, '10-K LEASES'),
    (r'NOTE \d+\s*[—–-]\s*OTHER INCOME', 30, '10-K OTHER INCOME'),
    (r'NOTE \d+\s*[—–-]\s*UNEARNED REVENUE', 45, '10-K RPO & UNEARNED'),
    (r'NOTE \d+\s*[—–-]\s*EMPLOYEE STOCK', 65, '10-K STOCK AWARDS'),
]:
    idxs = find_all(k, pat, 1500)
    if idxs:
        show(k, idxs[0], n, title)

# Dump OpenAI mentions in 10-K (lines 3500+)
oa_k = find_all(k, r'OpenAI', 2000)
print(f"\n10-K OpenAI lines: {oa_k[:15]}")
for idx in oa_k[:5]:
    if idx > 4000:
        show(k, max(0, idx-3), 25, f'10-K OpenAI @ {idx}')

# Dump Employees in 10-K
emp_k = find_all(k, r'full-time employees|employed approximately', 1500)
for idx in emp_k[:2]:
    show(k, max(0, idx-2), 18, f'10-K Employees @ {idx}')
