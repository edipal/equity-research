from pathlib import Path
import re

base = Path('research/companies/MSFT/data')
k_lines = (base / '10k_fy26.txt').read_text().splitlines()
q_lines = (base / '10q_q1fy27.txt').read_text().splitlines()
p_lines = (base / 'def14a_2026.txt').read_text().splitlines()

def dump_after(lines, pattern, after=60, start_at=0, max_hits=1, name=""):
    print(f"\n================ {name} ================")
    hits = 0
    for i in range(start_at, len(lines)):
        if re.search(pattern, lines[i], re.I):
            print(f"[Line {i}]")
            print('\n'.join(lines[i:min(len(lines), i+after)]))
            hits += 1
            if hits >= max_hits:
                break

# 10-K FY26 items (skip iXBRL header by starting after line 1500)
dump_after(k_lines, r'^NOTE 22\s*[—–-]', 120, 1500, 1, "10-K FY26: NOTE 22 SEGMENT & GEO")
dump_after(k_lines, r'Product and Service Revenue|Significant Product and Service', 80, 1500, 1, "10-K FY26: PRODUCT & SERVICE DISAGGREGATION")
dump_after(k_lines, r'^CASH FLOWS STATEMENTS', 80, 1500, 1, "10-K FY26: CASH FLOW STATEMENT")
dump_after(k_lines, r'^NOTE 11\s*[—–-]\s*DEBT|^NOTE 10\s*[—–-]\s*DEBT', 80, 1500, 1, "10-K FY26: DEBT")
dump_after(k_lines, r'^NOTE 14\s*[—–-]\s*LEASES|^NOTE 13\s*[—–-]\s*LEASES', 80, 1500, 1, "10-K FY26: LEASES")
dump_after(k_lines, r'OpenAI', 40, 2000, 3, "10-K FY26: OPENAI")
dump_after(k_lines, r'full-time employees|employed approximately', 25, 1500, 1, "10-K FY26: EMPLOYEES")
dump_after(k_lines, r'Stock Awards|Unvested stock awards', 50, 3500, 1, "10-K FY26: STOCK AWARDS / RSUs")
