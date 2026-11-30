from pathlib import Path
import re

base = Path('research/companies/MSFT/data')
k = (base / '10k_fy26.txt').read_text()
q = (base / '10q_q1fy27.txt').read_text()
p = (base / 'def14a_2026.txt').read_text()

def search_context(txt, pattern, before=2, after=45, max_hits=2):
    lines = txt.splitlines()
    hits = []
    for i, l in enumerate(lines):
        if re.search(pattern, l, re.I):
            hits.append((i, '\n'.join(lines[max(0,i-before):min(len(lines),i+after)])))
            if len(hits) >= max_hits:
                break
    return hits

print("=== 1. Q1 FY27 10-Q: LEASES (FINANCE LEASE LIABILITIES) ===")
for idx, block in search_context(q, r'NOTE 13.*LEASES|Finance lease liabilities', 2, 55, 2):
    print(f"--- line {idx} ---\n{block}\n")

print("=== 2. Q1 FY27 10-Q: DEBT ===")
for idx, block in search_context(q, r'NOTE 11.*DEBT|NOTE 10.*DEBT|Total debt', 2, 50, 2):
    print(f"--- line {idx} ---\n{block}\n")

print("=== 3. Q1 FY27 10-Q: OPENAI & EQUITY INVESTMENTS ===")
for idx, block in search_context(q, r'OpenAI', 3, 25, 4):
    print(f"--- line {idx} ---\n{block}\n")

print("=== 4. Q1 FY27 10-Q: REMAINING PERFORMANCE OBLIGATIONS & SHARES / RSUs ===")
for idx, block in search_context(q, r'Remaining Performance Obligations|unearned revenue|Stock Awards', 2, 35, 3):
    print(f"--- line {idx} ---\n{block}\n")
