from pathlib import Path
import re

base = Path('research/companies/MSFT/data')
k = (base / '10k_fy26.txt').read_text()
q = (base / '10q_q1fy27.txt').read_text()
p = (base / 'def14a_2026.txt').read_text()

def search_context(txt, pattern, before=3, after=40, max_hits=3):
    lines = txt.splitlines()
    hits = []
    for i, l in enumerate(lines):
        if re.search(pattern, l, re.I):
            hits.append((i, '\n'.join(lines[max(0,i-before):min(len(lines),i+after)])))
            if len(hits) >= max_hits:
                break
    return hits

print("=== 1. FY26 10-K: CASH FLOW STATEMENT ===")
for idx, block in search_context(k, r'CASH FLOWS STATEMENTS', 0, 75, 1):
    print(f"--- line {idx} ---\n{block}\n")

print("=== 2. Q1 FY27 10-Q: CASH FLOW STATEMENT ===")
for idx, block in search_context(q, r'CASH FLOWS STATEMENTS', 0, 75, 1):
    print(f"--- line {idx} ---\n{block}\n")

print("=== 3. FY26 10-K: SEGMENT & DISAGGREGATED REVENUE & GEOGRAPHY ===")
for idx, block in search_context(k, r'NOTE 22|Segment Information and Geographic Data|Productivity and Business Processes', 2, 70, 2):
    print(f"--- line {idx} ---\n{block}\n")

print("=== 4. Q1 FY27 10-Q: SEGMENT & DISAGGREGATED REVENUE ===")
for idx, block in search_context(q, r'NOTE 20|Segment Information and Geographic Data|Disaggregation of Revenue', 2, 65, 2):
    print(f"--- line {idx} ---\n{block}\n")
