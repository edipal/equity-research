from pathlib import Path
import re

base = Path('research/companies/MSFT/data')
q_lines = (base / '10q_q1fy27.txt').read_text().splitlines()
p_lines = (base / 'def14a_2026.txt').read_text().splitlines()

def dump_after(lines, pattern, after=65, start_at=0, max_hits=1, name=""):
    print(f"\n================ {name} ================")
    hits = 0
    for i in range(start_at, len(lines)):
        if re.search(pattern, lines[i], re.I):
            print(f"[Line {i}]")
            print('\n'.join(lines[i:min(len(lines), i+after)]))
            hits += 1
            if hits >= max_hits:
                break

dump_after(q_lines, r'^CASH FLOWS STATEMENTS', 80, 1200, 1, "10-Q Q1FY27: CASH FLOW STATEMENT")
dump_after(q_lines, r'^NOTE 16\s*[—–-]', 140, 1200, 1, "10-Q Q1FY27: NOTE 16 SEGMENTS & PRODUCTS")
dump_after(q_lines, r'NOTE 10\s*[—–-]\s*DEBT|NOTE 9\s*[—–-]\s*DEBT', 75, 1200, 1, "10-Q Q1FY27: DEBT")
dump_after(q_lines, r'Remaining Performance Obligations', 40, 1200, 2, "10-Q Q1FY27: RPO")
dump_after(q_lines, r'OpenAI', 45, 1500, 4, "10-Q Q1FY27: OPENAI")
dump_after(q_lines, r'Other Income \(Expense\), Net', 35, 1200, 2, "10-Q Q1FY27: OTHER INCOME / INTEREST")
dump_after(p_lines, r'SUMMARY COMPENSATION TABLE', 60, 0, 1, "DEF14A 2026: SUMMARY COMP")
dump_after(p_lines, r'STOCK OWNERSHIP INFORMATION|Principal Shareholders', 70, 0, 1, "DEF14A 2026: OWNERSHIP")
dump_after(p_lines, r'PROPOSAL 1:|DIRECTOR NOMINEES', 80, 0, 1, "DEF14A 2026: BOARD NOMINEES")
