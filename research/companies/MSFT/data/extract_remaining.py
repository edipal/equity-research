from pathlib import Path
import re

base = Path('research/companies/MSFT/data')
k = (base / '10k_fy26.txt').read_text().splitlines()
q = (base / '10q_q1fy27.txt').read_text().splitlines()
p = (base / 'def14a_2026.txt').read_text().splitlines()

def show_match(lines, pat, before=0, after=60, start=0, nth=0, title=""):
    hits = [i for i in range(start, len(lines)) if re.search(pat, lines[i], re.I)]
    print(f"\n=== {title} (hits={hits[:5]}) ===")
    if len(hits) > nth:
        idx = hits[nth]
        print('\n'.join(lines[max(0,idx-before):min(len(lines), idx+after)]))

# 1. 10-K Executive Officers (around line 2130)
show_match(k, r'INFORMATION ABOUT OUR EXECUTIV', 0, 95, 1500, 0, "10-K EXEC OFFICERS")

# 2. 10-K Cash Flows Statements (Item 8)
show_match(k, r'Operations\s*$', 5, 70, 3200, 0, "10-K CASH FLOW STATEMENT")

# 3. 10-K Note 21/22 Segment & Geo & Products (find "NOTE 21" or "NOTE 22" after line 7000)
show_match(k, r'NOTE 2[012]\s*[—–-]\s*SEGMENT', 0, 140, 6800, 0, "10-K SEGMENT & GEO NOTE")

# 4. 10-K OpenAI commercial rev FY26 (exact line around 3985)
show_match(k, r'recorded revenue from commercial arrangements with OpenAI', 3, 25, 3500, 0, "10-K OPENAI NOTE 1")

# 5. 10-K Other Income (Expense), Net
show_match(k, r'The components of other income \(expense\), net were as follows', 0, 35, 3500, 0, "10-K OTHER INCOME")

# 6. 10-K Debt total & effective rate
show_match(k, r'NOTE 10\s*[—–-]\s*DEBT', 0, 95, 5000, 0, "10-K DEBT")

# 7. 10-Q Cash Flows Statement & Other Income
show_match(q, r'^CASH FLOWS STATEMENTS$', 0, 75, 1400, 0, "10-Q CASH FLOW STATEMENT")
show_match(q, r'The components of other income \(expense\), net were as follows', 0, 35, 1500, 0, "10-Q OTHER INCOME")

# 8. DEF 14A rest of Summary Comp & Ownership (5% holders + execs)
show_match(p, r'Amy E\. Hood', 0, 70, 3580, 0, "DEF14A COMP REST")
show_match(p, r'John David Rainey', 0, 75, 4800, 0, "DEF14A OWNERSHIP REST")
