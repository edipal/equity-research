#!/usr/bin/env python3
"""Targeted extraction of remaining primary-filing numbers for KO Tasks 1-3."""
import re, warnings
from pathlib import Path
from bs4 import BeautifulSoup, XMLParsedAsHTMLWarning
warnings.filterwarnings("ignore", category=XMLParsedAsHTMLWarning)

DATA = Path("research/companies/KO/data")
t10k = (DATA / "10K_2025.txt").read_text()
t10q = (DATA / "10Q_Q3_2026.txt").read_text()
ter = (DATA / "Q3_2026_Earnings_Release.txt").read_text()
tdef = (DATA / "DEF14A_2026.txt").read_text()
t8k = (DATA / "8K_CFO_2026_11_23.txt").read_text()

out = []
def sec(title, text):
    out.append(f"\n{'='*70}\n{title}\n{'='*70}\n{text}")

# 1. Exact 2025 & 2024 Segment tables from 10K_2025.htm
soup_10k = BeautifulSoup((DATA / "10K_2025.htm").read_bytes(), "lxml")
tables_10k = soup_10k.find_all("table")
seg_lines = []
for idx, tbl in enumerate(tables_10k):
    txt = re.sub(r"\s+", " ", tbl.get_text(" ")).strip()
    if "EMEA" in txt and "Latin America" in txt and "Bottling Investments" in txt and ("2025" in txt or "2024" in txt) and "Third party" in txt:
        seg_lines.append(f"--- 10K Table #{idx} ---")
        for tr in tbl.find_all("tr"):
            cells = [re.sub(r"\s+", " ", td.get_text(" ")).strip() for td in tr.find_all(["td", "th"])]
            cells = [c for c in cells if c and c not in ("$", "%")]
            if cells:
                seg_lines.append(" | ".join(cells))
sec("1. 2025 & 2024 SEGMENT TABLES (10-K)", "\n".join(seg_lines))

# 2. Q3 2026 Guidance & Non-GAAP reconciliations
m_guid = re.search(r"Outlook", ter)
sec("2. Q3 2026 OUTLOOK & GUIDANCE", ter[m_guid.start():m_guid.start()+8000] if m_guid else "Not found")

# 3. Q3 2026 10-Q IRS Dispute FULL note
m_irs = re.search(r"U\.S\. Federal Income Tax Dispute", t10q)
if m_irs:
    sec("3. Q3 2026 10-Q IRS TAX DISPUTE (FULL)", t10q[m_irs.start():m_irs.start()+10500])

# 4. 2025 10-K Note 6 Equity Method Investments
m_eq = re.search(r"NOTE 6:\s*EQUITY METHOD INVESTMENTS", t10k, re.I)
if m_eq:
    sec("4. 2025 10-K NOTE 6 EQUITY METHOD INVESTMENTS", t10k[m_eq.start():m_eq.start()+8000])

# 5. 2025 10-K Note 10 Debt
m_debt = re.search(r"NOTE 10:\s*DEBT AND BORROWING ARRANGEMENTS", t10k, re.I)
if m_debt:
    sec("5. 2025 10-K NOTE 10 DEBT", t10k[m_debt.start():m_debt.start()+7500])

# 6. 2025 10-K Note 12 Stock-Based Compensation & Q3 10-Q Cover Shares
m_sbc = re.search(r"NOTE 12:\s*STOCK-BASED COMPENSATION", t10k, re.I)
if m_sbc:
    sec("6A. 2025 10-K NOTE 12 STOCK-BASED COMPENSATION", t10k[m_sbc.start():m_sbc.start()+8500])
sec("6B. Q3 2026 10-Q COVER PAGE SHARES", t10q[:3000])

# 7. CCBA / Held for Sale Note in Q3 2026 10-Q
m_ccba = re.search(r"Coca-Cola Beverages Africa", t10q)
if m_ccba:
    sec("7. Q3 2026 10-Q CCBA / HELD FOR SALE", t10q[max(0, m_ccba.start()-500):m_ccba.start()+5500])

# 8. DEF 14A Bios, Board, Ownership & 8-K CFO Elkins
m_braun = re.search(r"HENRIQUE BRAUN", tdef)
m_quincey = re.search(r"JAMES QUINCEY", tdef)
m_own = re.search(r"Principal Shareowners|Beneficial Ownership of Common Stock", tdef, re.I)
m_comp = re.search(r"2025 Summary Compensation Table", tdef, re.I)
sec("8A. DEF 14A BIOS (BRAUN)", tdef[m_braun.start()-100:m_braun.start()+2500] if m_braun else "Not found")
sec("8B. DEF 14A BIOS (QUINCEY)", tdef[m_quincey.start()-100:m_quincey.start()+2500] if m_quincey else "Not found")
sec("8C. DEF 14A OWNERSHIP", tdef[m_own.start():m_own.start()+4500] if m_own else "Not found")
sec("8D. DEF 14A EXEC COMP", tdef[m_comp.start():m_comp.start()+3500] if m_comp else "Not found")
sec("8E. 8-K CFO DAVID ELKINS (FULL)", t8k[2500:])

# 9. 10-K 2025 Item 1 Executive Officers (exact bios for Murphy, Braun, Quincey, etc.)
m_exec = re.search(r"Information About Our Executive Officers", t10k, re.I)
if m_exec:
    sec("9. 10-K 2025 EXECUTIVE OFFICERS", t10k[m_exec.start():m_exec.start()+9000])

# 10. 10-K 2025 Geographic & Products/Categories disclosures
m_item1 = re.search(r"ITEM 1\.\s*BUSINESS", t10k, re.I)
if m_item1:
    sec("10. 10-K 2025 ITEM 1 BUSINESS EXCERPT", t10k[m_item1.start():m_item1.start()+12000])

p = DATA / "extracted_deep_notes.txt"
p.write_text("\n".join(out))
print("Wrote", p, len(p.read_text()), "chars")
