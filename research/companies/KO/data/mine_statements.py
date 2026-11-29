#!/usr/bin/env python3
"""Mine exact tables & footnotes from KO 10-K (2025), 10-Q (Q3 2026), Q3 2026 ER, and DEF 14A."""
import re
from pathlib import Path
from bs4 import BeautifulSoup
import warnings
from bs4 import XMLParsedAsHTMLWarning
warnings.filterwarnings("ignore", category=XMLParsedAsHTMLWarning)

DATA = Path("research/companies/KO/data")

def dump_tables_matching(html_path, keywords, max_tables=15):
    soup = BeautifulSoup(html_path.read_bytes(), "lxml")
    found = 0
    for idx, tbl in enumerate(soup.find_all("table")):
        txt = re.sub(r"\s+", " ", tbl.get_text(" ")).strip()
        if all(re.search(k, txt, re.I) for k in keywords):
            found += 1
            print(f"\n--- {html_path.name} Table #{idx} ---")
            for tr in tbl.find_all("tr"):
                cells = [re.sub(r"\s+", " ", td.get_text(" ")).strip() for td in tr.find_all(["td", "th"])]
                cells = [c for c in cells if c and c not in ("$", "%")]
                if cells:
                    print(" | ".join(cells))
            if found >= max_tables:
                break

print("================ 1. 10-K 2025 CONSOLIDATED STATEMENTS ================")
dump_tables_matching(DATA / "10K_2025.htm", ["Net Operating Revenues", "Cost of goods sold", "Gross Profit"], 1)
dump_tables_matching(DATA / "10K_2025.htm", ["Cash and cash equivalents", "Short-term investments", "Total Current Assets"], 1)
dump_tables_matching(DATA / "10K_2025.htm", ["Net Cash Provided by Operating Activities", "Purchases of property, plant and equipment"], 1)

print("\n================ 2. 10-Q Q3 2026 CONSOLIDATED STATEMENTS ================")
dump_tables_matching(DATA / "10Q_Q3_2026.htm", ["Net Operating Revenues", "Cost of goods sold", "Gross Profit"], 1)
dump_tables_matching(DATA / "10Q_Q3_2026.htm", ["Cash and cash equivalents", "Short-term investments", "Total Current Assets"], 1)
dump_tables_matching(DATA / "10Q_Q3_2026.htm", ["Net Cash Provided by Operating Activities", "Purchases of property, plant and equipment"], 1)

print("\n================ 3. 10-K 2025 SEGMENTS & GEOGRAPHY ================")
dump_tables_matching(DATA / "10K_2025.htm", ["Europe, Middle East", "Latin America", "North America", "Asia Pacific", "Bottling Investments"], 4)
dump_tables_matching(DATA / "10K_2025.htm", ["Concentrate operations", "Finished product operations"], 3)
dump_tables_matching(DATA / "10K_2025.htm", ["United States", "International", "Total"], 3)

print("\n================ 4. 10-Q Q3 2026 SEGMENTS ================")
dump_tables_matching(DATA / "10Q_Q3_2026.htm", ["Europe, Middle East", "Latin America", "North America", "Asia Pacific", "Bottling Investments"], 3)
