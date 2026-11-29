#!/usr/bin/env python3
"""Extract key footnotes: IRS dispute, Equity Method Investments, Debt, SBC/Shares, CCBA/Refranchising, Q3 2026 Guidance, DEF 14A Bios/Governance."""
import re
from pathlib import Path

DATA = Path("research/companies/KO/data")
t10k = (DATA / "10K_2025.txt").read_text()
t10q = (DATA / "10Q_Q3_2026.txt").read_text()
ter = (DATA / "Q3_2026_Earnings_Release.txt").read_text()
tdef = (DATA / "DEF14A_2026.txt").read_text()

def search_snippets(text, pattern, before=150, after=1200, max_hits=3):
    out = []
    for m in re.finditer(pattern, text, re.I):
        s = max(0, m.start() - before)
        e = min(len(text), m.end() + after)
        out.append(text[s:e])
        if len(out) >= max_hits:
            break
    return out

out = []
def add_section(title, hits):
    out.append(f"\n{'='*70}\n{title}\n{'='*70}")
    for i, h in enumerate(hits, 1):
        out.append(f"\n--- Hit {i} ---\n{h}")

add_section("Q3 2026 EARNINGS RELEASE - FULL OUTLOOK & SUMMARY", [ter[:12000]])
add_section("Q3 2026 10-Q - IRS TAX LITIGATION", search_snippets(t10q, r"Eleventh Circuit|United States Tax Court|IRS.*deposit|transfer pricing", 200, 2200, 3))
add_section("10-K 2025 - IRS TAX LITIGATION", search_snippets(t10k, r"Eleventh Circuit|Notice of Deficiency|deposit.*6\.0|potential aggregate incremental", 200, 2200, 3))
add_section("10-K 2025 - EQUITY METHOD INVESTMENTS", search_snippets(t10k, r"Monster Beverage|Coca-Cola Europacific|Coca-Cola FEMSA|Coca-Cola HBC", 150, 1800, 4))
add_section("10-Q Q3 2026 - ASSETS HELD FOR SALE / CCBA", search_snippets(t10q, r"Coca-Cola Beverages Africa|CCBA|Assets held for sale", 150, 1800, 3))
add_section("10-K 2025 - DEBT MATURITIES & RATES", search_snippets(t10k, r"Long-term debt consists of|Maturities of long-term debt|weighted-average interest rate", 150, 1800, 3))
add_section("10-K 2025 - STOCK OPTIONS & RSUs / PSUs", search_snippets(t10k, r"Stock Option Activity|Performance Share Units|Restricted Stock Units|weighted-average exercise price", 150, 1800, 4))
add_section("10-K 2025 - EMPLOYEES & SERVINGS & BRANDS", search_snippets(t10k, r"approximately.*employees|servings|billion-dollar brands|200 countries", 150, 1200, 4))
add_section("10-K 2025 - FAIRLIFE CONTINGENT CONSIDERATION", search_snippets(t10k, r"fairlife.*contingent consideration|6\.1 billion", 150, 1200, 2))
add_section("DEF 14A 2026 - EXECUTIVE BIOS & GOVERNANCE", search_snippets(tdef, r"Henrique Braun|John Murphy|James Quincey|Berkshire Hathaway", 150, 1800, 5))
add_section("DEF 14A 2026 - BOARD & OWNERSHIP", search_snippets(tdef, r"Principal Shareowners|Beneficial Ownership|Summary Compensation Table", 150, 2000, 4))

(DATA / "extracted_footnotes.txt").write_text("\n".join(out))
print("Wrote extracted_footnotes.txt:", len("\n".join(out)), "chars")
