#!/usr/bin/env python3
"""Extract all remaining primary filing tables for COF: Segments, Reg Capital, Discover/Brex Note 2, Credit Quality, Exec Bios, Human Capital, Legal."""

import re
from pathlib import Path

DATA_DIR = Path("research/companies/COF/data")


def find_nth(text: str, pat: str, n: int = 0, length: int = 8000, skip_toc: bool = True) -> str:
    hits = list(re.finditer(pat, text, re.IGNORECASE))
    if skip_toc and len(hits) > 1:
        # Skip matches in first 15,000 chars (TOC)
        body_hits = [m for m in hits if m.start() > 15000]
        if body_hits:
            hits = body_hits
    if not hits or n >= len(hits):
        return f"[NOT FOUND: {pat} (total hits={len(hits)})]"
    s = hits[n].start()
    return text[s:s + length]


def main():
    q3 = (DATA_DIR / "q3_26_10q.txt").read_text(encoding="utf-8")
    k25 = (DATA_DIR / "fy25_10k.txt").read_text(encoding="utf-8")
    supp = (DATA_DIR / "q3_26_supplement_clean.txt").read_text(encoding="utf-8")
    proxy = (DATA_DIR / "def14a_2026.txt").read_text(encoding="utf-8")

    # 1. Supplement Tables 6 through 15 (NIM, Loans/NCOs, Allowance, Segments, Reg Capital & Non-GAAP)
    m_t6 = re.search(r"Table 6:\s*\n?\s*Average Balances", supp)
    m_t9 = re.search(r"Table 9:\s*\n?\s*Financial Summary", supp)
    m_t15 = re.search(r"Table 15:\s*\n?\s*Calculation of Regulatory Capital", supp)
    if m_t6 and m_t9:
        (DATA_DIR / "supp_tables_6_8.txt").write_text(supp[m_t6.start():m_t9.start()], encoding="utf-8")
    if m_t9 and m_t15:
        (DATA_DIR / "supp_tables_9_14.txt").write_text(supp[m_t9.start():m_t15.start()], encoding="utf-8")
    if m_t15:
        (DATA_DIR / "supp_tables_15_16.txt").write_text(supp[m_t15.start():], encoding="utf-8")
    print("Split Q3 2026 supplement into tables 6-8, 9-14, and 15-16.")

    # 2. FY25 10-K exact body sections (skipping TOC!)
    k25_body = {
        "K25_IS": find_nth(k25, r"CONSOLIDATED STATEMENTS OF INCOME\s*\n\s*\(Dollars in millions", 0, 7500),
        "K25_CF": find_nth(k25, r"CONSOLIDATED STATEMENTS OF CASH FLOWS\s*\n\s*\(Dollars in millions", 0, 9500),
        "K25_NOTE2_DISCOVER": find_nth(k25, r"Note 2—Business Combinations|Note 2\s*\n\s*Business Combinations", 0, 14000),
        "K25_SEGMENTS_MDA": find_nth(k25, r"Table 7:\s*\n?\s*Business Segment Results|Table 7: Business Segment Results", 0, 16000),
        "K25_CAP_RATIOS": find_nth(k25, r"Table 12:\s*\n?\s*Capital Ratios Under Basel III|Table 12: Capital Ratios Under Basel III", 0, 9500),
        "K25_HUMAN_CAPITAL_TECH": find_nth(k25, r"Human Capital Resources", 0, 8000),
        "K25_PROPERTIES": find_nth(k25, r"Item 2\.\s*\n?\s*Properties", 0, 3500),
        "K25_CREDIT_SCORE": find_nth(k25, r"Table 20:\s*\n?\s*Credit Score Distribution|Table 20: Credit Score Distribution", 0, 7000),
        "K25_NCO_TABLE": find_nth(k25, r"Table 25:\s*\n?\s*Net Charge-Offs|Table 25: Net Charge-Offs", 0, 7000),
        "K25_NOTE11_EQUITY": find_nth(k25, r"Note 11—Stockholders|Note 11\s*\n\s*Stockholders", 0, 7500),
        "K25_NOTE18_SEG_GEO": find_nth(k25, r"Note 18—Business Segments|Note 18\s*\n\s*Business Segments", 0, 10000),
        "K25_NOTE19_LEGAL": find_nth(k25, r"Note 19—Commitments, Contingencies|Note 19\s*\n\s*Commitments, Contingencies", 0, 8000),
    }
    out_k25 = "\n\n".join(f"{'#'*70}\n{k}\n{'#'*70}\n{v}" for k, v in k25_body.items())
    (DATA_DIR / "fy25_body_extracts.txt").write_text(out_k25, encoding="utf-8")
    print(f"Wrote fy25_body_extracts.txt ({len(out_k25):,} chars)")

    # 3. Q3 2026 10-Q body sections (Brex Note 2, Capital, Credit Score, Legal, Buybacks, Equity, EPS)
    q3_body = {
        "Q3_NOTE2_BREX_DISCOVER": find_nth(q3, r"Note 2\s*\n\s*Business Combinations|Note 2—Business Combinations", 0, 12000),
        "Q3_CAPITAL_MGMT": find_nth(q3, r"CAPITAL MANAGEMENT\s*\n|Capital Management\s*\n\s*The prudent management", 0, 12000),
        "Q3_CREDIT_SCORE": find_nth(q3, r"Table 20:\s*\n?\s*Credit Score Distribution|Table 20: Credit Score Distribution", 0, 6500),
        "Q3_LEGAL": find_nth(q3, r"Note 14—Commitments|Note 14\s*\n\s*Commitments|Litigation\s*\n", 0, 9000),
        "Q3_EPS_SHARES": find_nth(q3, r"Earnings Per Common Share", 0, 5000),
        "Q3_PART2_BUYBACKS": find_nth(q3, r"Item 2\.\s*\n?\s*Unregistered Sales of Equity", 0, 5000),
    }
    out_q3 = "\n\n".join(f"{'#'*70}\n{k}\n{'#'*70}\n{v}" for k, v in q3_body.items())
    (DATA_DIR / "q3_body_extracts.txt").write_text(out_q3, encoding="utf-8")
    print(f"Wrote q3_body_extracts.txt ({len(out_q3):,} chars)")

    # 4. Proxy Executive Officers (page 44) & Board Governance & Summary Comp Table (page 98)
    proxy_body = {
        "PROXY_EXEC_OFFICERS": find_nth(proxy, r"Executive Officers\s*\n\s*The following|Our executive officers", 0, 12000),
        "PROXY_SUMMARY_COMP": find_nth(proxy, r"2025 Summary Compensation Table", 0, 9000),
        "PROXY_BOARD_GOV": find_nth(proxy, r"Board Leadership Structure", 0, 7000),
    }
    out_proxy = "\n\n".join(f"{'#'*70}\n{k}\n{'#'*70}\n{v}" for k, v in proxy_body.items())
    (DATA_DIR / "proxy_body_extracts.txt").write_text(out_proxy, encoding="utf-8")
    print(f"Wrote proxy_body_extracts.txt ({len(out_proxy):,} chars)")


if __name__ == "__main__":
    main()
