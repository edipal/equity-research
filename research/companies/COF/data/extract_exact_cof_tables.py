#!/usr/bin/env python3
"""Extract exact structured financial tables from COF Q3 2026 10-Q, Q3 2026 Supplement, FY25 10-K, and DEF 14A."""

import re
from pathlib import Path

DATA_DIR = Path("research/companies/COF/data")


def dump_section(text: str, start_pat: str, end_pat: str | None = None, max_chars: int = 12000, occurrence: int = 0) -> str:
    matches = list(re.finditer(start_pat, text, re.IGNORECASE))
    if not matches or occurrence >= len(matches):
        return f"[NOT FOUND: {start_pat}]"
    s = matches[occurrence].start()
    if end_pat:
        em = re.search(end_pat, text[s + 20:], re.IGNORECASE)
        if em:
            e = min(s + 20 + em.start(), s + max_chars)
            return text[s:e]
    return text[s:s + max_chars]


def main():
    q3 = (DATA_DIR / "q3_26_10q.txt").read_text(encoding="utf-8")
    k25 = (DATA_DIR / "fy25_10k.txt").read_text(encoding="utf-8")
    supp = (DATA_DIR / "q3_26_supplement_clean.txt").read_text(encoding="utf-8")
    proxy = (DATA_DIR / "def14a_2026.txt").read_text(encoding="utf-8")

    # 1. Extract Q3 2026 Supplement key tables (Table 1-15)
    out_supp = []
    for tbl in ["Table 1:", "Table 2:", "Table 3:", "Table 4:", "Table 5:", "Table 6:", "Table 7:", "Table 8:", "Table 9:", "Table 10:", "Table 11:", "Table 12:", "Table 13:", "Table 14:", "Table 15:"]:
        m = re.search(re.escape(tbl), supp)
        if m:
            nxt = re.search(r"Table \d+:", supp[m.end():])
            end_i = m.end() + nxt.start() if nxt else len(supp)
            out_supp.append(f"\n{'='*70}\n{tbl}\n{'='*70}\n" + supp[m.start():min(end_i, m.start()+6500)])
    (DATA_DIR / "q3_26_supp_tables.txt").write_text("\n".join(out_supp), encoding="utf-8")
    print(f"Wrote q3_26_supp_tables.txt ({len(''.join(out_supp)):,} chars)")

    # 2. Extract Q3 2026 10-Q exact financial statements + Brex + Capital + Segment + Credit + Legal + Shares
    q3_parts = [
        ("Q3_10Q_IS", dump_section(q3, r"Consolidated Statements of Income\s*\(Unaudited\)", r"Consolidated Statements of Comprehensive Income", 8000, 0)),
        ("Q3_10Q_BS", dump_section(q3, r"Consolidated Balance Sheets\s*\(Unaudited\)", r"Consolidated Statements of Changes", 8000, 0)),
        ("Q3_10Q_CF", dump_section(q3, r"Consolidated Statements of Cash Flows\s*\(Unaudited\)", r"Note 1", 9000, 0)),
        ("Q3_10Q_BREX", dump_section(q3, r"Brex Acquisition", r"Executive Summary", 4500, 0)),
        ("Q3_10Q_NOTE2_ACQ", dump_section(q3, r"Note 2\s*\n\s*Business Combinations", r"Note 3", 9000, 0)),
        ("Q3_10Q_SEGMENTS_MDA", dump_section(q3, r"Table 8: Business Segment Results", r"Credit Card Business", 5000, 0)),
        ("Q3_10Q_CAP_RATIOS", dump_section(q3, r"Table 13: Capital Ratios Under Basel III", r"Table 15:", 8500, 0)),
        ("Q3_10Q_BUYBACKS_SCB", dump_section(q3, r"Stress Capital Buffer|Stock Repurchase", r"Table 15:", 6000, 0)),
        ("Q3_10Q_FICO_CREDIT", dump_section(q3, r"Table 20: Credit Score Distribution", r"Table 22:", 6000, 0)),
        ("Q3_10Q_LEGAL_CFPB", dump_section(q3, r"Note 16|Note 15\s*\n\s*Commitments", r"Item 3\.", 7000, 0)),
        ("Q3_10Q_NONGAAP", dump_section(q3, r"Supplemental Table A", r"Glossary", 8000, 0)),
    ]
    q3_out = "\n\n".join(f"{'#'*70}\n{name}\n{'#'*70}\n{body}" for name, body in q3_parts)
    (DATA_DIR / "q3_26_exact_tables.txt").write_text(q3_out, encoding="utf-8")
    print(f"Wrote q3_26_exact_tables.txt ({len(q3_out):,} chars)")

    # 3. Extract FY2025 10-K exact financial statements + Discover Note 2 + Segments + Preferred Stock + Geographic + Human Capital + Legal
    k25_parts = [
        ("K25_IS", dump_section(k25, r"Consolidated Statements of Income\s*\n\s*\(Dollars in millions", r"Consolidated Statements of Comprehensive Income", 8000, 0)),
        ("K25_BS", dump_section(k25, r"Consolidated Balance Sheets\s*\n\s*\(Dollars in millions", r"Consolidated Statements of Changes", 8000, 0)),
        ("K25_CF", dump_section(k25, r"Consolidated Statements of Cash Flows\s*\n\s*\(Dollars in millions", r"Notes to Consolidated Financial Statements", 9500, 0)),
        ("K25_DISCOVER_NOTE2", dump_section(k25, r"Note 2\s*\n\s*Business Combinations", r"Note 3", 12000, 0)),
        ("K25_SEGMENTS_TABLE", dump_section(k25, r"Table 8: Business Segment Results|Business Segment Financial Performance", r"Credit Card Business", 6500, 0)),
        ("K25_CREDIT_CARD_SEG", dump_section(k25, r"Table 9: Credit Card Business Results", r"Table 10:", 6500, 0)),
        ("K25_CONSUMER_SEG", dump_section(k25, r"Table 10: Consumer Banking Business Results", r"Table 11:", 6500, 0)),
        ("K25_COMMERCIAL_SEG", dump_section(k25, r"Table 11: Commercial Banking Business Results", r"Table 12:", 5500, 0)),
        ("K25_PREFERRED_STOCK", dump_section(k25, r"Table \d+: Preferred Stock|Preferred Stock\s*\n\s*The following table", r"Common Stock", 7000, 0)),
        ("K25_CAPITAL_RATIOS", dump_section(k25, r"Table 13: Capital Ratios Under Basel III|Capital Ratios Under Basel III", r"Table 15:", 7500, 0)),
        ("K25_HUMAN_CAPITAL", dump_section(k25, r"Human Capital", r"Supervision and Regulation", 6000, 0)),
        ("K25_GEOGRAPHIC", dump_section(k25, r"Geographic Information|International Card", r"Table \d+:", 5000, 0)),
        ("K25_SHARES_EPS", dump_section(k25, r"Note \d+\s*\n\s*Earnings Per Common Share", r"Note \d+", 6000, 0)),
    ]
    k25_out = "\n\n".join(f"{'#'*70}\n{name}\n{'#'*70}\n{body}" for name, body in k25_parts)
    (DATA_DIR / "fy25_exact_tables.txt").write_text(k25_out, encoding="utf-8")
    print(f"Wrote fy25_exact_tables.txt ({len(k25_out):,} chars)")

    # 4. Extract DEF 14A executive officers, board, ownership, comp
    proxy_parts = [
        ("PROXY_NEOS_COMP", dump_section(proxy, r"Summary Compensation Table", r"Grants of Plan-Based Awards", 9000, 0)),
        ("PROXY_OWNERSHIP", dump_section(proxy, r"Security Ownership of Certain Beneficial Owners", r"Delinquent Section|Related Person", 8000, 0)),
        ("PROXY_BOARD", dump_section(proxy, r"Nominees for Election|Our Director Nominees", r"Corporate Governance", 8000, 0)),
    ]
    # Also grab Executive Officers from FY25 10-K!
    k25_execs = dump_section(k25, r"Information about our Executive Officers", r"Item 1A\.", 9000, 0)
    proxy_parts.insert(0, ("K25_EXEC_OFFICERS", k25_execs))
    proxy_out = "\n\n".join(f"{'#'*70}\n{name}\n{'#'*70}\n{body}" for name, body in proxy_parts)
    (DATA_DIR / "governance_exact.txt").write_text(proxy_out, encoding="utf-8")
    print(f"Wrote governance_exact.txt ({len(proxy_out):,} chars)")


if __name__ == "__main__":
    main()
