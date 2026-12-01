#!/usr/bin/env python3
"""Extract detailed WFC financial tables, segments, credit quality, regulatory capital, asset cap history, and management bios from primary SEC filings."""
import json
import re
from pathlib import Path
from bs4 import BeautifulSoup

BASE = Path("/home/antigravity/edipal/equity-research/research/companies/WFC/data")
FILINGS = BASE / "filings"


def clean_text(el) -> str:
    return re.sub(r"\s+", " ", el.get_text(" ", strip=True)).strip()


def dump_html_text(path: Path, out_txt: Path, max_chars: int = 2_000_000) -> str:
    soup = BeautifulSoup(path.read_bytes(), "lxml")
    for s in soup(["script", "style"]):
        s.decompose()
    lines = []
    for tag in soup.find_all(["h1", "h2", "h3", "h4", "p", "tr", "div"]):
        if tag.name == "div" and tag.find(["p", "table", "div"]):
            continue
        if tag.name == "tr":
            cells = [clean_text(c) for c in tag.find_all(["th", "td"])]
            cells = [c for c in cells if c]
            if cells:
                lines.append(" | ".join(cells))
        else:
            t = clean_text(tag)
            if t and len(t) > 2:
                lines.append(t)
    # dedupe adjacent identical lines
    dedup = []
    for ln in lines:
        if not dedup or dedup[-1] != ln:
            dedup.append(ln)
    txt = "\n".join(dedup)[:max_chars]
    out_txt.write_text(txt, encoding="utf-8")
    return txt


print("1. Dumping Q3 2026 Earnings Release & Financial Supplement...")
rel_txt = dump_html_text(FILINGS / "Q3_26_8K_wfc3qer10-13x26ex991xrelea.htm", BASE / "q3_26_release.txt")
sup_txt = dump_html_text(FILINGS / "Q3_26_8K_wfc3qer10-13x26ex992xsuppl.htm", BASE / "q3_26_supplement.txt")
print(f"   Release: {len(rel_txt):,} chars | Supplement: {len(sup_txt):,} chars")

print("2. Dumping Q3 2026 10-Q, FY25 Annual Report, and 2026 DEF 14A key sections...")
q3_10q_txt = dump_html_text(FILINGS / "10Q_1_2026-10-28.htm", BASE / "q3_26_10q.txt", max_chars=2_500_000)
fy25_ar_txt = dump_html_text(FILINGS / "FY25_AnnualReport_wfc-20251231.htm", BASE / "fy25_ar.txt", max_chars=3_000_000)
def14a_txt = dump_html_text(FILINGS / "DEF14A_2026-03-18.htm", BASE / "def14a_2026.txt", max_chars=2_000_000)
print(f"   Q3 10-Q: {len(q3_10q_txt):,} chars | FY25 AR: {len(fy25_ar_txt):,} chars | DEF 14A: {len(def14a_txt):,} chars")

print("\n=== Q3 2026 EARNINGS RELEASE (FIRST 6,000 CHARS) ===")
print(rel_txt[:6000])

print("\n=== SEARCHING ASSET CAP & CONSENT ORDERS IN FY25 AR & Q3 10-Q ===")
for label, txt in [("FY25_AR", fy25_ar_txt), ("Q3_10Q", q3_10q_txt), ("Q3_REL", rel_txt)]:
    matches = [m.start() for m in re.finditer(r"asset cap|consent order|June\s+\d+,\s+2025|ROTCE|17%|18%", txt, re.I)]
    print(f"  {label}: {len(matches)} matches")
    seen = set()
    for pos in matches[:10]:
        bucket = pos // 600
        if bucket in seen:
            continue
        seen.add(bucket)
        snippet = txt[max(0, pos - 120): pos + 350].replace("\n", " ")
        print(f"    -> {snippet}")
