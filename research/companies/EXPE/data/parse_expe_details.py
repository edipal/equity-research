#!/usr/bin/env python3
"""Parse EXPE 10-Ks, Q3 2026 10-Q, Q3 2026 & Q4 2025 Earnings Releases, 8-Ks, and 2026 DEF 14A."""

import re
from pathlib import Path
from bs4 import BeautifulSoup

DATA_DIR = Path("research/companies/EXPE/data")


def html_to_clean_text(path: Path) -> str:
    soup = BeautifulSoup(path.read_text(errors="ignore"), "lxml")
    for tag in soup(["script", "style"]):
        tag.decompose()
    text = soup.get_text("\n")
    lines = [re.sub(r"\s+", " ", ln).strip() for ln in text.splitlines()]
    lines = [ln for ln in lines if ln]
    return "\n".join(lines)


def dump_tables_matching(path: Path, keywords: list[str], out_name: str, max_tables: int = 80):
    soup = BeautifulSoup(path.read_text(errors="ignore"), "lxml")
    tables = soup.find_all("table")
    out = []
    matched = 0
    for idx, tbl in enumerate(tables):
        rows = []
        for tr in tbl.find_all("tr"):
            cells = [re.sub(r"\s+", " ", td.get_text(" ")).strip() for td in tr.find_all(["th", "td"])]
            cells = [c for c in cells if c != ""]
            if cells:
                rows.append(" | ".join(cells))
        txt = "\n".join(rows)
        low = txt.lower()
        if any(k.lower() in low for k in keywords) and len(rows) >= 3:
            out.append(f"=== TABLE {idx} ===\n{txt}\n")
            matched += 1
            if matched >= max_tables:
                break
    (DATA_DIR / out_name).write_text("\n".join(out))
    print(f"Wrote {out_name}: {matched} tables ({len(out)} blocks)")


def main():
    # 1. Clean text of Q3 2026 Earnings Release, Q4 2025 Earnings Release, and Apr 2026 8-K
    for src, dst in [
        ("q3_2026_er_earningsrelease-q32026.htm", "q3_2026_er_clean.txt"),
        ("q3_2026_er_earningspresentation-q32.htm", "q3_2026_pres_clean.txt"),
        ("q4_2025_er_earningsrelease-q42025.htm", "q4_2025_er_clean.txt"),
        ("8k_2026_04_23_pressrelease.htm", "8k_2026_04_23_clean.txt"),
        ("8k_2026_04_23_expe-20260417.htm", "8k_2026_04_17_clean.txt"),
        ("8k_2026_03_30_tm269986d1_8k.htm", "8k_2026_03_30_clean.txt"),
    ]:
        p = DATA_DIR / src
        if p.exists():
            txt = html_to_clean_text(p)
            (DATA_DIR / dst).write_text(txt)
            print(f"Converted {src} -> {dst} ({len(txt):,} chars)")

    # 2. Extract financial statement & footnote tables from Q3 2026 10-Q and FY2025 10-K
    stmt_kw = [
        "consolidated statements of operations",
        "cost of revenue",
        "selling and marketing",
        "deferred merchant bookings",
        "total current assets",
        "total stockholders' equity",
        "operating activities",
        "capital expenditures",
        "segment",
        "b2c",
        "b2b",
        "trivago",
        "lodging",
        "united states",
        "long-term debt",
        "noncontrolling",
        "stock-based compensation",
        "restricted stock",
        "weighted average",
        "acquisition",
        "goodwill",
        "income taxes",
        "treasury stock",
        "share repurchase",
        "class b",
    ]
    dump_tables_matching(DATA_DIR / "q3_2026_10q.htm", stmt_kw, "q3_2026_10q_tables.txt", max_tables=120)
    dump_tables_matching(DATA_DIR / "fy2025_10k.htm", stmt_kw, "fy2025_10k_tables.txt", max_tables=150)
    dump_tables_matching(DATA_DIR / "fy2023_10k.htm", ["cost of revenue", "total current assets", "operating activities", "b2c", "lodging", "united states"], "fy2023_10k_tables.txt", max_tables=60)

    # 3. Extract DEF 14A executive & governance text
    def_txt = html_to_clean_text(DATA_DIR / "def14a_2026.htm")
    (DATA_DIR / "def14a_2026_clean.txt").write_text(def_txt)
    print(f"Converted def14a_2026.htm -> def14a_2026_clean.txt ({len(def_txt):,} chars)")

    # 4. Also save clean text of Q3 2026 10-Q and FY2025 10-K for fast targeted searches
    for src, dst in [("q3_2026_10q.htm", "q3_2026_10q_clean.txt"), ("fy2025_10k.htm", "fy2025_10k_clean.txt")]:
        txt = html_to_clean_text(DATA_DIR / src)
        (DATA_DIR / dst).write_text(txt)
        print(f"Converted {src} -> {dst} ({len(txt):,} chars)")


if __name__ == "__main__":
    main()
