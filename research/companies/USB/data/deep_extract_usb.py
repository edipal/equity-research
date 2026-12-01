#!/usr/bin/env python3
"""Deep extraction of exact tables & facts from USB SEC filings (FY25 10-K, Q3 26 10-Q, Q3 26 Release & Supplement, 2026 DEF 14A, 8-Ks)."""

from pathlib import Path
import json
import re

DATA_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/USB/data")


def dump_file_head(name: str, chars: int = 25000):
    p = DATA_DIR / name
    if p.exists():
        t = p.read_text(encoding="utf-8")
        print(f"\n==================== {name} ({len(t):,} chars) ====================")
        print(t[:chars])


def search_context(name: str, pattern: str, before: int = 2, after: int = 35, max_hits: int = 5):
    p = DATA_DIR / name
    if not p.exists():
        return
    lines = p.read_text(encoding="utf-8").splitlines()
    hits = 0
    print(f"\n--- SEARCH '{pattern}' in {name} ---")
    for i, ln in enumerate(lines):
        if re.search(pattern, ln, re.I):
            hits += 1
            print(f"[Line {i+1}]")
            print("\n".join(lines[max(0, i-before):min(len(lines), i+after)]))
            print("-" * 60)
            if hits >= max_hits:
                break


if __name__ == "__main__":
    # 1. Print full short 8-Ks
    for fn in ["8k_2026_06_24_exhibit991-ccar2026relea.txt", "8k_2026_10_29.txt", "8k_2026_11_06.txt", "8k_2026_01_13_d37749dex991.txt", "8k_2026_01_28.txt", "8k_2026_01_29.txt"]:
        dump_file_head(fn, 8000)

    # 2. Check all files in DATA_DIR
    print("\n=== ALL FILES IN DATA_DIR ===")
    for p in sorted(DATA_DIR.glob("*.txt")):
        print(f"  {p.name:48s} {p.stat().st_size:10,d} bytes")
