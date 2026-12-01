#!/usr/bin/env python3
"""Extract structured financials, segments, ITC stake, CCAA, shares, debt, and governance from BTI 20-F & H1 2026 6-K."""
import re
from pathlib import Path
from bs4 import BeautifulSoup

BASE = Path("/home/antigravity/edipal/equity-research/research/companies/BTI/data")

# First dump key 2026 6-Ks cleanly
for fname in [
    "6k_2026-11-02_001150_ex99-1.htm",
    "6k_2026-10-28_001127_ex99-1.htm",
    "6k_2026-10-07_001079_ex99-1.htm",
    "6k_2026-09-29_001047_ex99-1.htm",
    "6k_2026-09-01_000969_ex99-1.htm",
    "6k_2026-04-09_000487_ex-1.htm",
    "6k_2026-06-02_000672_ex-1.htm",
    "6k_2026-11-30_001300_ex99-1.htm",
]:
    p = BASE / fname
    if p.exists():
        txt = BeautifulSoup(p.read_bytes(), "html.parser").get_text("\n", strip=True)
        txt = re.sub(r"\n{2,}", "\n", txt)
        (BASE / f"{fname}.txt").write_text(txt)
        print(f"=== {fname} ({len(txt)} chars) ===")
        print(txt[:1800])
        print()

# Convert H1 2026 main document and FY2025 20-F to clean plain text for fast regex/section searches
for htm_name, txt_name in [
    ("h1_2026_bti-20260630.htm", "h1_2026_full.txt"),
    ("fy2025_20f.htm", "fy2025_20f_full.txt"),
]:
    hp = BASE / htm_name
    tp = BASE / txt_name
    if hp.exists() and not tp.exists():
        print(f"Converting {htm_name} to {txt_name}...")
        soup = BeautifulSoup(hp.read_bytes(), "lxml")
        for tag in soup(["script", "style"]):
            tag.decompose()
        # Preserve table row structure
        lines = []
        for el in soup.find_all(["h1", "h2", "h3", "h4", "p", "tr", "div"]):
            if el.name == "div" and el.find(["p", "table", "div", "tr"]):
                continue
            if el.name == "tr":
                cells = [re.sub(r"\s+", " ", c.get_text(" ", strip=True)) for c in el.find_all(["th", "td"])]
                cells = [c for c in cells if c]
                if cells:
                    lines.append(" | ".join(cells))
            else:
                if el.find_parent("tr"):
                    continue
                t = re.sub(r"\s+", " ", el.get_text(" ", strip=True))
                if t:
                    lines.append(t)
        tp.write_text("\n".join(lines))
        print(f"  Wrote {txt_name}: {len(lines):,} lines, {tp.stat().st_size:,} bytes")
