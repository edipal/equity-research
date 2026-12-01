#!/usr/bin/env python3
"""Download and extract COF primary SEC filings (10-K, 10-Q, 8-K, DEF 14A) and XBRL facts."""

import json
import os
import re
import time
import urllib.request
from pathlib import Path
from bs4 import BeautifulSoup

DATA_DIR = Path("research/companies/COF/data")
FILINGS_DIR = DATA_DIR / "filings"
HEADERS = {"User-Agent": os.environ.get("SEC_EDGAR_USER_AGENT", "EquityResearchHarness research@example.com")}


def fetch_url(url: str) -> bytes:
    req = urllib.request.Request(url, headers=HEADERS)
    with urllib.request.urlopen(req, timeout=60) as resp:
        raw = resp.read()
    time.sleep(0.15)
    return raw


def html_to_text(html_bytes: bytes) -> str:
    soup = BeautifulSoup(html_bytes, "lxml")
    for tag in soup(["script", "style"]):
        tag.decompose()
    text = soup.get_text(separator="\n")
    lines = [re.sub(r"\s+", " ", ln).strip() for ln in text.splitlines()]
    lines = [ln for ln in lines if ln]
    return "\n".join(lines)


def main():
    idx = json.loads((DATA_DIR / "recent_filings_index.json").read_text())

    # Print all 10-K, 10-Q, DEF 14A and key 8-Ks
    print("=== KEY FILINGS ===")
    targets = {}
    for f in idx:
        form = f["form"]
        fdate = f["filingDate"]
        rdate = f["reportDate"]
        if form == "10-K" and fdate.startswith("2026") and "fy25_10k" not in targets:
            targets["fy25_10k"] = f
        elif form == "10-K" and fdate.startswith("2025") and "fy24_10k" not in targets:
            targets["fy24_10k"] = f
        elif form == "10-Q" and rdate.startswith("2026-09") and "q3_26_10q" not in targets:
            targets["q3_26_10q"] = f
        elif form == "10-Q" and rdate.startswith("2026-06") and "q2_26_10q" not in targets:
            targets["q2_26_10q"] = f
        elif form == "10-Q" and rdate.startswith("2026-03") and "q1_26_10q" not in targets:
            targets["q1_26_10q"] = f
        elif form == "DEF 14A" and fdate.startswith("2026") and "def14a_2026" not in targets:
            targets["def14a_2026"] = f

    for k, v in targets.items():
        print(f"  {k:15s}: {v['form']} filed {v['filingDate']} (period {v['reportDate']}) -> {v['url']}")

    # Save filing URLs map
    filing_urls = {k: v["url"] for k, v in targets.items()}

    # Download core filings
    for k in ["fy25_10k", "q3_26_10q", "def14a_2026"]:
        if k not in targets:
            continue
        out_txt = DATA_DIR / f"{k}.txt"
        out_htm = FILINGS_DIR / f"{k}.htm"
        if not out_txt.exists():
            print(f"Downloading {k}...")
            raw = fetch_url(targets[k]["url"])
            out_htm.write_bytes(raw)
            txt = html_to_text(raw)
            out_txt.write_text(txt, encoding="utf-8")
            print(f"  Saved {out_txt.name} ({len(txt):,} chars)")

    # Inspect 2026 8-Ks (Oct 20 earnings, Nov 16/10, Sep/Jun/May/Apr) and May 2025 Discover closing 8-Ks
    key_8k_dates = {"2026-11-16", "2026-11-10", "2026-10-20", "2026-09-15", "2026-07-21", "2026-06-08", "2026-06-09", "2025-05-19", "2025-05-20", "2025-05-21", "2025-05-22"}
    eight_ks = [f for f in idx if f["form"] == "8-K" and (f["filingDate"] in key_8k_dates or f["filingDate"].startswith("2025-05-1") or f["filingDate"].startswith("2025-05-2") or f["filingDate"] >= "2026-10-15")]
    print(f"\nInspecting {len(eight_ks)} key 8-Ks...")
    eight_k_summary = []
    for i, f in enumerate(eight_ks):
        try:
            idx_json = json.loads(fetch_url(f["indexUrl"]))
            items = idx_json.get("directory", {}).get("item", [])
            htm_files = [it["name"] for it in items if it["name"].endswith(".htm") and "index" not in it["name"]]
            acc_clean = f["accessionNumber"].replace("-", "")
            base = f"https://www.sec.gov/Archives/edgar/data/927628/{acc_clean}/"
            entry = {"filingDate": f["filingDate"], "accession": f["accessionNumber"], "files": htm_files, "base": base}
            eight_k_summary.append(entry)
            print(f"  8-K {f['filingDate']} ({f['accessionNumber']}): {htm_files}")
            # Download exhibits for Oct 20 2026 (Q3 earnings), Nov 16/10 2026, and May 2025 closing
            if f["filingDate"] in ("2026-10-20", "2026-11-16", "2026-11-10") or f["filingDate"].startswith("2025-05-"):
                for hf in htm_files:
                    if hf.startswith("R") and hf[1:-4].isdigit():
                        continue
                    fname = f"8k_{f['filingDate']}_{acc_clean[-4:]}_{hf}"
                    out_p = DATA_DIR / (fname.replace(".htm", ".txt"))
                    if not out_p.exists():
                        raw = fetch_url(base + hf)
                        txt = html_to_text(raw)
                        out_p.write_text(txt, encoding="utf-8")
                        print(f"    -> saved {out_p.name} ({len(txt):,} chars)")
                        if "2026-10-20" == f["filingDate"]:
                            filing_urls[f"q3_26_8k_{hf}"] = base + hf
        except Exception as e:
            print(f"  Error on 8-K {f['filingDate']}: {e}")

    (DATA_DIR / "filing_urls.json").write_text(json.dumps(filing_urls, indent=2))
    (DATA_DIR / "eight_k_index.json").write_text(json.dumps(eight_k_summary, indent=2))
    print("\nSaved filing_urls.json and eight_k_index.json")


if __name__ == "__main__":
    main()
