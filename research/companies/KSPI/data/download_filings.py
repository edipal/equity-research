#!/usr/bin/env python3
"""Download KSPI FY2025 20-F and 2026 Form 6-K exhibits from SEC EDGAR and convert HTML to clean text."""
import json, re, time, urllib.request
from pathlib import Path
from bs4 import BeautifulSoup

OUT_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/KSPI/data")
FILINGS_DIR = OUT_DIR / "filings"
FILINGS_DIR.mkdir(parents=True, exist_ok=True)
HEADERS = {"User-Agent": "EquityResearchHarness research@example.com"}
CIK_INT = "1985487"

def fetch_bytes(url: str) -> bytes:
    time.sleep(0.15)
    req = urllib.request.Request(url, headers=HEADERS)
    with urllib.request.urlopen(req, timeout=45) as r:
        return r.read()

def html_to_text(raw: bytes) -> str:
    soup = BeautifulSoup(raw, "lxml")
    for tag in soup(["script", "style"]):
        tag.decompose()
    lines = []
    for elem in soup.find_all(["h1", "h2", "h3", "h4", "p", "tr", "li"]):
        if elem.name == "tr":
            cells = [c.get_text(" ", strip=True) for c in elem.find_all(["th", "td"])]
            cells = [c for c in cells if c]
            if cells:
                lines.append(" | ".join(cells))
        elif elem.find_parent("tr") is None:
            txt = elem.get_text(" ", strip=True)
            if txt:
                lines.append(txt)
    if len(lines) < 20:
        text = soup.get_text("\n", strip=True)
        return re.sub(r"\n{3,}", "\n\n", text)
    return "\n".join(lines)

sub = json.loads((OUT_DIR / "sec_submissions.json").read_text())
recent = sub["filings"]["recent"]

targets = []
for i in range(len(recent["form"])):
    f = recent["form"][i]
    fd = recent["filingDate"][i]
    acc = recent["accessionNumber"][i]
    pdoc = recent["primaryDocument"][i]
    if (f == "20-F" and fd >= "2026-01-01") or (f == "6-K" and fd >= "2026-01-01"):
        targets.append((fd, f, acc, pdoc))

index_log = []
for fd, f, acc, pdoc in targets:
    acc_nodash = acc.replace("-", "")
    base_url = f"https://www.sec.gov/Archives/edgar/data/{CIK_INT}/{acc_nodash}"
    try:
        idx_json = json.loads(fetch_bytes(f"{base_url}/index.json").decode("utf-8"))
        items = idx_json.get("directory", {}).get("item", [])
    except Exception as e:
        print(f"Error fetching index for {fd} {f} {acc}: {e}")
        continue
    print(f"\n=== {fd} | {f} | {acc} ===")
    downloaded = []
    for item in items:
        name = item["name"]
        low = name.lower()
        # Download primary doc and htm/html exhibits (skip R*.htm XBRL viewer fragments and xml/xsd)
        if not low.endswith((".htm", ".html")):
            continue
        if re.match(r"^r\d+\.htm$", low) or low in ("filingsummary.htm",) or "index" in low:
            continue
        size = int(item.get("size") or 0)
        print(f"  -> {name} ({size:,} bytes)")
        url = f"{base_url}/{name}"
        raw = fetch_bytes(url)
        safe_prefix = f"{fd}_{f.replace('/','-')}_{acc_nodash[-6:]}"
        if f == "20-F" and name == pdoc:
            (FILINGS_DIR / "fy2025_20f.htm").write_bytes(raw)
            txt = html_to_text(raw)
            (FILINGS_DIR / "fy2025_20f.txt").write_text(txt, encoding="utf-8")
            print(f"     Saved fy2025_20f.txt ({len(txt):,} chars)")
            downloaded.append({"name": name, "saved_txt": "fy2025_20f.txt", "url": url})
        elif f == "6-K":
            stem = re.sub(r"[^a-zA-Z0-9._-]+", "_", Path(name).stem)
            txt_name = f"6k_{fd}_{stem}.txt"
            txt = html_to_text(raw)
            (FILINGS_DIR / txt_name).write_text(txt, encoding="utf-8")
            first_line = txt.splitlines()[0][:120] if txt.splitlines() else ""
            print(f"     Saved {txt_name} ({len(txt):,} chars) | {first_line}")
            downloaded.append({"name": name, "saved_txt": txt_name, "url": url, "chars": len(txt)})
    index_log.append({"filingDate": fd, "form": f, "accessionNumber": acc, "docs": downloaded})

(OUT_DIR / "sec_filings_index.json").write_text(json.dumps(index_log, indent=2))
print("\nDone! Saved sec_filings_index.json")
