#!/usr/bin/env python3
"""Deep extraction of WFC FY2021-FY2025 + Q1-Q3 2026 granular financial tables, segments, credit quality, CRE Office, Reg Capital, Asset Cap timeline, and DEF 14A bios."""
import json
import os
import re
import time
import urllib.request
from pathlib import Path

BASE = Path("/home/antigravity/edipal/equity-research/research/companies/WFC/data")
rel = (BASE / "q3_26_release.txt").read_text(encoding="utf-8")
sup = (BASE / "q3_26_supplement.txt").read_text(encoding="utf-8")
fy25 = (BASE / "fy25_ar.txt").read_text(encoding="utf-8")
q3_10q = (BASE / "q3_26_10q.txt").read_text(encoding="utf-8")
def14a = (BASE / "def14a_2026.txt").read_text(encoding="utf-8")


def grep_section(txt: str, pattern: str, before=2, after=35, max_hits=3):
    lines = txt.splitlines()
    out = []
    hits = 0
    i = 0
    while i < len(lines) and hits < max_hits:
        if re.search(pattern, lines[i], re.I):
            start = max(0, i - before)
            end = min(len(lines), i + after)
            out.append(f"--- MATCH line {i} ---")
            out.extend(lines[start:end])
            hits += 1
            i = end
        else:
            i += 1
    return "\n".join(out)


report = []
report.append("=== A. Q3 2026 EARNINGS RELEASE (FULL) ===")
report.append(rel[:18000])

report.append("\n=== B. Q3 2026 SUPPLEMENT — FULL SUMMARY & SEGMENTS ===")
# Dump key tables from Q3 2026 supplement
for title, pat, aft in [
    ("Consolidated Income Statement (Sup)", r"Consolidated Statement of Income", 55),
    ("Consolidated Balance Sheet (Sup)", r"Consolidated Balance Sheet", 55),
    ("Average Balances & NIM (Sup)", r"Average Balances, Yields and Rates", 55),
    ("Noninterest Income & Expense (Sup)", r"Noninterest Income|Noninterest Expense", 45),
    ("Operating Segments Summary (Sup)", r"Consumer Banking and Lending", 55),
    ("Commercial Banking (Sup)", r"^Commercial Banking\b", 45),
    ("Corporate and Investment Banking (Sup)", r"^Corporate and Investment Banking\b", 55),
    ("Wealth and Investment Management (Sup)", r"^Wealth and Investment Management\b", 45),
    ("Loans by Portfolio / CRE Office (Sup)", r"Commercial real estate|Allowance for Credit Losses for Loans", 60),
    ("Net Charge-Offs & Credit Quality (Sup)", r"Net Loan Charge-offs", 55),
    ("Tangible Common Equity & ROTCE (Sup)", r"Tangible Common Equity", 55),
    ("Regulatory Capital CET1/RWA/SLR (Sup)", r"Common Equity Tier 1|Risk-Weighted Assets|Supplementary leverage", 55),
]:
    report.append(f"\n--- {title} ---")
    report.append(grep_section(sup, pat, before=1, after=aft, max_hits=2))

report.append("\n=== C. FY25 ANNUAL REPORT — ASSET CAP, CONSENT ORDERS, SEGMENTS, GEOGRAPHY, HEADCOUNT ===")
for title, pat, aft in [
    ("Asset Cap / Regulatory Actions (FY25 AR)", r"June\s+\d+,\s+2025|February 2018 FRB|asset cap|terminated.*consent", 25),
    ("Consolidated IS FY23-FY25 (FY25 AR)", r"Consolidated Statement of Income", 55),
    ("Consolidated BS FY24-FY25 (FY25 AR)", r"Consolidated Balance Sheet", 55),
    ("Consolidated CF FY23-FY25 (FY25 AR)", r"Consolidated Statement of Cash Flows", 65),
    ("Segment Summary FY23-FY25 (FY25 AR)", r"Operating Segment Results|Table \d+.*Operating Segment", 55),
    ("Geographic / International Disclosure (FY25 AR)", r"Geographic|International|foreign|outside the United States", 20),
    ("Employees & Branches (FY25 AR)", r"full-time equivalent|employees as of|retail banking branches", 15),
    ("CRE Office Portfolio (Q3 10-Q)", r"CRE office|office portfolio|office loans", 30),
    ("CET1 / SCB / GSIB (Q3 10-Q)", r"stress capital buffer|G-SIB|CET1 ratio", 30),
]:
    src = q3_10q if "Q3 10-Q" in title else fy25
    report.append(f"\n--- {title} ---")
    report.append(grep_section(src, pat, before=1, after=aft, max_hits=2))

report.append("\n=== D. 2026 DEF 14A — EXECUTIVES, BOARD, COMPENSATION, OWNERSHIP ===")
for title, pat, aft in [
    ("Executive Officers / CEO / CFO (DEF 14A)", r"Charles W\. Scharf|Michael P\. Santomassimo|Kleber Santos|Fernando Iraola|Barry Sommers|Jon Weiss|Saul Van Beurden|Muneera|Ellen Patterson", 20),
    ("ROTCE / Compensation Targets (DEF 14A)", r"ROTCE|17%|18%|medium-term|Performance Share", 20),
    ("Beneficial Ownership (DEF 14A)", r"Security Ownership of Certain Beneficial Owners|All directors and executive officers as a group", 25),
]:
    report.append(f"\n--- {title} ---")
    report.append(grep_section(def14a, pat, before=2, after=aft, max_hits=3))

(BASE / "wfc_deep_extract.txt").write_text("\n".join(report), encoding="utf-8")
print(f"Wrote wfc_deep_extract.txt ({(BASE / 'wfc_deep_extract.txt').stat().st_size:,} bytes)")

# Also fix Citigroup (C) and TFC in peer_bank_sec_comps.json
HEADERS = {"User-Agent": os.environ.get("SEC_EDGAR_USER_AGENT", "EquityResearchHarness research@example.com")}
peers = json.loads((BASE / "peer_bank_sec_comps.json").read_text())

def fetch_json(url):
    req = urllib.request.Request(url, headers=HEADERS)
    with urllib.request.urlopen(req, timeout=45) as resp:
        return json.loads(resp.read())

# Fix Citigroup (C, CIK 0000831001)
cf_c = fetch_json("https://data.sec.gov/api/xbrl/companyfacts/CIK0000831001.json")
usg_c = cf_c["facts"]["us-gaap"]
def latest_val(usg, tag):
    if tag not in usg:
        return None, None
    u = usg[tag]["units"]
    uk = "USD" if "USD" in u else ("shares" if "shares" in u else list(u.keys())[0])
    cands = [v for v in u[uk] if v.get("form") in ("10-Q", "10-K") and not v.get("start") and v.get("end", "") >= "2025-12-31"]
    if not cands:
        return None, None
    cands.sort(key=lambda x: (x.get("end", ""), x.get("filed", "")))
    return cands[-1]["val"], cands[-1]["end"]

c_assets, c_dt = latest_val(usg_c, "Assets")
c_eq, _ = latest_val(usg_c, "StockholdersEquity")
c_pref, _ = latest_val(usg_c, "PreferredStockValue")
c_gw, _ = latest_val(usg_c, "Goodwill")
c_int, _ = latest_val(usg_c, "IntangibleAssetsNetExcludingGoodwill")
c_sh, _ = latest_val(usg_c, "CommonStockSharesOutstanding")
if c_sh is None and "dei" in cf_c["facts"]:
    cands = cf_c["facts"]["dei"]["EntityCommonStockSharesOutstanding"]["units"]["shares"]
    cands.sort(key=lambda x: (x.get("end", ""), x.get("filed", "")))
    c_sh = cands[-1]["val"]
c_com = (c_eq or 0) - (c_pref or 0)
c_tce = c_com - (c_gw or 0) - (c_int or 0)
c_ni = (peers["C"]["ltm_ni_common_m"] or 0) * 1e6
if c_assets and c_eq and c_sh:
    peers["C"].update({
        "bs_date": c_dt,
        "assets_m": round(c_assets / 1e6, 1),
        "stockholders_equity_m": round(c_eq / 1e6, 1),
        "preferred_m": round((c_pref or 0) / 1e6, 1),
        "common_equity_m": round(c_com / 1e6, 1),
        "goodwill_m": round((c_gw or 0) / 1e6, 1),
        "intangibles_m": round((c_int or 0) / 1e6, 1),
        "tce_m": round(c_tce / 1e6, 1),
        "common_shares_m": round(c_sh / 1e6, 2),
        "bvps": round(c_com / c_sh, 2),
        "tbvps": round(c_tce / c_sh, 2),
        "ltm_rotce": round(c_ni / c_tce, 4) if c_tce else None,
    })
    print("Fixed C:", peers["C"])

# Check TFC noninterest expense tag
cf_tfc = fetch_json("https://data.sec.gov/api/xbrl/companyfacts/CIK0000092230.json")
usg_tfc = cf_tfc["facts"]["us-gaap"]
for t in ["NoninterestExpense", "OperatingExpenses", "CostsAndExpenses"]:
    if t in usg_tfc:
        print("TFC expense tag:", t)
        # get LTM
        u = usg_tfc[t]["units"]["USD"]
        fy25 = [v["val"] for v in u if v.get("form") == "10-K" and v.get("start") == "2025-01-01" and v.get("end") == "2025-12-31"]
        y26 = [v["val"] for v in u if v.get("form") == "10-Q" and v.get("start") == "2026-01-01" and v.get("end") == "2026-09-30"]
        y25 = [v["val"] for v in u if v.get("form") == "10-Q" and v.get("start") == "2025-01-01" and v.get("end") == "2025-09-30"]
        if fy25 and y26 and y25:
            ltm_nie = fy25[-1] + y26[-1] - y25[-1]
            peers["TFC"]["ltm_nie_m"] = round(ltm_nie / 1e6, 1)
            if peers["TFC"]["ltm_rev_m"]:
                peers["TFC"]["ltm_efficiency"] = round((ltm_nie / 1e6) / peers["TFC"]["ltm_rev_m"], 4)
            print("Fixed TFC:", peers["TFC"]["ltm_nie_m"], peers["TFC"]["ltm_efficiency"])
            break

(BASE / "peer_bank_sec_comps.json").write_text(json.dumps(peers, indent=2))
