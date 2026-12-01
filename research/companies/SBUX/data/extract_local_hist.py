#!/usr/bin/env python3
"""Extract complete FY2022-FY2026 historical tables, store counts, comps, and DEF 14A governance locally."""

import json
import re
from pathlib import Path

DATA_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/SBUX/data")

def parse_all_historical():
    txt24 = (DATA_DIR / "10K_20240929.txt").read_text(encoding="utf-8")
    l24 = txt24.splitlines()
    txt25 = (DATA_DIR / "10K_20250928.txt").read_text(encoding="utf-8")
    l25 = txt25.splitlines()
    txt26 = (DATA_DIR / "10K_20260927.txt").read_text(encoding="utf-8")
    l26 = txt26.splitlines()
    txt_def = (DATA_DIR / "DEF14A_20260325.txt").read_text(encoding="utf-8")
    ldef = txt_def.splitlines()

    out = []

    def dump_match(lines, label, pat, span, start_min=0, occurrence=1):
        rx = re.compile(pat, re.I)
        cnt = 0
        for i, line in enumerate(lines):
            if i < start_min:
                continue
            if rx.search(line):
                cnt += 1
                if cnt == occurrence:
                    out.append(f"\n================ {label} (L{i+1}) ================")
                    out.extend(lines[i:i+span])
                    return

    # 1. FY22-FY24 IS, BS, CF, Segments, Geography, Product mix from 10K_2024
    dump_match(l24, "10K_2024 IS (FY22-FY24)", r"^CONSOLIDATED STATEMENTS OF EARNINGS$", 140, 3000)
    dump_match(l24, "10K_2024 BS (FY23-FY24)", r"^CONSOLIDATED BALANCE SHEETS$", 155, 3000)
    dump_match(l24, "10K_2024 CF (FY22-FY24)", r"^CONSOLIDATED STATEMENTS OF CASH FLOWS$", 210, 3000)
    dump_match(l24, "10K_2024 GEOGRAPHY (FY22-FY24)", r"^Information by geographic area", 70, 5000)
    dump_match(l24, "10K_2024 PRODUCT MIX (FY22-FY24)", r"^Consolidated revenue mix by product type", 60, 5000)
    dump_match(l24, "10K_2024 SEGMENTS (FY24/23/22)", r"^The table below presents financial information for our reportable", 260, 5000)
    if "10K_2024 SEGMENTS" not in "\n".join(out):
        dump_match(l24, "10K_2024 SEGMENTS ALT", r"^Fiscal 2024$", 250, 7500)

    # 2. Store summaries in FY24 and FY25 10-Ks
    dump_match(l24, "10K_2024 STORE SUMMARY", r"Company-operated and Licensed Store Summary", 120, 2000)
    dump_match(l25, "10K_2025 STORE SUMMARY", r"Company-operated and Licensed (Store|Coffeehouse) Summary", 120, 2000)

    # 3. Comparable store sales FY22-FY25 from 10K_2024 & 10K_2025 MD&A
    out.append("\n================ COMPARABLE STORE SALES MENTIONS ================")
    for name, lns in [("10K_2024", l24), ("10K_2025", l25), ("10K_2026", l26)]:
        for i, line in enumerate(lns):
            if re.search(r"comparable (store|coffeehouse) sales (increased|decreased)", line, re.I) and 2800 < i < 5200:
                out.append(f"[{name} L{i+1}] {line}")

    # 4. DEF 14A Governance, Board, Executive Comp, Beneficial Ownership
    dump_match(ldef, "DEF14A BENEFICIAL OWNERSHIP", r"Beneficial Ownership of Common Stock", 130, 500)
    dump_match(ldef, "DEF14A SUMMARY COMP TABLE", r"Summary Compensation Table", 120, 1000)
    dump_match(ldef, "DEF14A BOARD NOMINEES", r"Proposal 1.*Election of Directors", 120, 200)

    # 5. Extract exact FY22 BS from XBRL for completeness
    cf = json.loads((DATA_DIR / "sec_companyfacts.json").read_text())
    us = cf["facts"]["us-gaap"]
    bs_tags = [
        "CashAndCashEquivalentsAtCarryingValue", "ShortTermInvestments", "AccountsReceivableNetCurrent",
        "InventoryNet", "PrepaidExpenseAndOtherAssetsCurrent", "AssetsCurrent",
        "LongTermInvestments", "EquityMethodInvestments", "PropertyPlantAndEquipmentNet",
        "OperatingLeaseRightOfUseAsset", "DeferredIncomeTaxAssetsNet", "OtherAssetsNoncurrent",
        "IntangibleAssetsNetExcludingGoodwill", "Goodwill", "Assets",
        "AccountsPayableCurrent", "AccruedLiabilitiesCurrent", "EmployeeRelatedLiabilitiesCurrent",
        "OperatingLeaseLiabilityCurrent", "ContractWithCustomerLiabilityCurrent",
        "ShortTermBorrowings", "LongTermDebtCurrent", "LiabilitiesCurrent",
        "LongTermDebtNoncurrent", "OperatingLeaseLiabilityNoncurrent", "ContractWithCustomerLiabilityNoncurrent",
        "OtherLiabilitiesNoncurrent", "Liabilities",
        "CommonStockValue", "AdditionalPaidInCapitalCommonStock", "RetainedEarningsAccumulatedDeficit",
        "AccumulatedOtherComprehensiveIncomeLossNetOfTax", "StockholdersEquity", "MinorityInterest",
        "StockholdersEquityIncludingPortionAttributableToNoncontrollingInterest",
    ]
    out.append("\n================ XBRL BALANCE SHEET FY2022-FY2026 ================")
    for tag in bs_tags:
        if tag not in us:
            continue
        units = us[tag]["units"].get("USD", [])
        by_end = {}
        for x in units:
            if x.get("form") == "10-K" and x.get("fp") == "FY" and x.get("end", "") >= "2022-09-01":
                end = x["end"][:4]
                if end not in by_end or x.get("filed", "") > by_end[end].get("filed", ""):
                    by_end[end] = x
        if by_end:
            row = " | ".join(f"FY{k}: {v['val']/1e6:,.1f}" for k, v in sorted(by_end.items()))
            out.append(f"{tag:60s}: {row}")

    # 6. Check 10K_2026 Note 1 for total D&A breakdown (OpEx vs COGS)
    out.append("\n================ 10K_2026 D&A & ADVERTISING & R&D/TECH ================")
    for i, line in enumerate(l26):
        if re.search(r"(depreciation expense|advertising costs|prepaid royalty|breakage|total depreciation)", line, re.I):
            out.append(f"[10K_2026 L{i+1}] {line}")

    (DATA_DIR / "extracted_historical_and_def14a.txt").write_text("\n".join(out), encoding="utf-8")
    print(f"Wrote extracted_historical_and_def14a.txt ({len(out)} lines)")


if __name__ == "__main__":
    parse_all_historical()
