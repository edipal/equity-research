#!/usr/bin/env python3
"""Extract comprehensive structured financials, footnotes, and qualitative data from SBUX 10-K and XBRL."""

import json
import re
from pathlib import Path

DATA_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/SBUX/data")

def extract_xbrl_series():
    cf = json.loads((DATA_DIR / "sec_companyfacts.json").read_text())
    us = cf["facts"]["us-gaap"]
    dei = cf["facts"].get("dei", {})

    # Map key XBRL tags for FY2022-FY2026 (10-K annuals)
    tags = [
        "RevenueFromContractWithCustomerExcludingAssessedTax",
        "Revenues",
        "CostOfGoodsAndServicesSold",
        "OperatingIncomeLoss",
        "IncomeLossFromEquityMethodInvestments",
        "InterestIncomeExpenseNonoperatingNet",
        "InterestExpense",
        "IncomeLossFromContinuingOperationsBeforeIncomeTaxesExtraordinaryItemsNoncontrollingInterest",
        "IncomeTaxExpenseBenefit",
        "NetIncomeLoss",
        "ProfitLoss",
        "EarningsPerShareBasic",
        "EarningsPerShareDiluted",
        "WeightedAverageNumberOfSharesOutstandingBasic",
        "WeightedAverageNumberOfDilutedSharesOutstanding",
        "DepreciationDepletionAndAmortization",
        "DepreciationAndAmortization",
        "ShareBasedCompensation",
        "NetCashProvidedByUsedInOperatingActivities",
        "PaymentsToAcquirePropertyPlantAndEquipment",
        "PaymentsOfDividendsCommonStock",
        "PaymentsForRepurchaseOfCommonStock",
        "CashAndCashEquivalentsAtCarryingValue",
        "ShortTermInvestments",
        "AccountsReceivableNetCurrent",
        "InventoryNet",
        "AssetsCurrent",
        "PropertyPlantAndEquipmentNet",
        "OperatingLeaseRightOfUseAsset",
        "Goodwill",
        "IntangibleAssetsNetExcludingGoodwill",
        "EquityMethodInvestments",
        "Assets",
        "AccountsPayableCurrent",
        "ShortTermBorrowings",
        "LongTermDebtCurrent",
        "LongTermDebtNoncurrent",
        "OperatingLeaseLiabilityCurrent",
        "OperatingLeaseLiabilityNoncurrent",
        "ContractWithCustomerLiabilityCurrent",
        "ContractWithCustomerLiabilityNoncurrent",
        "LiabilitiesCurrent",
        "Liabilities",
        "StockholdersEquity",
        "StockholdersEquityIncludingPortionAttributableToNoncontrollingInterest",
        "MinorityInterest",
        "CommonStockSharesOutstanding",
    ]
    print("=== XBRL 10-K ANNUAL EXTRACT (FY2021-FY2026) ===")
    for tag in tags:
        if tag not in us:
            continue
        units = us[tag]["units"]
        unit_key = "USD" if "USD" in units else ("shares" if "shares" in units else ("USD/shares" if "USD/shares" in units else next(iter(units))))
        rows = [
            x for x in units[unit_key]
            if x.get("form") == "10-K" and x.get("fy") in (2022, 2023, 2024, 2025, 2026) and x.get("fp") == "FY"
        ]
        # Keep most recent filing per end date
        by_end = {}
        for x in rows:
            end = x.get("end", "")
            # Filter out quarterly durations if duration tag
            if x.get("start"):
                from datetime import date
                d0 = date.fromisoformat(x["start"])
                d1 = date.fromisoformat(x["end"])
                if (d1 - d0).days < 300:
                    continue
            filed = x.get("filed", "")
            if end not in by_end or filed > by_end[end]["filed"]:
                by_end[end] = x
        if by_end:
            vals = " | ".join(f"{k[:4]}:{v['val']/1e6:,.1f}M" if unit_key in ("USD", "shares") else f"{k[:4]}:{v['val']}" for k, v in sorted(by_end.items()) if k >= "2022-01-01")
            if vals:
                print(f"{tag:58s}: {vals}")


def search_10k_sections():
    txt = (DATA_DIR / "10K_20260927.txt").read_text(encoding="utf-8")
    lines = txt.splitlines()
    print(f"\n10K_20260927.txt total lines: {len(lines)}, chars: {len(txt)}")

    patterns = [
        ("ITEM 1 / STORE COUNTS / REWARDS", r"(Starbucks Rewards|90-day active|active members|Siren System|Green Apron|Back to Starbucks|Boyu)"),
        ("CHINA JV / DIVESTITURE", r"(Boyu|divestiture of Starbucks retail operations in China|536\.3|40%|joint venture)"),
        ("DEBT SCHEDULE", r"(Note 9|Note 10|Debt|Senior Notes|credit facility|commercial paper|maturities of long-term debt)"),
        ("EQUITY / SHARES / RSU / OPTIONS", r"(Note 12|Note 13|Note 14|Share-Based|RSUs|Stock Options|unvested|anti-dilutive|share repurchase)"),
        ("LEASES", r"(Note 10|Note 11|Leases|Operating lease cost|weighted-average remaining lease)"),
        ("DEFERRED REVENUE / NESTLE", r"(Global Coffee Alliance|Stored Value Card|breakage|deferred revenue)"),
        ("GEOGRAPHIC / SEGMENTS", r"(Note 15|Note 16|Note 17|Segment Reporting|Geographic|United States|China|Japan)"),
        ("COFFEE / COMMODITIES / HEDGING", r"(green coffee|arabica|fixed-price|purchase commitments|commodity)"),
        ("UNION / EMPLOYEES", r"(employees|partners|union|Workers United|collective bargaining)"),
    ]

    out_lines = []
    for title, pat in patterns:
        rx = re.compile(pat, re.I)
        hits = []
        for idx, line in enumerate(lines):
            if rx.search(line):
                hits.append(idx)
        out_lines.append(f"\n==================== {title} ({len(hits)} hits) ====================")
        # Show first 15 distinct context snippets (dedup within 8 lines)
        shown = []
        for h in hits:
            if shown and h - shown[-1] < 10:
                continue
            shown.append(h)
            if len(shown) > 15:
                break
            ctx = "\n".join(f"  L{j+1}: {lines[j]}" for j in range(max(0, h - 1), min(len(lines), h + 4)))
            out_lines.append(ctx + "\n  ---")

    (DATA_DIR / "extracted_10k_highlights.txt").write_text("\n".join(out_lines), encoding="utf-8")
    print("Wrote extracted_10k_highlights.txt")

    # Find Table of Contents & exact start lines of Consolidated Statements & Notes
    print("\n=== KEY HEADINGS IN 10K_20260927.txt ===")
    for idx, line in enumerate(lines):
        if re.match(r"^(ITEM \d+[A-Z]?\.|Note \d+:|CONSOLIDATED STATEMENTS OF|CONSOLIDATED BALANCE SHEETS|Segment Reporting|Supplemental Information)", line, re.I):
            print(f"  L{idx+1:6d}: {line[:120]}")


if __name__ == "__main__":
    extract_xbrl_series()
    search_10k_sections()
