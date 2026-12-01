#!/usr/bin/env python3
"""Extract exact historical financial statements, segment tables, debt, SBC, shares, and governance from NKE SEC filings."""

from __future__ import annotations

import json
import re
from pathlib import Path

DATA_DIR = Path("research/companies/NKE/data")


def extract_xbrl_series() -> dict:
    cf = json.loads((DATA_DIR / "sec_companyfacts.json").read_text(encoding="utf-8"))
    gaap = cf.get("facts", {}).get("us-gaap", {})
    dei = cf.get("facts", {}).get("dei", {})

    tags = {
        "Revenues": ["RevenueFromContractWithCustomerExcludingAssessedTax", "Revenues"],
        "CostOfGoodsAndServicesSold": ["CostOfGoodsAndServicesSold", "CostOfRevenue"],
        "GrossProfit": ["GrossProfit"],
        "DemandCreation": ["AdvertisingExpense", "MarketingExpense"],
        "SGandA": ["SellingGeneralAndAdministrativeExpense"],
        "OperatingIncome": ["OperatingIncomeLoss"],
        "InterestNet": ["InterestIncomeExpenseNet", "InterestExpense"],
        "OtherIncomeExpenseNet": ["OtherNonoperatingIncomeExpense", "NonoperatingIncomeExpense"],
        "PretaxIncome": ["IncomeLossFromContinuingOperationsBeforeIncomeTaxesExtraordinaryItemsNoncontrollingInterest"],
        "IncomeTax": ["IncomeTaxExpenseBenefit"],
        "NetIncome": ["NetIncomeLoss"],
        "EPSBasic": ["EarningsPerShareBasic"],
        "EPSDiluted": ["EarningsPerShareDiluted"],
        "SharesBasic": ["WeightedAverageNumberOfSharesOutstandingBasic"],
        "SharesDiluted": ["WeightedAverageNumberOfDilutedSharesOutstanding"],
        "DividendsPerShare": ["CommonStockDividendsPerShareDeclared"],
        "Depreciation": ["Depreciation", "DepreciationDepletionAndAmortization", "DepreciationAndAmortization"],
        "SBC": ["ShareBasedCompensation", "AllocatedShareBasedCompensationExpense"],
        "CFO": ["NetCashProvidedByUsedInOperatingActivities"],
        "CapEx": ["PaymentsToAcquirePropertyPlantAndEquipment"],
        "DividendsPaid": ["PaymentsOfDividendsCommonStock", "PaymentsOfDividends"],
        "ShareRepurchases": ["PaymentsForRepurchaseOfCommonStock"],
        "Cash": ["CashAndCashEquivalentsAtCarryingValue"],
        "ShortTermInvestments": ["ShortTermInvestments"],
        "AccountsReceivable": ["AccountsReceivableNetCurrent"],
        "Inventory": ["InventoryNet"],
        "PrepaidOtherCurrent": ["PrepaidExpenseAndOtherAssetsCurrent"],
        "CurrentAssets": ["AssetsCurrent"],
        "PPE": ["PropertyPlantAndEquipmentNet"],
        "ROUAssets": ["OperatingLeaseRightOfUseAsset"],
        "Intangibles": ["IntangibleAssetsNetExcludingGoodwill"],
        "Goodwill": ["Goodwill"],
        "DeferredTaxOtherNonCurrentAssets": ["DeferredIncomeTaxesAndOtherAssetsNoncurrent"],
        "TotalAssets": ["Assets"],
        "CurrentDebt": ["LongTermDebtCurrent", "ShortTermBorrowings"],
        "NotesPayable": ["NotesPayableCurrent"],
        "AccountsPayable": ["AccountsPayableCurrent"],
        "CurrentLeaseLiab": ["OperatingLeaseLiabilityCurrent"],
        "AccruedLiabilities": ["AccruedLiabilitiesCurrent"],
        "IncomeTaxesPayable": ["AccruedIncomeTaxesCurrent"],
        "CurrentLiabilities": ["LiabilitiesCurrent"],
        "LongTermDebt": ["LongTermDebtNoncurrent"],
        "LongTermLeaseLiab": ["OperatingLeaseLiabilityNoncurrent"],
        "DeferredTaxOtherNonCurrentLiab": ["DeferredIncomeTaxesAndOtherLiabilitiesNoncurrent"],
        "TotalLiabilities": ["Liabilities"],
        "StockholdersEquity": ["StockholdersEquity"],
        "RetainedEarnings": ["RetainedEarningsAccumulatedDeficit"],
        "AOCI": ["AccumulatedOtherComprehensiveIncomeLossNetOfTax"],
        "CapitalInExcess": ["AdditionalPaidInCapitalCommonStock", "AdditionalPaidInCapital"],
    }

    out = {"annual": {}, "q1": {}}
    for label, candidates in tags.items():
        found_ann = {}
        found_q1 = {}
        for tag in candidates:
            node = gaap.get(tag) or dei.get(tag)
            if not node:
                continue
            units = node.get("units", {})
            unit_key = "USD" if "USD" in units else ("USD/shares" if "USD/shares" in units else ("shares" if "shares" in units else None))
            if not unit_key:
                continue
            for item in units[unit_key]:
                form = item.get("form", "")
                end = item.get("end", "")
                start = item.get("start", "")
                val = item.get("val")
                filed = item.get("filed", "")
                frame = item.get("frame", "")
                if val is None:
                    continue
                # Annual FY ends May 31 (05-31)
                if form == "10-K" and end.endswith("-05-31"):
                    fy = int(end[:4])
                    if fy < 2021:
                        continue
                    # For duration items, require ~360-370 days
                    if start:
                        y0, m0, d0 = map(int, start.split("-"))
                        y1, m1, d1 = map(int, end.split("-"))
                        days = (y1 - y0) * 365 + (m1 - m0) * 30 + (d1 - d0)
                        if days < 330 or days > 390:
                            continue
                    prev = found_ann.get(fy)
                    if prev is None or filed > prev["filed"]:
                        found_ann[fy] = {"val": val, "filed": filed, "tag": tag, "unit": unit_key}
                # Q1 ends Aug 31 (08-31)
                if form == "10-Q" and end.endswith("-08-31"):
                    qfy = int(end[:4]) + 1  # Aug 2026 = Q1 FY2027
                    if qfy < 2025:
                        continue
                    if start:
                        y0, m0, d0 = map(int, start.split("-"))
                        y1, m1, d1 = map(int, end.split("-"))
                        days = (y1 - y0) * 365 + (m1 - m0) * 30 + (d1 - d0)
                        if days < 75 or days > 110:
                            continue
                    prev = found_q1.get(qfy)
                    if prev is None or filed > prev["filed"]:
                        found_q1[qfy] = {"val": val, "filed": filed, "tag": tag, "unit": unit_key}
            if found_ann:
                break
        out["annual"][label] = found_ann
        out["q1"][label] = found_q1
    return out


def grep_section(txt_path: Path, pattern: str, before: int = 2, after: int = 80, max_hits: int = 3) -> list[str]:
    if not txt_path.exists():
        return []
    lines = txt_path.read_text(encoding="utf-8").splitlines()
    hits = []
    rx = re.compile(pattern, re.I)
    for i, ln in enumerate(lines):
        if rx.search(ln):
            chunk = "\n".join(lines[max(0, i - before) : min(len(lines), i + after)])
            hits.append(f"--- Line {i+1} ---\n{chunk}")
            if len(hits) >= max_hits:
                break
    return hits


if __name__ == "__main__":
    xbrl = extract_xbrl_series()
    (DATA_DIR / "xbrl_summary.json").write_text(json.dumps(xbrl, indent=2), encoding="utf-8")

    print("=== ANNUAL XBRL SUMMARY ($M or $/sh or M sh) ===")
    years = [2022, 2023, 2024, 2025, 2026]
    header = f"{'Metric':<30}" + "".join(f"{'FY'+str(y):>12}" for y in years) + f"{'Q1FY26':>12}{'Q1FY27':>12}"
    print(header)
    print("-" * len(header))
    for label, ann in xbrl["annual"].items():
        q1 = xbrl["q1"].get(label, {})
        row = f"{label:<30}"
        for y in years:
            entry = ann.get(y)
            if not entry:
                row += f"{'-':>12}"
            else:
                v = entry["val"]
                u = entry["unit"]
                if u == "USD":
                    row += f"{v/1e6:>12,.1f}"
                elif u == "shares":
                    row += f"{v/1e6:>12,.1f}"
                else:
                    row += f"{v:>12,.2f}"
        for qy in [2026, 2027]:
            entry = q1.get(qy)
            if not entry:
                row += f"{'-':>12}"
            else:
                v = entry["val"]
                u = entry["unit"]
                if u == "USD":
                    row += f"{v/1e6:>12,.1f}"
                elif u == "shares":
                    row += f"{v/1e6:>12,.1f}"
                else:
                    row += f"{v:>12,.2f}"
        print(row)
