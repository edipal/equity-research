#!/usr/bin/env python3
"""Extract exact historical financials, XBRL tags, segment/geo tables, debt, shares, and key notes for CRL."""
from __future__ import annotations

import json
import re
from pathlib import Path
from bs4 import BeautifulSoup
import pandas as pd

DATA_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/CRL/data")

def extract_xbrl_summary():
    cf = json.loads((DATA_DIR / "sec_companyfacts.json").read_text(encoding="utf-8"))
    us = cf["facts"].get("us-gaap", {})
    dei = cf["facts"].get("dei", {})

    tags = [
        "RevenueFromContractWithCustomerExcludingAssessedTax",
        "Revenues",
        "CostOfGoodsAndServicesSold",
        "CostOfRevenue",
        "GrossProfit",
        "SellingGeneralAndAdministrativeExpense",
        "OperatingIncomeLoss",
        "InterestExpense",
        "InterestIncomeOperating",
        "InvestmentIncomeInterest",
        "IncomeLossFromContinuingOperationsBeforeIncomeTaxesExtraordinaryItemsNoncontrollingInterest",
        "IncomeTaxExpenseBenefit",
        "ProfitLoss",
        "NetIncomeLoss",
        "NetIncomeLossAttributableToNoncontrollingInterest",
        "NetIncomeLossAvailableToCommonStockholdersBasic",
        "EarningsPerShareBasic",
        "EarningsPerShareDiluted",
        "WeightedAverageNumberOfSharesOutstandingBasic",
        "WeightedAverageNumberOfDilutedSharesOutstanding",
        "DepreciationDepletionAndAmortization",
        "DepreciationAndAmortization",
        "AmortizationOfIntangibleAssets",
        "ShareBasedCompensation",
        "NetCashProvidedByUsedInOperatingActivities",
        "PaymentsToAcquirePropertyPlantAndEquipment",
        "NetCashProvidedByUsedInInvestingActivities",
        "NetCashProvidedByUsedInFinancingActivities",
        "PaymentsForRepurchaseOfCommonStock",
        "CashAndCashEquivalentsAtCarryingValue",
        "AccountsReceivableNetCurrent",
        "InventoryNet",
        "AssetsCurrent",
        "PropertyPlantAndEquipmentNet",
        "Goodwill",
        "IntangibleAssetsNetExcludingGoodwill",
        "Assets",
        "AccountsPayableCurrent",
        "ShortTermBorrowings",
        "LongTermDebtCurrent",
        "LongTermDebtAndCapitalLeaseObligationsCurrent",
        "LiabilitiesCurrent",
        "LongTermDebtNoncurrent",
        "LongTermDebtAndCapitalLeaseObligations",
        "Liabilities",
        "RedeemableNoncontrollingInterestEquityCarryingAmount",
        "StockholdersEquity",
        "MinorityInterest",
        "StockholdersEquityIncludingPortionAttributableToNoncontrollingInterest",
    ]
    print("=== XBRL ANNUAL (10-K) FY2021-FY2025 & Q3 2026 ===")
    for tag in tags:
        if tag not in us:
            continue
        units = us[tag]["units"]
        unit_key = "USD" if "USD" in units else ("shares" if "shares" in units else ("USD/shares" if "USD/shares" in units else list(units.keys())[0]))
        vals = units[unit_key]
        # Filter 10-K full-year or balance sheet end-of-year, and 10-Q 2026-09-26
        fy_map = {}
        q3_26 = []
        for v in vals:
            form = v.get("form", "")
            end = v.get("end", "")
            start = v.get("start", "")
            val = v.get("val")
            filed = v.get("filed", "")
            fp = v.get("fp", "")
            frame = v.get("frame", "")
            if form == "10-K" and end >= "2021-12-01":
                # Check duration vs instant
                if start:
                    days = (pd.Timestamp(end) - pd.Timestamp(start)).days
                    if days < 300:
                        continue
                yr = end[:4]
                # keep latest filed for that end year
                if yr not in fy_map or filed > fy_map[yr][1]:
                    fy_map[yr] = (val, filed, end)
            if form == "10-Q" and end.startswith("2026-09"):
                if not start or (pd.Timestamp(end) - pd.Timestamp(start)).days > 200:
                    q3_26.append((val, filed, start, end))
        if fy_map or q3_26:
            scale = 1e6 if unit_key in ("USD", "shares") else 1.0
            s_fy = " | ".join(f"{yr}:{fy_map[yr][0]/scale:,.2f}" for yr in sorted(fy_map))
            s_q3 = ""
            if q3_26:
                q3_26.sort(key=lambda x: x[1])
                s_q3 = f" || 9M26/Q3:{q3_26[-1][0]/scale:,.2f}"
            print(f"{tag:55s} [{unit_key:10s}] {s_fy}{s_q3}")


def dump_html_tables(htm_path: Path, out_path: Path, keywords: list[str] | None = None):
    soup = BeautifulSoup(htm_path.read_bytes(), "lxml")
    tables = soup.find_all("table")
    lines = []
    for idx, tbl in enumerate(tables):
        rows = []
        for tr in tbl.find_all("tr"):
            cells = [re.sub(r"\s+", " ", td.get_text(" ")).strip() for td in tr.find_all(["td", "th"])]
            cells = [c for c in cells if c != ""]
            if cells:
                rows.append(" | ".join(cells))
        if not rows:
            continue
        blob = "\n".join(rows)
        if keywords is None or any(re.search(k, blob, re.I) for k in keywords):
            if len(rows) >= 3 and len(blob) > 80:
                lines.append(f"\n=== TABLE {idx} ({len(rows)} rows) ===\n" + blob)
    out_path.write_text("\n".join(lines), encoding="utf-8")
    print(f"Wrote {out_path.name}: {len(lines)} matched tables")


def main():
    extract_xbrl_summary()
    print("\n=== Extracting key HTML financial tables ===")
    kw = [
        r"Consolidated Statements of Income",
        r"Total revenue",
        r"Operating income",
        r"Total assets",
        r"Total liabilities",
        r"Operating activities",
        r"Cash flows from operating",
        r"Discovery and Safety Assessment",
        r"Research Models and Services",
        r"Manufacturing Solutions",
        r"United States",
        r"Long-term debt",
        r"Senior Notes",
        r"Credit Facility",
        r"Stock-based compensation",
        r"Restricted stock",
        r"Performance share",
        r"Stock options",
        r"Non-GAAP",
        r"Goodwill",
        r"Intangible assets",
        r"held for sale",
        r"divestiture",
    ]
    dump_html_tables(DATA_DIR / "10K_FY2025.htm", DATA_DIR / "tables_10K_FY2025.txt", kw)
    dump_html_tables(DATA_DIR / "10K_FY2023.htm", DATA_DIR / "tables_10K_FY2023.txt", kw)
    dump_html_tables(DATA_DIR / "10Q_2026-09-26.htm", DATA_DIR / "tables_10Q_Q3FY2026.txt", kw)
    dump_html_tables(DATA_DIR / "8K_20261104_000156_crl3q26earningsrelease.htm", DATA_DIR / "tables_8K_Q3FY2026.txt", None)
    dump_html_tables(DATA_DIR / "8K_20260218_000020_crl4q25earningsrelease.htm", DATA_DIR / "tables_8K_Q4FY2025.txt", None)


if __name__ == "__main__":
    main()
