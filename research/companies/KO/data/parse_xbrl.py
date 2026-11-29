#!/usr/bin/env python3
"""Parse KO SEC EDGAR XBRL companyfacts and primary HTML filings."""
import json
import re
from pathlib import Path
from bs4 import BeautifulSoup

DATA = Path("research/companies/KO/data")
facts = json.loads((DATA / "companyfacts.json").read_text())
us_gaap = facts["facts"]["us-gaap"]
dei = facts["facts"]["dei"]

def get_annual_series(tag, years=(2021, 2022, 2023, 2024, 2025), unit="USD", instant=False):
    if tag not in us_gaap:
        return {}
    items = us_gaap[tag]["units"].get(unit, [])
    out = {}
    for it in items:
        if it.get("form") != "10-K":
            continue
        end = it.get("end", "")
        if not end:
            continue
        yr = int(end[:4])
        if yr not in years:
            continue
        if not instant:
            start = it.get("start", "")
            if not start:
                continue
            # Check full year (~350-375 days)
            from datetime import date
            d0 = date.fromisoformat(start)
            d1 = date.fromisoformat(end)
            if not (350 <= (d1 - d0).days <= 375):
                continue
        else:
            # Must be Dec 31
            if not end.endswith("-12-31"):
                continue
        # Prefer latest filing date
        filed = it.get("filed", "")
        if yr not in out or filed > out[yr][1]:
            out[yr] = (it["val"], filed, end)
    return {yr: v[0] for yr, v in sorted(out.items())}

def get_9m_series(tag, unit="USD", instant=False):
    if tag not in us_gaap:
        return {}
    items = us_gaap[tag]["units"].get(unit, [])
    out = {}
    for it in items:
        if it.get("form") != "10-Q":
            continue
        end = it.get("end", "")
        if not (end.startswith("2025-09") or end.startswith("2025-10") or end.startswith("2026-09") or end.startswith("2026-10")):
            continue
        yr = int(end[:4])
        if not instant:
            start = it.get("start", "")
            if not start:
                continue
            from datetime import date
            d0 = date.fromisoformat(start)
            d1 = date.fromisoformat(end)
            days = (d1 - d0).days
            if not (250 <= days <= 290):
                continue
        filed = it.get("filed", "")
        if yr not in out or filed > out[yr][1]:
            out[yr] = (it["val"], filed, end)
    return {yr: v[0] for yr, v in sorted(out.items())}

print("=== INCOME STATEMENT TAGS (USD $M) ===")
is_tags = [
    "RevenueFromContractWithCustomerExcludingAssessedTax",
    "CostOfGoodsAndServicesSold",
    "GrossProfit",
    "SellingGeneralAndAdministrativeExpense",
    "OtherOperatingIncomeExpenseNet",
    "OperatingIncomeLoss",
    "InvestmentIncomeInterest",
    "InterestExpense",
    "IncomeLossFromEquityMethodInvestments",
    "OtherNonoperatingIncomeExpense",
    "IncomeLossFromContinuingOperationsBeforeIncomeTaxesExtraordinaryItemsNoncontrollingInterest",
    "IncomeTaxExpenseBenefit",
    "ProfitLoss",
    "NetIncomeLossAttributableToNoncontrollingInterest",
    "NetIncomeLoss",
]
for t in is_tags:
    ann = get_annual_series(t)
    m9 = get_9m_series(t)
    ann_m = {k: round(v/1e6, 1) for k, v in ann.items()}
    m9_m = {k: round(v/1e6, 1) for k, v in m9.items()}
    print(f"{t[:52]:52s} | Ann: {ann_m} | 9M: {m9_m}")

print("\n=== SHARES & EPS ===")
for t, u in [
    ("WeightedAverageNumberOfSharesOutstandingBasic", "shares"),
    ("WeightedAverageNumberOfDilutedSharesOutstanding", "shares"),
    ("EarningsPerShareBasic", "USD/shares"),
    ("EarningsPerShareDiluted", "USD/shares"),
    ("CommonStockDividendsPerShareDeclared", "USD/shares"),
]:
    ann = get_annual_series(t, unit=u)
    m9 = get_9m_series(t, unit=u)
    if u == "shares":
        ann = {k: round(v/1e6, 1) for k, v in ann.items()}
        m9 = {k: round(v/1e6, 1) for k, v in m9.items()}
    print(f"{t[:52]:52s} | Ann: {ann} | 9M: {m9}")

print("\n=== CASH FLOW TAGS (USD $M) ===")
cf_tags = [
    "DepreciationDepletionAndAmortization",
    "ShareBasedCompensation",
    "DeferredIncomeTaxExpenseBenefit",
    "NetCashProvidedByUsedInOperatingActivities",
    "PaymentsToAcquirePropertyPlantAndEquipment",
    "PaymentsToAcquireBusinessesNetOfCashAcquired",
    "ProceedsFromDivestitureOfBusinesses",
    "NetCashProvidedByUsedInInvestingActivities",
    "ProceedsFromIssuanceOfDebt",
    "RepaymentsOfDebt",
    "PaymentsForRepurchaseOfCommonStock",
    "PaymentsOfDividends",
    "NetCashProvidedByUsedInFinancingActivities",
]
for t in cf_tags:
    ann = get_annual_series(t)
    m9 = get_9m_series(t)
    ann_m = {k: round(v/1e6, 1) for k, v in ann.items()}
    m9_m = {k: round(v/1e6, 1) for k, v in m9.items()}
    print(f"{t[:52]:52s} | Ann: {ann_m} | 9M: {m9_m}")

print("\n=== BALANCE SHEET TAGS (USD $M) ===")
bs_tags = [
    "CashAndCashEquivalentsAtCarryingValue",
    "ShortTermInvestments",
    "MarketableSecuritiesCurrent",
    "AccountsReceivableNetCurrent",
    "InventoryNet",
    "PrepaidExpenseAndOtherAssetsCurrent",
    "AssetsOfDisposalGroupIncludingDiscontinuedOperationCurrent",
    "AssetsCurrent",
    "EquityMethodInvestments",
    "OtherInvestments",
    "PropertyPlantAndEquipmentNet",
    "IndefiniteLivedTrademarks",
    "Goodwill",
    "OtherIntangibleAssetsNet",
    "OtherAssetsNoncurrent",
    "Assets",
    "AccountsPayableAndAccruedLiabilitiesCurrent",
    "ShortTermBorrowings",
    "LongTermDebtCurrent",
    "AccruedIncomeTaxesCurrent",
    "LiabilitiesOfDisposalGroupIncludingDiscontinuedOperationCurrent",
    "LiabilitiesCurrent",
    "LongTermDebtNoncurrent",
    "OtherLiabilitiesNoncurrent",
    "DeferredIncomeTaxLiabilitiesNet",
    "Liabilities",
    "CommonStockValue",
    "AdditionalPaidInCapitalCommonStock",
    "RetainedEarningsAccumulatedDeficit",
    "AccumulatedOtherComprehensiveIncomeLossNetOfTax",
    "TreasuryStockValue",
    "StockholdersEquity",
    "MinorityInterest",
    "StockholdersEquityIncludingPortionAttributableToNoncontrollingInterest",
]
for t in bs_tags:
    ann = get_annual_series(t, instant=True)
    m9 = get_9m_series(t, instant=True)
    ann_m = {k: round(v/1e6, 1) for k, v in ann.items()}
    m9_m = {k: round(v/1e6, 1) for k, v in m9.items()}
    if ann_m or m9_m:
        print(f"{t[:52]:52s} | Ann: {ann_m} | Q3: {m9_m}")
