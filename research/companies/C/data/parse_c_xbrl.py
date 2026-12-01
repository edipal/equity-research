#!/usr/bin/env python3
"""Parse Citigroup XBRL companyfacts.json for FY2021-FY2025 and 9M/Q3 2026 ground truth."""

import json
from pathlib import Path

OUT_DIR = Path("research/companies/C/data")
facts = json.loads((OUT_DIR / "sec_companyfacts.json").read_text())
us_gaap = facts.get("facts", {}).get("us-gaap", {})
dei = facts.get("facts", {}).get("dei", {})

TAGS = [
    # Income Statement
    "InterestAndDividendIncomeOperating",
    "InterestExpense",
    "InterestIncomeExpenseNet",
    "NoninterestIncome",
    "RevenuesNetOfInterestExpense",
    "Revenues",
    "ProvisionForLoanLeaseAndOtherLosses",
    "ProvisionForLoanLossesExpensed",
    "ProvisionForCreditLosses",
    "NoninterestExpense",
    "IncomeLossFromContinuingOperationsBeforeIncomeTaxesExtraordinaryItemsNoncontrollingInterest",
    "IncomeTaxExpenseBenefit",
    "IncomeLossFromContinuingOperationsIncludingPortionAttributableToNoncontrollingInterest",
    "IncomeLossFromDiscontinuedOperationsNetOfTax",
    "ProfitLoss",
    "NetIncomeLossAttributableToNoncontrollingInterest",
    "NetIncomeLoss",
    "PreferredStockDividendsIncomeStatementImpact",
    "NetIncomeLossAvailableToCommonStockholdersBasic",
    "EarningsPerShareBasic",
    "EarningsPerShareDiluted",
    "WeightedAverageNumberOfSharesOutstandingBasic",
    "WeightedAverageNumberOfDilutedSharesOutstanding",
    "CommonStockDividendsPerShareDeclared",
    "CommonStockDividendsPerShareCashPaid",
    "ShareBasedCompensation",
    "AllocatedShareBasedCompensationExpense",
    # Balance Sheet
    "CashAndDueFromBanks",
    "InterestBearingDepositsInBanks",
    "CashCashEquivalentsAndFederalFundsSold",
    "CashAndCashEquivalentsAtCarryingValue",
    "FederalFundsSoldAndSecuritiesPurchasedUnderAgreementsToResell",
    "TradingAccountAssets",
    "AvailableForSaleSecuritiesDebtSecurities",
    "HeldToMaturitySecurities",
    "Investments",
    "LoansAndLeasesReceivableNetOfDeferredIncome",
    "LoansAndLeasesReceivableAllowance",
    "LoansAndLeasesReceivableNetReportedAmount",
    "Goodwill",
    "IntangibleAssetsNetExcludingGoodwill",
    "Assets",
    "Deposits",
    "ShortTermBorrowings",
    "LongTermDebt",
    "Liabilities",
    "PreferredStockValue",
    "CommonStockholdersEquity",
    "StockholdersEquity",
    "MinorityInterest",
    "StockholdersEquityIncludingPortionAttributableToNoncontrollingInterest",
    "CommonStockSharesOutstanding",
    # Cash Flow
    "NetCashProvidedByUsedInOperatingActivities",
    "NetCashProvidedByUsedInInvestingActivities",
    "NetCashProvidedByUsedInFinancingActivities",
    "PaymentsForRepurchaseOfCommonStock",
    "PaymentsOfDividendsCommonStock",
    "PaymentsOfDividendsPreferredStockAndPreferenceStock",
    "PaymentsOfDividends",
    "DepreciationDepletionAndAmortization",
]


def get_annual_and_ytd(tag, ns=us_gaap):
    if tag not in ns:
        return None
    units = ns[tag].get("units", {})
    unit_key = next((k for k in ("USD", "USD/shares", "shares") if k in units), None)
    if not unit_key:
        return None
    rows = units[unit_key]
    annual = {}
    q3_ytd = {}
    instant_q3_26 = None
    for r in rows:
        form = r.get("form", "")
        fp = r.get("fp", "")
        fy = r.get("fy")
        end = r.get("end", "")
        start = r.get("start", "")
        val = r.get("val")
        filed = r.get("filed", "")
        if form in ("10-K", "10-K/A") and end.endswith("-12-31") and end[:4] in ("2021", "2022", "2023", "2024", "2025"):
            yr = end[:4]
            # For duration items, require full year (start Jan 1)
            if start:
                if not start.startswith(f"{yr}-01"):
                    continue
            # Keep most recently filed value for each year
            if yr not in annual or filed >= annual[yr][1]:
                annual[yr] = (val, filed)
        if form == "10-Q" and end == "2026-09-30":
            if start:
                if start == "2026-01-01":
                    if "9M26" not in q3_ytd or filed >= q3_ytd["9M26"][1]:
                        q3_ytd["9M26"] = (val, filed)
                elif start == "2026-07-01":
                    if "Q3_26" not in q3_ytd or filed >= q3_ytd["Q3_26"][1]:
                        q3_ytd["Q3_26"] = (val, filed)
            else:
                if instant_q3_26 is None or filed >= instant_q3_26[1]:
                    instant_q3_26 = (val, filed)
        if form == "10-Q" and end == "2025-09-30":
            if start == "2025-01-01":
                if "9M25" not in q3_ytd or filed >= q3_ytd["9M25"][1]:
                    q3_ytd["9M25"] = (val, filed)
    return {
        "unit": unit_key,
        "annual": {k: v[0] for k, v in sorted(annual.items())},
        "ytd": {k: v[0] for k, v in sorted(q3_ytd.items())},
        "q3_26_instant": instant_q3_26[0] if instant_q3_26 else None,
    }


summary = {}
for t in TAGS:
    res = get_annual_and_ytd(t)
    if res and (res["annual"] or res["ytd"] or res["q3_26_instant"] is not None):
        summary[t] = res

# Also DEI EntityCommonStockSharesOutstanding
dei_sh = get_annual_and_ytd("EntityCommonStockSharesOutstanding", dei)
if dei_sh:
    summary["DEI_EntityCommonStockSharesOutstanding"] = dei_sh

(OUT_DIR / "xbrl_summary.json").write_text(json.dumps(summary, indent=2))

print(f"Extracted {len(summary)} XBRL tags.\n")
for k, v in summary.items():
    scale = 1e6 if v["unit"] in ("USD", "shares") else 1.0
    ann = {yr: round(val / scale, 2) for yr, val in v["annual"].items()}
    ytd = {p: round(val / scale, 2) for p, val in v["ytd"].items()}
    inst = round(v["q3_26_instant"] / scale, 2) if v["q3_26_instant"] is not None else None
    print(f"{k:55s} [{v['unit']:10s}] | ANN={ann} | YTD={ytd} | Q3_26={inst}")
