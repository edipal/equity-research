#!/usr/bin/env python3
"""Parse ConocoPhillips SEC XBRL companyfacts and 10-K/10-Q/8-K filings into structured summary."""

import json
import re
from pathlib import Path

DATA_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/COP/data")


def parse_xbrl():
    cf = json.loads((DATA_DIR / "sec_companyfacts.json").read_text(encoding="utf-8"))
    gaap = cf["facts"]["us-gaap"]

    def annual_vals(tag, unit="USD", forms=("10-K",)):
        if tag not in gaap or unit not in gaap[tag]["units"]:
            return {}
        out = {}
        for rec in gaap[tag]["units"][unit]:
            if rec.get("form") not in forms:
                continue
            start = rec.get("start", "")
            end = rec.get("end", "")
            val = rec.get("val")
            filed = rec.get("filed", "")
            if start and end:
                # Annual duration (~350-375 days)
                try:
                    from datetime import date
                    d1 = date.fromisoformat(start)
                    d2 = date.fromisoformat(end)
                    days = (d2 - d1).days
                    if 340 <= days <= 380:
                        yr = d2.year
                        if yr not in out or filed > out[yr][1]:
                            out[yr] = (val, filed, start, end)
                except Exception:
                    pass
            elif end:
                yr = int(end[:4])
                if end[5:] in ("12-31", "12-30"):
                    if yr not in out or filed > out[yr][1]:
                        out[yr] = (val, filed, "", end)
        return {k: v[0] for k, v in sorted(out.items()) if k >= 2021}

    def ytd_9m_vals(tag, unit="USD"):
        if tag not in gaap or unit not in gaap[tag]["units"]:
            return {}
        out = {}
        for rec in gaap[tag]["units"][unit]:
            if rec.get("form") not in ("10-Q",):
                continue
            start = rec.get("start", "")
            end = rec.get("end", "")
            val = rec.get("val")
            filed = rec.get("filed", "")
            if start and end and end.endswith("-09-30") and start.endswith("-01-01"):
                yr = int(end[:4])
                if yr not in out or filed > out[yr][1]:
                    out[yr] = (val, filed)
            elif not start and end and end.endswith("-09-30"):
                yr = int(end[:4])
                if yr not in out or filed > out[yr][1]:
                    out[yr] = (val, filed)
        return {k: v[0] for k, v in sorted(out.items()) if k >= 2024}

    tags_to_check = [
        ("Revenues", "USD"),
        ("RevenueFromContractWithCustomerExcludingAssessedTax", "USD"),
        ("SalesRevenueNet", "USD"),
        ("OilAndGasRevenue", "USD"),
        ("IncomeLossFromEquityMethodInvestments", "USD"),
        ("GainLossOnSaleOfPropertyPlantEquipment", "USD"),
        ("OtherIncome", "USD"),
        ("CostsAndExpenses", "USD"),
        ("CostOfGoodsAndServicesSold", "USD"),
        ("OperatingCostsAndExpenses", "USD"),
        ("DepreciationDepletionAndAmortization", "USD"),
        ("ExplorationExpense", "USD"),
        ("SellingGeneralAndAdministrativeExpense", "USD"),
        ("TaxesExcludingIncomeAndExciseTaxes", "USD"),
        ("InterestExpense", "USD"),
        ("InterestAndDebtExpense", "USD"),
        ("OperatingIncomeLoss", "USD"),
        ("IncomeLossFromContinuingOperationsBeforeIncomeTaxesExtraordinaryItemsNoncontrollingInterest", "USD"),
        ("IncomeTaxExpenseBenefit", "USD"),
        ("ProfitLoss", "USD"),
        ("NetIncomeLoss", "USD"),
        ("NetIncomeLossAttributableToNoncontrollingInterest", "USD"),
        ("EarningsPerShareBasic", "USD/shares"),
        ("EarningsPerShareDiluted", "USD/shares"),
        ("WeightedAverageNumberOfSharesOutstandingBasic", "shares"),
        ("WeightedAverageNumberOfDilutedSharesOutstanding", "shares"),
        ("NetCashProvidedByUsedInOperatingActivities", "USD"),
        ("PaymentsToAcquirePropertyPlantAndEquipment", "USD"),
        ("PaymentsToAcquireOilAndGasPropertyAndEquipment", "USD"),
        ("PaymentsToAcquireProductiveAssets", "USD"),
        ("PaymentsForProceedsFromProductiveAssets", "USD"),
        ("NetCashProvidedByUsedInInvestingActivities", "USD"),
        ("NetCashProvidedByUsedInFinancingActivities", "USD"),
        ("PaymentsOfDividendsCommonStock", "USD"),
        ("PaymentsOfDividends", "USD"),
        ("PaymentsForRepurchaseOfCommonStock", "USD"),
        ("ShareBasedCompensation", "USD"),
        ("CashAndCashEquivalentsAtCarryingValue", "USD"),
        ("ShortTermInvestments", "USD"),
        ("MarketableSecuritiesCurrent", "USD"),
        ("AccountsReceivableNetCurrent", "USD"),
        ("InventoryNet", "USD"),
        ("AssetsCurrent", "USD"),
        ("PropertyPlantAndEquipmentNet", "USD"),
        ("Assets", "USD"),
        ("ShortTermBorrowings", "USD"),
        ("LongTermDebtCurrent", "USD"),
        ("DebtCurrent", "USD"),
        ("LongTermDebtNoncurrent", "USD"),
        ("LongTermDebtAndCapitalLeaseObligations", "USD"),
        ("LiabilitiesCurrent", "USD"),
        ("Liabilities", "USD"),
        ("StockholdersEquity", "USD"),
        ("MinorityInterest", "USD"),
        ("StockholdersEquityIncludingPortionAttributableToNoncontrollingInterest", "USD"),
        ("RetainedEarningsAccumulatedDeficit", "USD"),
        ("TreasuryStockValue", "USD"),
        ("TreasuryStockCommonValue", "USD"),
        ("CommonStockSharesOutstanding", "shares"),
    ]
    print("=== XBRL ANNUAL (2021-2025) & 9M/Q3 (2024-2026) ===")
    for tag, unit in tags_to_check:
        ann = annual_vals(tag, unit)
        q3 = ytd_9m_vals(tag, unit)
        if ann or q3:
            scale = 1e6 if unit in ("USD", "shares") else 1.0
            ann_s = {k: round(v / scale, 2) for k, v in ann.items()}
            q3_s = {k: round(v / scale, 2) for k, v in q3.items()}
            print(f"{tag:75s} | ANN={ann_s} | 9M/Q3={q3_s}")


if __name__ == "__main__":
    parse_xbrl()
