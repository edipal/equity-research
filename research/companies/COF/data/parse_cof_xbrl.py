#!/usr/bin/env python3
"""Parse COF SEC XBRL companyfacts.json for FY2021-FY2025 + 9M 2025/2026 + Q3 2026 + LTM."""

import json
from pathlib import Path
import pandas as pd

DATA_DIR = Path("research/companies/COF/data")

def main():
    # Check price history around 2026-11-27 and 2026-11-30
    df = pd.read_csv(DATA_DIR / "cof_price_history.csv")
    print("=== LAST 10 TRADING DAYS OF COF ===")
    print(df.tail(10)[["Date", "Open", "High", "Low", "Close", "Volume"]].to_string(index=False))

    cf = json.loads((DATA_DIR / "sec_companyfacts.json").read_text())
    usg = cf["facts"]["us-gaap"]
    dei = cf["facts"].get("dei", {})

    # Helper to extract annual (10-K) and quarterly/9M (10-Q) facts cleanly
    def get_annual_duration(tag_candidates):
        res = {}
        used_tag = None
        for tag in tag_candidates:
            if tag not in usg:
                continue
            units = usg[tag]["units"]
            unit_key = "USD" if "USD" in units else ("USD/shares" if "USD/shares" in units else ("shares" if "shares" in units else next(iter(units))))
            entries = units[unit_key]
            # Filter full year (approx 360-370 days) from 10-K
            fy_map = {}
            for e in entries:
                if e.get("form") not in ("10-K", "10-K/A"):
                    continue
                start = e.get("start", "")
                end = e.get("end", "")
                if not start or not end:
                    continue
                if end.endswith("-12-31") and start.endswith("-01-01") and start[:4] == end[:4]:
                    yr = int(end[:4])
                    if yr >= 2020:
                        # Prefer latest filed value
                        prev = fy_map.get(yr)
                        if prev is None or e.get("filed", "") >= prev[1]:
                            fy_map[yr] = (e["val"], e.get("filed", ""), e.get("accn", ""))
            if fy_map:
                used_tag = tag
                res = {yr: v[0] for yr, v in sorted(fy_map.items())}
                break
        return used_tag, res

    def get_9m_duration(tag_candidates):
        res = {}
        used_tag = None
        for tag in tag_candidates:
            if tag not in usg:
                continue
            units = usg[tag]["units"]
            unit_key = "USD" if "USD" in units else ("USD/shares" if "USD/shares" in units else ("shares" if "shares" in units else next(iter(units))))
            entries = units[unit_key]
            m_map = {}
            for e in entries:
                if e.get("form") not in ("10-Q", "10-Q/A"):
                    continue
                start = e.get("start", "")
                end = e.get("end", "")
                if start.endswith("-01-01") and end.endswith("-09-30") and start[:4] == end[:4]:
                    yr = int(end[:4])
                    if yr >= 2024:
                        prev = m_map.get(yr)
                        if prev is None or e.get("filed", "") >= prev[1]:
                            m_map[yr] = (e["val"], e.get("filed", ""))
            if m_map:
                used_tag = tag
                res = {yr: v[0] for yr, v in sorted(m_map.items())}
                break
        return used_tag, res

    def get_instant(tag_candidates):
        res = {}
        used_tag = None
        for tag in tag_candidates:
            if tag not in usg:
                continue
            units = usg[tag]["units"]
            unit_key = "USD" if "USD" in units else ("shares" if "shares" in units else next(iter(units)))
            entries = units[unit_key]
            inst = {}
            for e in entries:
                if e.get("form") not in ("10-K", "10-K/A", "10-Q", "10-Q/A"):
                    continue
                end = e.get("end", "")
                if end in ("2021-12-31", "2022-12-31", "2023-12-31", "2024-12-31", "2025-12-31", "2026-03-31", "2026-06-30", "2026-09-30"):
                    prev = inst.get(end)
                    if prev is None or e.get("filed", "") >= prev[1]:
                        inst[end] = (e["val"], e.get("filed", ""))
            if inst:
                used_tag = tag
                res = {k: v[0] for k, v in sorted(inst.items())}
                break
        return used_tag, res

    duration_specs = {
        "InterestIncome": ["InterestAndDividendIncomeOperating", "InterestIncomeOperating"],
        "InterestExpense": ["InterestExpense"],
        "NetInterestIncome": ["InterestIncomeExpenseNet"],
        "NonInterestIncome": ["NoninterestIncome"],
        "RevenuesNetOfInterest": ["RevenuesNetOfInterestExpense", "Revenues"],
        "ProvisionForCreditLosses": ["ProvisionForLoanLeaseAndOtherLosses", "ProvisionForLoanAndLeaseLosses"],
        "NonInterestExpense": ["NoninterestExpense"],
        "PreTaxIncome": ["IncomeLossFromContinuingOperationsBeforeIncomeTaxesExtraordinaryItemsNoncontrollingInterest"],
        "IncomeTax": ["IncomeTaxExpenseBenefit"],
        "NetIncome": ["NetIncomeLoss", "ProfitLoss"],
        "PreferredDividends": ["PreferredStockDividendsIncomeStatementImpact", "DividendsPreferredStock"],
        "NetIncomeToCommon": ["NetIncomeLossAvailableToCommonStockholdersBasic"],
        "DilutedEPS": ["EarningsPerShareDiluted"],
        "BasicEPS": ["EarningsPerShareBasic"],
        "DilutedShares": ["WeightedAverageNumberOfDilutedSharesOutstanding"],
        "BasicShares": ["WeightedAverageNumberOfSharesOutstandingBasic"],
        "SBC": ["ShareBasedCompensation", "AllocatedShareBasedCompensationExpense"],
        "DA": ["DepreciationDepletionAndAmortization", "DepreciationAndAmortization"],
        "CFO": ["NetCashProvidedByUsedInOperatingActivities"],
        "CFI": ["NetCashProvidedByUsedInInvestingActivities"],
        "CFF": ["NetCashProvidedByUsedInFinancingActivities"],
        "CapEx": ["PaymentsToAcquirePropertyPlantAndEquipment"],
        "Buybacks": ["PaymentsForRepurchaseOfCommonStock"],
        "CommonDividendsPaid": ["PaymentsOfDividendsCommonStock", "PaymentsOfDividends"],
    }

    instant_specs = {
        "CashAndDueFromBanks": ["CashAndDueFromBanks"],
        "InterestBearingDepositsBanks": ["InterestBearingDepositsInBanks"],
        "CashAndCashEquivalents": ["CashAndCashEquivalentsAtCarryingValue", "CashCashEquivalentsRestrictedCashAndRestrictedCashEquivalents"],
        "InvestmentSecuritiesAFS": ["AvailableForSaleSecuritiesDebtSecurities"],
        "LoansHeldForInvestment": ["FinancingReceivableExcludingAccruedInterestBeforeAllowanceForCreditLoss", "LoansAndLeasesReceivableGrossCarryingAmount"],
        "AllowanceForCreditLosses": ["FinancingReceivableAllowanceForCreditLosses", "FinancingReceivableAllowanceForCreditLossExcludingAccruedInterest"],
        "LoansNet": ["FinancingReceivableExcludingAccruedInterestAfterAllowanceForCreditLoss", "LoansAndLeasesReceivableNetReportedAmount"],
        "Goodwill": ["Goodwill"],
        "IntangiblesNet": ["IntangibleAssetsNetExcludingGoodwill", "FiniteLivedIntangibleAssetsNet"],
        "TotalAssets": ["Assets"],
        "Deposits": ["Deposits"],
        "ShortTermBorrowings": ["ShortTermBorrowings"],
        "LongTermDebt": ["LongTermDebt", "LongTermDebtAndCapitalLeaseObligations"],
        "TotalLiabilities": ["Liabilities"],
        "PreferredStock": ["PreferredStockValue"],
        "TotalEquity": ["StockholdersEquity"],
        "CommonSharesOut": ["CommonStockSharesOutstanding"],
    }

    summary = {"duration_annual": {}, "duration_9m": {}, "instant": {}}
    print("\n=== ANNUAL & 9M DURATION (USD Millions except EPS/Shares) ===")
    for name, tags in duration_specs.items():
        tag_a, ann = get_annual_duration(tags)
        tag_9, m9 = get_9m_duration(tags)
        summary["duration_annual"][name] = {"tag": tag_a, "values": ann}
        summary["duration_9m"][name] = {"tag": tag_9, "values": m9}
        div = 1.0 if "EPS" in name else 1e6
        ann_str = ", ".join(f"{y}:{v/div:,.1f}" for y, v in ann.items())
        m9_str = ", ".join(f"9M{y}:{v/div:,.1f}" for y, v in m9.items())
        print(f"  {name:26s} [{tag_a}] | {ann_str} || {m9_str}")

    print("\n=== BALANCE SHEET INSTANT (USD Millions except Shares) ===")
    for name, tags in instant_specs.items():
        tag_i, inst = get_instant(tags)
        summary["instant"][name] = {"tag": tag_i, "values": inst}
        div = 1e6
        inst_str = ", ".join(f"{k}:{v/div:,.1f}" for k, v in inst.items())
        print(f"  {name:28s} [{tag_i}] | {inst_str}")

    (DATA_DIR / "xbrl_summary.json").write_text(json.dumps(summary, indent=2))
    print("\nSaved xbrl_summary.json")


if __name__ == "__main__":
    main()
