#!/usr/bin/env python3
"""Parse WFC SEC XBRL facts, fetch Exhibit 13 (FY25 Annual Report) & Q3 2026 Earnings Supplement, and check Asset Cap 8-K."""
import json
import os
import re
import time
import urllib.request
from pathlib import Path
from bs4 import BeautifulSoup
import pandas as pd

BASE = Path("/home/antigravity/edipal/equity-research/research/companies/WFC/data")
FILINGS = BASE / "filings"
HEADERS = {"User-Agent": os.environ.get("SEC_EDGAR_USER_AGENT", "EquityResearchHarness research@example.com")}
CIK_NUM = "72971"


def fetch_url(url: str, out_path: Path | None = None) -> bytes:
    req = urllib.request.Request(url, headers=HEADERS)
    with urllib.request.urlopen(req, timeout=45) as resp:
        data = resp.read()
    if out_path is not None:
        out_path.write_bytes(data)
    time.sleep(0.15)
    return data


print("=== 1. Recent WFC Price History ===")
df_px = pd.read_csv(BASE / "wfc_price_history.csv")
print(df_px.tail(7)[["Date", "Open", "High", "Low", "Close", "Volume"]].to_string(index=False))

print("\n=== 2. Check FY25 10-K Index (Exhibit 13) & Q3 26 8-K Index ===")
for label, acc in [("FY25_10K", "0000072971-26-000133"), ("Q3_26_8K", "0000072971-26-000318")]:
    acc_nd = acc.replace("-", "")
    idx_url = f"https://www.sec.gov/Archives/edgar/data/{CIK_NUM}/{acc_nd}/index.json"
    idx = json.loads(fetch_url(idx_url))
    items = idx["directory"]["item"]
    print(f"  {label} ({acc}):")
    for it in items:
        nm = it["name"]
        sz = it.get("size", "")
        if nm.endswith((".htm", ".html")) and not nm.startswith("R") and sz:
            print(f"    {nm:40s} size={sz}")
            if label == "FY25_10K" and ("ex13" in nm.lower() or "ex-13" in nm.lower() or int(sz) > 2_000_000):
                out = FILINGS / f"FY25_AnnualReport_{nm}"
                if not out.exists():
                    fetch_url(f"https://www.sec.gov/Archives/edgar/data/{CIK_NUM}/{acc_nd}/{nm}", out)
                    print(f"      -> Downloaded {out.name}")
            if label == "Q3_26_8K" and int(sz) > 20_000:
                out = FILINGS / f"Q3_26_8K_{nm}"
                if not out.exists():
                    fetch_url(f"https://www.sec.gov/Archives/edgar/data/{CIK_NUM}/{acc_nd}/{nm}", out)
                    print(f"      -> Downloaded {out.name}")

print("\n=== 3. Check 2025 8-Ks for Fed Asset Cap Termination ===")
subs = json.loads((BASE / "sec_submissions.json").read_text())
rec = subs["filings"]["recent"]
for i in range(len(rec["form"])):
    if rec["form"][i] == "8-K" and "2025-01-01" <= rec["filingDate"][i] <= "2025-12-31":
        print(f"  8-K filed={rec['filingDate'][i]} acc={rec['accessionNumber'][i]} items={rec['items'][i]} doc={rec['primaryDocument'][i]}")

print("\n=== 4. Extract Key XBRL Facts (FY2021-FY2025 + Q3 2025/2026) ===")
cf = json.loads((BASE / "sec_companyfacts.json").read_text())
usg = cf["facts"]["us-gaap"]

TAGS = [
    # Core Revenue / NII / Non-Interest Income
    "InterestAndDividendIncomeOperating",
    "InterestExpense",
    "InterestIncomeExpenseNet",
    "NoninterestIncome",
    "Revenues",
    "RevenuesNetOfInterestExpense",
    "ProvisionForLoanLossesExpensed",
    "ProvisionForLoanLeaseAndOtherLosses",
    "FinancingReceivableCreditLossExpenseReversal",
    "NoninterestExpense",
    "IncomeLossFromContinuingOperationsBeforeIncomeTaxesExtraordinaryItemsNoncontrollingInterest",
    "IncomeTaxExpenseBenefit",
    "ProfitLoss",
    "NetIncomeLoss",
    "NetIncomeLossAvailableToCommonStockholdersBasic",
    "PreferredStockDividendsIncomeStatementImpact",
    "PreferredStockDividendsAndOtherAdjustments",
    "EarningsPerShareBasic",
    "EarningsPerShareDiluted",
    "WeightedAverageNumberOfSharesOutstandingBasic",
    "WeightedAverageNumberOfDilutedSharesOutstanding",
    "CommonStockDividendsPerShareDeclared",
    "CommonStockDividendsPerShareCashPaid",
    # Balance Sheet
    "CashAndCashEquivalentsAtCarryingValue",
    "CashCashEquivalentsRestrictedCashAndRestrictedCashEquivalents",
    "CashAndDueFromBanks",
    "InterestBearingDepositsInBanks",
    "FederalFundsSoldAndSecuritiesPurchasedUnderAgreementsToResell",
    "TradingSecuritiesDebt",
    "AvailableForSaleSecuritiesDebtSecurities",
    "HeldToMaturitySecurities",
    "LoansAndLeasesReceivableNetOfDeferredIncome",
    "LoansAndLeasesReceivableAllowance",
    "FinancingReceivableAllowanceForCreditLosses",
    "LoansAndLeasesReceivableNetReportedAmount",
    "Goodwill",
    "IntangibleAssetsNetExcludingGoodwill",
    "ServicingAssetAtFairValueAmount",
    "Assets",
    "Deposits",
    "NoninterestBearingDepositLiabilities",
    "InterestBearingDepositLiabilities",
    "ShortTermBorrowings",
    "LongTermDebt",
    "Liabilities",
    "PreferredStockValue",
    "CommonStockValue",
    "AdditionalPaidInCapitalCommonStock",
    "RetainedEarningsAccumulatedDeficit",
    "AccumulatedOtherComprehensiveIncomeLossNetOfTax",
    "TreasuryStockCommonValue",
    "StockholdersEquity",
    "StockholdersEquityIncludingPortionAttributableToNoncontrollingInterest",
    "MinorityInterest",
    "CommonStockSharesOutstanding",
    # Cash Flow
    "NetCashProvidedByUsedInOperatingActivities",
    "NetCashProvidedByUsedInInvestingActivities",
    "NetCashProvidedByUsedInFinancingActivities",
    "ShareBasedCompensation",
    "DepreciationDepletionAndAmortization",
    "DepreciationAndAmortization",
    "PaymentsToAcquirePropertyPlantAndEquipment",
    "PaymentsForRepurchaseOfCommonStock",
    "PaymentsOfDividendsCommonStock",
    "PaymentsOfDividendsPreferredStockAndPreferenceStock",
    "PaymentsOfDividends",
]

summary = {"annual": {}, "ytd_9m": {}, "instant_q3": {}}

for tag in TAGS:
    if tag not in usg:
        continue
    units = usg[tag]["units"]
    unit_key = "USD" if "USD" in units else ("USD/shares" if "USD/shares" in units else ("shares" if "shares" in units else list(units.keys())[0]))
    vals = units[unit_key]
    ann = {}
    ytd = {}
    q3_inst = {}
    for v in vals:
        form = v.get("form", "")
        end = v.get("end", "")
        start = v.get("start", "")
        val = v.get("val")
        filed = v.get("filed", "")
        if form in ("10-K", "10-K/A") and end.endswith("-12-31") and "2021-12-31" <= end <= "2025-12-31":
            yr = end[:4]
            if start:
                # duration: must be full year (~360-370 days)
                if start.startswith(f"{yr}-01-01"):
                    if yr not in ann or filed >= ann[yr][1]:
                        ann[yr] = (val, filed)
            else:
                if yr not in ann or filed >= ann[yr][1]:
                    ann[yr] = (val, filed)
        elif form in ("10-Q", "10-Q/A") and end in ("2025-09-30", "2026-09-30"):
            yr = end[:4]
            if start:
                if start == f"{yr}-01-01":
                    if yr not in ytd or filed >= ytd[yr][1]:
                        ytd[yr] = (val, filed)
            else:
                if yr not in q3_inst or filed >= q3_inst[yr][1]:
                    q3_inst[yr] = (val, filed)
    if ann:
        summary["annual"][tag] = {k: v[0] for k, v in sorted(ann.items())}
    if ytd:
        summary["ytd_9m"][tag] = {k: v[0] for k, v in sorted(ytd.items())}
    if q3_inst:
        summary["instant_q3"][tag] = {k: v[0] for k, v in sorted(q3_inst.items())}

(BASE / "xbrl_summary.json").write_text(json.dumps(summary, indent=2))
print("Saved xbrl_summary.json. Key annual figures ($M or per-share):")
for tag in [
    "InterestIncomeExpenseNet", "NoninterestIncome", "Revenues", "RevenuesNetOfInterestExpense",
    "ProvisionForLoanLeaseAndOtherLosses", "FinancingReceivableCreditLossExpenseReversal",
    "NoninterestExpense", "IncomeLossFromContinuingOperationsBeforeIncomeTaxesExtraordinaryItemsNoncontrollingInterest",
    "IncomeTaxExpenseBenefit", "NetIncomeLoss", "NetIncomeLossAvailableToCommonStockholdersBasic",
    "EarningsPerShareDiluted", "WeightedAverageNumberOfDilutedSharesOutstanding",
    "Assets", "Deposits", "LoansAndLeasesReceivableNetReportedAmount", "Liabilities", "StockholdersEquity",
    "StockholdersEquityIncludingPortionAttributableToNoncontrollingInterest", "PreferredStockValue", "Goodwill",
    "NetCashProvidedByUsedInOperatingActivities", "ShareBasedCompensation", "DepreciationDepletionAndAmortization",
    "PaymentsForRepurchaseOfCommonStock", "PaymentsOfDividendsCommonStock"
]:
    if tag in summary["annual"]:
        d = summary["annual"][tag]
        scale = 1e6 if any(abs(x) > 1e6 for x in d.values()) else 1.0
        fmt = {k: round(v / scale, 2) for k, v in d.items()}
        print(f"  {tag:55s}: {fmt}")

print("\nKey 9M25 vs 9M26 YTD duration figures:")
for tag in [
    "InterestIncomeExpenseNet", "NoninterestIncome", "Revenues", "RevenuesNetOfInterestExpense",
    "ProvisionForLoanLeaseAndOtherLosses", "NoninterestExpense",
    "IncomeLossFromContinuingOperationsBeforeIncomeTaxesExtraordinaryItemsNoncontrollingInterest",
    "IncomeTaxExpenseBenefit", "NetIncomeLoss", "NetIncomeLossAvailableToCommonStockholdersBasic",
    "EarningsPerShareDiluted", "WeightedAverageNumberOfDilutedSharesOutstanding",
    "NetCashProvidedByUsedInOperatingActivities", "ShareBasedCompensation",
    "PaymentsForRepurchaseOfCommonStock", "PaymentsOfDividendsCommonStock"
]:
    if tag in summary["ytd_9m"]:
        d = summary["ytd_9m"][tag]
        scale = 1e6 if any(abs(x) > 1e6 for x in d.values()) else 1.0
        fmt = {k: round(v / scale, 2) for k, v in d.items()}
        print(f"  {tag:55s}: {fmt}")

print("\nKey Q3 2025 vs Q3 2026 Balance Sheet instant figures:")
for tag in [
    "CashAndCashEquivalentsAtCarryingValue", "Assets", "Deposits",
    "LoansAndLeasesReceivableNetReportedAmount", "FinancingReceivableAllowanceForCreditLosses",
    "Goodwill", "Liabilities", "PreferredStockValue", "StockholdersEquity",
    "StockholdersEquityIncludingPortionAttributableToNoncontrollingInterest", "CommonStockSharesOutstanding"
]:
    if tag in summary["instant_q3"]:
        d = summary["instant_q3"][tag]
        scale = 1e6 if any(abs(x) > 1e6 for x in d.values()) else 1.0
        fmt = {k: round(v / scale, 2) for k, v in d.items()}
        print(f"  {tag:55s}: {fmt}")
