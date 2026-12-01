#!/usr/bin/env python3
"""Download EXPE Q3 2026 8-K earnings release + extract comprehensive XBRL & filing tables."""

import json
import re
import time
import urllib.request
from pathlib import Path
from bs4 import BeautifulSoup

OUT_DIR = Path("research/companies/EXPE/data")
HEADERS = {"User-Agent": "EquityResearchHarness research@example.com"}
CIK_INT = "1324424"


def fetch_text(url: str) -> str:
    req = urllib.request.Request(url, headers=HEADERS)
    with urllib.request.urlopen(req, timeout=30) as r:
        return r.read().decode("utf-8", errors="ignore")


def download_8k_exhibits():
    # Fetch index for Q3 2026 8-K (0001324424-26-000059) and Q4 2025 8-K (0001324424-26-000005) and Apr/Mar 2026 8-Ks
    accs = [
        ("q3_2026_er", "0001324424-26-000059"),
        ("q2_2026_er", "0001324424-26-000051"),
        ("q4_2025_er", "0001324424-26-000005"),
        ("8k_2026_04_23", "0001324424-26-000016"),
        ("8k_2026_04_10", "0001104659-26-042073"),
        ("8k_2026_03_30", "0001104659-26-036875"),
    ]
    for label, acc in accs:
        acc_nd = acc.replace("-", "")
        idx_url = f"https://www.sec.gov/Archives/edgar/data/{CIK_INT}/{acc_nd}/index.json"
        try:
            time.sleep(0.15)
            idx = json.loads(fetch_text(idx_url))
            items = idx["directory"]["item"]
            print(f"\n8-K {label} ({acc}):")
            for it in items:
                name = it["name"]
                if name.endswith(".htm") and not name.startswith("R"):
                    print(f"  -> {name} ({it.get('size')} B)")
                    if "99" in name or "ex99" in name.lower() or "8k" in name.lower() or name.startswith("expe-") or name.startswith("tm"):
                        time.sleep(0.15)
                        txt = fetch_text(f"https://www.sec.gov/Archives/edgar/data/{CIK_INT}/{acc_nd}/{name}")
                        (OUT_DIR / f"{label}_{name}").write_text(txt)
        except Exception as e:
            print(f"WARN {label}: {e}")


def extract_xbrl_summary():
    cf = json.loads((OUT_DIR / "sec_companyfacts.json").read_text())
    us_gaap = cf.get("facts", {}).get("us-gaap", {})
    dei = cf.get("facts", {}).get("dei", {})

    # Key tags to inspect for FY2021-FY2025 (10-K) and 9M 2025/2026 & Q3 2026 (10-Q)
    tags = [
        "RevenueFromContractWithCustomerExcludingAssessedTax",
        "Revenues",
        "CostOfGoodsAndServicesSold",
        "CostOfRevenue",
        "GrossProfit",
        "SellingAndMarketingExpense",
        "TechnologyAndContentExpense",
        "GeneralAndAdministrativeExpense",
        "OperatingIncomeLoss",
        "InterestExpense",
        "InvestmentIncomeInterest",
        "IncomeLossFromContinuingOperationsBeforeIncomeTaxesExtraordinaryItemsNoncontrollingInterest",
        "IncomeTaxExpenseBenefit",
        "NetIncomeLoss",
        "ProfitLoss",
        "NetIncomeLossAttributableToNoncontrollingInterest",
        "EarningsPerShareBasic",
        "EarningsPerShareDiluted",
        "WeightedAverageNumberOfSharesOutstandingBasic",
        "WeightedAverageNumberOfDilutedSharesOutstanding",
        "NetCashProvidedByUsedInOperatingActivities",
        "PaymentsToAcquirePropertyPlantAndEquipment",
        "PaymentsToAcquireProductiveAssets",
        "ShareBasedCompensation",
        "Depreciation",
        "DepreciationDepletionAndAmortization",
        "AmortizationOfIntangibleAssets",
        "PaymentsForRepurchaseOfCommonStock",
        "PaymentsOfDividendsCommonStock",
        "CashAndCashEquivalentsAtCarryingValue",
        "RestrictedCashAndCashEquivalentsAtCarryingValue",
        "ShortTermInvestments",
        "AccountsReceivableNetCurrent",
        "AssetsCurrent",
        "PropertyPlantAndEquipmentNet",
        "Goodwill",
        "IntangibleAssetsNetExcludingGoodwill",
        "Assets",
        "ContractWithCustomerLiabilityCurrent",
        "LiabilitiesCurrent",
        "LongTermDebtNoncurrent",
        "LongTermDebtCurrent",
        "LongTermDebt",
        "Liabilities",
        "StockholdersEquity",
        "MinorityInterest",
        "StockholdersEquityIncludingPortionAttributableToNoncontrollingInterest",
    ]

    summary = {}
    for tag in tags:
        node = us_gaap.get(tag)
        if not node:
            continue
        units = node.get("units", {})
        unit_key = "USD" if "USD" in units else ("USD/shares" if "USD/shares" in units else ("shares" if "shares" in units else next(iter(units), None)))
        if not unit_key:
            continue
        entries = units[unit_key]
        annual = {}
        nine_m = {}
        instant_end = {}
        for e in entries:
            form = e.get("form", "")
            end = e.get("end", "")
            start = e.get("start", "")
            val = e.get("val")
            filed = e.get("filed", "")
            if form == "10-K":
                if not start:
                    # instant
                    yr = end[:4]
                    if end.endswith("-12-31") and yr >= "2021":
                        if yr not in instant_end or filed > instant_end[yr][1]:
                            instant_end[yr] = (val, filed)
                else:
                    # check full year (~360-366 days)
                    if start.endswith("-01-01") and end.endswith("-12-31") and start[:4] == end[:4] and end[:4] >= "2021":
                        yr = end[:4]
                        if yr not in annual or filed > annual[yr][1]:
                            annual[yr] = (val, filed)
            elif form == "10-Q" and end in ("2026-09-30", "2025-09-30"):
                if not start:
                    if end not in instant_end or filed > instant_end[end][1]:
                        instant_end[end] = (val, filed)
                elif start.endswith("-01-01") and start[:4] == end[:4]:
                    key = f"9M_{end[:4]}"
                    if key not in nine_m or filed > nine_m[key][1]:
                        nine_m[key] = (val, filed)

        summary[tag] = {
            "unit": unit_key,
            "annual": {k: v[0] for k, v in sorted(annual.items())},
            "9M": {k: v[0] for k, v in sorted(nine_m.items())},
            "instant": {k: v[0] for k, v in sorted(instant_end.items())},
        }

    # Also check DEI EntityCommonStockSharesOutstanding
    dei_sh = dei.get("EntityCommonStockSharesOutstanding", {}).get("units", {}).get("shares", [])
    summary["DEI_SharesOutstanding"] = dei_sh[-5:] if dei_sh else []

    (OUT_DIR / "xbrl_extracted_summary.json").write_text(json.dumps(summary, indent=2))
    print("\n=== XBRL Key Figures (in $M for USD, M for shares) ===")
    for tag, d in summary.items():
        if tag == "DEI_SharesOutstanding":
            print(f"{tag}: {d}")
            continue
        scale = 1e6 if d["unit"] in ("USD", "shares") else 1.0
        a_str = " | ".join(f"{k}:{v/scale:,.1f}" for k, v in d["annual"].items())
        n_str = " | ".join(f"{k}:{v/scale:,.1f}" for k, v in d["9M"].items())
        i_str = " | ".join(f"{k}:{v/scale:,.1f}" for k, v in d["instant"].items())
        parts = [p for p in (a_str, n_str, i_str) if p]
        if parts:
            print(f"{tag:55s} ({d['unit']:10s}): " + " || ".join(parts))


if __name__ == "__main__":
    download_8k_exhibits()
    extract_xbrl_summary()
