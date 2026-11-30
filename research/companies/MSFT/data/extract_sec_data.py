import json, urllib.request, re, os
from pathlib import Path

headers = {'User-Agent': 'EquityResearchHarness research@example.com'}
base_dir = Path('research/companies/MSFT/data')

# Download primary HTML filings for exact parsing
filings = {
    '10k_fy26.htm': 'https://www.sec.gov/Archives/edgar/data/789019/000119312526323660/msft-20260630.htm',
    '10q_q1fy27.htm': 'https://www.sec.gov/Archives/edgar/data/789019/000119312526436133/msft-20260930.htm',
    'def14a_2026.htm': 'https://www.sec.gov/Archives/edgar/data/789019/000119312526427849/d61756ddef14a.htm',
}

for fname, url in filings.items():
    p = base_dir / fname
    if not p.exists():
        req = urllib.request.Request(url, headers=headers)
        with urllib.request.urlopen(req, timeout=60) as r:
            p.write_bytes(r.read())
        print(f"Downloaded {fname}: {p.stat().st_size:,} bytes")
    else:
        print(f"Exists {fname}: {p.stat().st_size:,} bytes")

# Parse XBRL companyfacts for FY2022 - FY2026 and Q1 FY26 / Q1 FY27
with open(base_dir / 'companyfacts.json') as f:
    facts = json.load(f)

usgaap = facts['facts']['us-gaap']

def get_annual_vals(tag, unit='USD'):
    if tag not in usgaap or unit not in usgaap[tag]['units']:
        return {}
    out = {}
    for item in usgaap[tag]['units'][unit]:
        if item.get('form') == '10-K' and item.get('frame', '').startswith('CY') and len(item.get('frame','')) == 6:
            pass
        # Better: match fiscal year ends (June 30) with ~360-370 day duration or instant at 06-30
        end = item.get('end', '')
        start = item.get('start', '')
        form = item.get('form', '')
        if form not in ('10-K', '10-K/A'):
            continue
        if not end.endswith('-06-30'):
            continue
        fy = int(end[:4])
        if fy < 2021 or fy > 2026:
            continue
        if start:
            # check full year (~365 days)
            from datetime import date
            d1 = date.fromisoformat(start)
            d2 = date.fromisoformat(end)
            if (d2 - d1).days < 350:
                continue
        # keep latest filed value
        filed = item.get('filed', '')
        if fy not in out or filed > out[fy][1]:
            out[fy] = (item['val'], filed)
    return {k: v[0] for k, v in sorted(out.items())}

def get_q1_vals(tag, unit='USD'):
    if tag not in usgaap or unit not in usgaap[tag]['units']:
        return {}
    out = {}
    for item in usgaap[tag]['units'][unit]:
        end = item.get('end', '')
        start = item.get('start', '')
        form = item.get('form', '')
        if form != '10-Q':
            continue
        if not end.endswith('-09-30'):
            continue
        yr = int(end[:4]) # 2025 is Q1 FY26, 2026 is Q1 FY27
        if yr not in (2025, 2026):
            continue
        if start:
            from datetime import date
            d1 = date.fromisoformat(start)
            d2 = date.fromisoformat(end)
            if (d2 - d1).days > 105:
                continue
        filed = item.get('filed', '')
        label = f"Q1FY{str(yr+1)[-2:]}"
        if label not in out or filed > out[label][1]:
            out[label] = (item['val'], filed)
    return {k: v[0] for k, v in sorted(out.items())}

tags_is_cf = [
    'RevenueFromContractWithCustomerExcludingAssessedTax',
    'CostOfGoodsAndServicesSold',
    'GrossProfit',
    'ResearchAndDevelopmentExpense',
    'SellingAndMarketingExpense',
    'GeneralAndAdministrativeExpense',
    'OperatingIncomeLoss',
    'NonoperatingIncomeExpense',
    'IncomeLossFromContinuingOperationsBeforeIncomeTaxesExtraordinaryItemsNoncontrollingInterest',
    'IncomeTaxExpenseBenefit',
    'NetIncomeLoss',
    'EarningsPerShareBasic',
    'EarningsPerShareDiluted',
    'WeightedAverageNumberOfSharesOutstandingBasic',
    'WeightedAverageNumberOfDilutedSharesOutstanding',
    'NetCashProvidedByUsedInOperatingActivities',
    'DepreciationAmortizationAndOther',
    'DepreciationDepletionAndAmortization',
    'ShareBasedCompensation',
    'PaymentsToAcquirePropertyPlantAndEquipment',
    'PaymentsToAcquireBusinessesNetOfCashAcquired',
    'PaymentsForRepurchaseOfCommonStock',
    'PaymentsOfDividendsCommonStock',
    'ProceedsFromIssuanceOfLongTermDebt',
    'RepaymentsOfLongTermDebt',
    'CashCashEquivalentsRestrictedCashAndRestrictedCashEquivalentsPeriodIncreaseDecreaseIncludingExchangeRateEffect',
]

tags_bs = [
    'CashAndCashEquivalentsAtCarryingValue',
    'ShortTermInvestments',
    'CashCashEquivalentsAndShortTermInvestments',
    'AccountsReceivableNetCurrent',
    'InventoryNet',
    'OtherAssetsCurrent',
    'AssetsCurrent',
    'PropertyPlantAndEquipmentNet',
    'OperatingLeaseRightOfUseAsset',
    'EquityMethodInvestments',
    'LongTermInvestments',
    'Goodwill',
    'IntangibleAssetsNetExcludingGoodwill',
    'OtherAssetsNoncurrent',
    'Assets',
    'AccountsPayableCurrent',
    'ShortTermBorrowings',
    'LongTermDebtCurrent',
    'EmployeeRelatedLiabilitiesCurrent',
    'AccruedIncomeTaxesCurrent',
    'ContractWithCustomerLiabilityCurrent',
    'OtherLiabilitiesCurrent',
    'LiabilitiesCurrent',
    'LongTermDebtNoncurrent',
    'AccruedIncomeTaxesNoncurrent',
    'ContractWithCustomerLiabilityNoncurrent',
    'DeferredIncomeTaxLiabilitiesNet',
    'OperatingLeaseLiabilityNoncurrent',
    'OtherLiabilitiesNoncurrent',
    'Liabilities',
    'CommonStocksIncludingAdditionalPaidInCapital',
    'RetainedEarningsAccumulatedDeficit',
    'AccumulatedOtherComprehensiveIncomeLossNetOfTax',
    'StockholdersEquity',
    'LiabilitiesAndStockholdersEquity',
]

print("\n=== INCOME STATEMENT & CASH FLOW (USD Millions / Shares Millions) ===")
for tag in tags_is_cf:
    unit = 'USD/shares' if 'EarningsPerShare' in tag else ('shares' if 'Shares' in tag else 'USD')
    ann = get_annual_vals(tag, unit)
    q1 = get_q1_vals(tag, unit)
    if ann or q1:
        scale = 1 if unit == 'USD/shares' else 1e6
        ann_s = {k: round(v/scale, 2) for k,v in ann.items()}
        q1_s = {k: round(v/scale, 2) for k,v in q1.items()}
        print(f"{tag:75s} | ANN: {ann_s} | Q1: {q1_s}")

print("\n=== BALANCE SHEET (USD Millions) ===")
for tag in tags_bs:
    ann = get_annual_vals(tag, 'USD')
    q1 = get_q1_vals(tag, 'USD')
    if ann or q1:
        ann_s = {k: round(v/1e6, 1) for k,v in ann.items()}
        q1_s = {k: round(v/1e6, 1) for k,v in q1.items()}
        print(f"{tag:55s} | ANN: {ann_s} | Q1: {q1_s}")
