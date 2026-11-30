import urllib.request, json, re, os
from bs4 import BeautifulSoup

HEADERS = {'User-Agent': 'EquityResearchHarness research@example.com'}
OUT = 'research/companies/PGR/data'

def fetch(url, outpath=None):
    req = urllib.request.Request(url, headers=HEADERS)
    with urllib.request.urlopen(req, timeout=30) as r:
        data = r.read()
    if outpath:
        with open(outpath, 'wb') as f:
            f.write(data)
    return data

# 1. Companyfacts
print("Fetching companyfacts...")
cf_bytes = fetch('https://data.sec.gov/api/xbrl/companyfacts/CIK0000080661.json', f'{OUT}/companyfacts.json')
cf = json.loads(cf_bytes)
us_gaap = cf['facts']['us-gaap']
print(f"Total us-gaap tags: {len(us_gaap)}")

# Helper to dump key annual & 9M tags
key_tags = [
    'PremiumsEarnedNet', 'NetInvestmentIncome', 'InvestmentIncomeNet',
    'GainLossOnInvestments', 'MarketableSecuritiesGainLoss', 'DebtAndEquitySecuritiesGainLoss',
    'Revenues', 'PolicyholderBenefitsAndClaimsIncurredNet',
    'DeferredPolicyAcquisitionCostAmortizationExpense', 'OtherUnderwritingExpense',
    'OperatingExpenses', 'InterestExpense', 'IncomeLossFromContinuingOperationsBeforeIncomeTaxesExtraordinaryItemsNoncontrollingInterest',
    'IncomeTaxExpenseBenefit', 'NetIncomeLoss', 'NetIncomeLossAvailableToCommonStockholdersBasic',
    'EarningsPerShareBasic', 'EarningsPerShareDiluted',
    'WeightedAverageNumberOfSharesOutstandingBasic', 'WeightedAverageNumberOfDilutedSharesOutstanding',
    'CommonStockSharesOutstanding',
    'AvailableForSaleSecuritiesDebtSecurities', 'EquitySecuritiesFvNi', 'ShortTermInvestments',
    'CashAndCashEquivalentsAtCarryingValue', 'Investments', 'PremiumsReceivableAtCarryingValue',
    'ReinsuranceRecoverablesOnPaidAndUnpaidLosses', 'DeferredPolicyAcquisitionCosts',
    'Assets', 'LiabilityForClaimsAndClaimsAdjustmentExpense', 'UnearnedPremiums',
    'LongTermDebt', 'DebtAndCapitalLeaseObligations', 'Liabilities', 'StockholdersEquity',
    'CommonStockDividendsPerShareDeclared', 'PaymentsOfDividendsCommonStock', 'PaymentsForRepurchaseOfCommonStock',
    'NetCashProvidedByUsedInOperatingActivities', 'NetCashProvidedByUsedInInvestingActivities',
    'NetCashProvidedByUsedInFinancingActivities', 'PaymentsToAcquirePropertyPlantAndEquipment',
    'DepreciationDepletionAndAmortization', 'ShareBasedCompensation',
]
found = {}
for tag in key_tags:
    if tag in us_gaap:
        units = us_gaap[tag]['units']
        unit_key = list(units.keys())[0]
        vals = units[unit_key]
        # Filter 10-K FY2021-2025 and 10-Q Q3 2025/2026
        annual = []
        q3_9m = []
        inst = []
        for v in vals:
            form = v.get('form', '')
            end = v.get('end', '')
            start = v.get('start', '')
            fp = v.get('fp', '')
            if form == '10-K' and end >= '2021-12-31' and (not start or (start.endswith('-01-01') and end.endswith('-12-31'))):
                annual.append((end, v['val'], v.get('filed','')))
            elif form == '10-Q' and end in ('2025-09-30', '2026-09-30'):
                if not start:
                    inst.append((end, v['val'], v.get('filed','')))
                elif start.endswith('-01-01'):
                    q3_9m.append((f"{start}..{end}", v['val'], v.get('filed','')))
        # dedupe by period keeping latest filed
        def dedupe(lst):
            d = {}
            for p, val, filed in lst:
                if p not in d or filed > d[p][1]:
                    d[p] = (val, filed)
            return {k: d[k][0] for k in sorted(d.keys())}
        found[tag] = {'unit': unit_key, 'annual': dedupe(annual), '9m': dedupe(q3_9m), 'q3_inst': dedupe(inst)}

with open(f'{OUT}/xbrl_summary.json', 'w') as f:
    json.dump(found, f, indent=2)

for k, v in found.items():
    if v['annual'] or v['9m'] or v['q3_inst']:
        print(f"\n{k} ({v['unit']}):")
        if v['annual']: print("  FY:", v['annual'])
        if v['9m']: print("  9M:", v['9m'])
        if v['q3_inst']: print("  Inst:", v['q3_inst'])
