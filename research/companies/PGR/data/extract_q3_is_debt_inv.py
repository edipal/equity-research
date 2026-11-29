import json
from bs4 import BeautifulSoup

OUT = 'research/companies/PGR/data/filings'
q3t = open(f'{OUT}/q3_2026_10q_tables.txt').read()
print("=== Q3 2026 10-Q TABLE 12 (IS) ===")
print(q3t.split('--- TABLE 12 ---')[1].split('--- TABLE 13 ---')[0])

q3soup = BeautifulSoup(open(f'{OUT}/q3_2026_10q.htm', errors='replace').read(), 'html.parser')
print("\n=== Q3 2026 10-Q DEBT & INVESTMENT & DILUTED SHARES TABLES ===")
for idx, t in enumerate(q3soup.find_all('table')):
    txt = ' '.join(t.get_text(' ').split())
    low = txt.lower()
    if ('5.15%' in txt or '4.60%' in txt) and 'senior notes' in low:
        rows = [' | '.join([c for c in [' '.join(td.get_text(' ').split()) for td in tr.find_all(['td','th'])] if c not in ('','$','%')]) for tr in t.find_all('tr')]
        print(f"\n--- DEBT TABLE {idx} ---")
        print('\n'.join([r for r in rows if r]))
    elif 'u.s. government obligations' in low and 'residential mortgage' in low and 'corporate' in low and len(txt) < 4000:
        rows = [' | '.join([c for c in [' '.join(td.get_text(' ').split()) for td in tr.find_all(['td','th'])] if c not in ('','$','%')]) for tr in t.find_all('tr')]
        print(f"\n--- INV COMP TABLE {idx} ---")
        print('\n'.join([r for r in rows if r])[:2000])

# Also check FY2022 BS items from companyfacts.json
cf = json.load(open('research/companies/PGR/data/companyfacts.json'))['facts']['us-gaap']
print("\n=== FY2022 BALANCE SHEET CHECK FROM XBRL ===")
bs_tags = [
    'AvailableForSaleSecuritiesDebtSecurities', 'ShortTermInvestments', 'EquitySecuritiesFvNi', 'Investments',
    'CashCashEquivalentsRestrictedCashAndRestrictedCashEquivalents', 'AccruedInvestmentIncomeReceivable',
    'PremiumsReceivableAtCarryingValue', 'ReinsuranceRecoverablesOnPaidAndUnpaidLosses', 'PrepaidReinsurancePremiums',
    'DeferredPolicyAcquisitionCosts', 'PropertyPlantAndEquipmentNet', 'DeferredIncomeTaxAssetsNet', 'OtherAssets', 'Assets',
    'UnearnedPremiums', 'LiabilityForClaimsAndClaimsAdjustmentExpense', 'DividendsPayableCurrent',
    'AccountsPayableAndOtherAccruedLiabilities', 'DebtAndCapitalLeaseObligations', 'LongTermDebt', 'Liabilities',
    'PreferredStockValue', 'CommonStockValue', 'AdditionalPaidInCapitalCommonStock', 'RetainedEarningsAccumulatedDeficit',
    'AccumulatedOtherComprehensiveIncomeLossNetOfTax', 'StockholdersEquity'
]
for tag in bs_tags:
    if tag in cf:
        vals = cf[tag]['units']['USD']
        for dt in ('2022-12-31', '2023-12-31'):
            matches = [v for v in vals if v.get('end') == dt and not v.get('start') and v.get('form') == '10-K']
            if matches:
                matches.sort(key=lambda x: x.get('filed',''))
                if dt == '2022-12-31':
                    print(f"  {tag:55s}: {matches[-1]['val']/1e6:>10.1f}")
