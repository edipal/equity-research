# Deterministic Equity Research Accuracy Audit Report

- **Generated At (UTC):** `2026-11-29T20:52:56Z`
- **Overall Status:** `PASS_WITH_WARNINGS`
- **Mode:** `offline=False`, `verify_sec_live=True`, `use_disk_cache=False`, `cache_used=True`, `pillars=historical,market,consistency`, `tolerance=1.0%`
- **Companies Audited:** **61**

## 1. Universe Scoreboard

| Company Status | Count |
|---|---:|
| `PASS` | 34 |
| `PASS_WITH_WARNINGS` | 27 |
| `FAIL` | 0 |
| `UNVERIFIED` | 0 |
| `ERROR` | 0 |

### Per-Pillar Check Breakdown

| Pillar | PASS | WARN | FAIL | SKIP | Total |
|---|---:|---:|---:|---:|---:|
| `historical` | 3294 | 45 | 0 | 32 | 3371 |
| `market` | 194 | 3 | 0 | 0 | 197 |
| `consistency` | 1084 | 16 | 0 | 8 | 1108 |

## 2. Hard Failures (`FAIL`) Requiring Remediation

_Zero hard failures detected across all audited companies._

## 3. Warnings (`WARN`) for Human Review

Total `WARN` checks: **64**

| Ticker | Pillar | Check ID | Metric | Details |
|---|---|---|---|---|
| `ADYEN.AS` | `historical` | `HIST.NONSEC.IS.REVENUE.FY2022` | revenue (FY2022) | Differs from yfinance (Total Revenue) by 85.11% (downgraded to WARN: adjusted/net-revenue basis with passing IFRS reconciliation row 'Non-Interest Revenue (IFRS)'). |
| `ADYEN.AS` | `historical` | `HIST.NONSEC.IS.REVENUE.FY2023` | revenue (FY2023) | Differs from yfinance (Total Revenue) by 12.74% (downgraded to WARN: adjusted/net-revenue basis with passing IFRS reconciliation row 'Non-Interest Revenue (IFRS)'). |
| `ADYEN.AS` | `historical` | `HIST.NONSEC.IS.REVENUE.FY2024` | revenue (FY2024) | Differs from yfinance (Total Revenue) by 10.31% (downgraded to WARN: adjusted/net-revenue basis with passing IFRS reconciliation row 'Non-Interest Revenue (IFRS)'). |
| `ADYEN.AS` | `historical` | `HIST.NONSEC.IS.REVENUE.FY2025` | revenue (FY2025) | Differs from yfinance (Total Revenue) by 10.68% (downgraded to WARN: adjusted/net-revenue basis with passing IFRS reconciliation row 'Non-Interest Revenue (IFRS)'). |
| `ADYEN.AS` | `historical` | `HIST.NONSEC.IS.OPERATING_INCOME.FY2023` | operating_income (FY2023) | Differs from yfinance (Operating Income) by 3.57% (within 2.5%–10.0% non-SEC vendor taxonomy buffer). |
| `AMZN` | `consistency` | `INV.FCF_MATH` | Free Cash Flow Arithmetic (CFO - CapEx) | FCF ('Memo: Levered Free Cash Flow (CFO - Net CapEx)') differs from CFO - \|CapEx\| in 10/10 column(s): FY2021A (Cash Flow Statement!B24): FCF=-9,069.00 vs CFO-CapEx=-14,726.00; FY2022A (Cash Flow Statement!C24): FCF=-11,569.00 vs CFO-CapEx=-16,893.00; FY2023A (Cash Flow Statement!D24): FCF=36,813.00 vs CFO-CapEx=32,217.00. |
| `AZN` | `historical` | `HIST.LTM.LTM_Q3_26` | LTM/Stub Period (LTM Q3 26) | Stub column 'LTM Q3 26' cannot be verified against XBRL 10-Q (foreign 6-K filer or 8-K-only press release). |
| `BKNG` | `historical` | `HIST.IS.DILUTED_EPS.FY2022A` | diluted_eps (FY2022A) | Model EPS (3.05) matches SEC XBRL (76.35) after verified 25x stock-split adjustment (2026-04-06 (25:1)). |
| `BKNG` | `historical` | `HIST.IS.DILUTED_EPS.FY2023A` | diluted_eps (FY2023A) | Model EPS (4.70) matches SEC XBRL (117.40) after verified 25x stock-split adjustment (2026-04-06 (25:1)). |
| `BKNG` | `historical` | `HIST.IS.DILUTED_EPS.FY2024A` | diluted_eps (FY2024A) | Model EPS (6.91) matches SEC XBRL (172.69) after verified 25x stock-split adjustment (2026-04-06 (25:1)). |
| `BKNG` | `historical` | `HIST.IS.DILUTED_EPS.FY2025A` | diluted_eps (FY2025A) | Model EPS (6.62) matches SEC XBRL (165.57) after verified 25x stock-split adjustment (2026-04-06 (25:1)). |
| `BLK` | `consistency` | `INV.CF_TIEOUT` | Cash Flow Ending Cash Tie-Out to Balance Sheet | CF ending cash ('Ending Cash, Equivalents & Restricted Cash (GAAP)') differs from BS cash ('Cash & Cash Equivalents (incl. CIPs)') in 1/10 column(s): FY2022A (Cash Flow Statement!D32): CF End=7,433.00 vs BS Cash=7,416.00. |
| `COST` | `consistency` | `INV.EV_BRIDGE` | Enterprise Value Bridge | EV bridge MktCap(488,817.5) + Debt(7,575.0) + Pref/NCI(0.0) - Cash(21,301.0) = 475,091.5 vs stated 488,389.5 (delta 2.72%). |
| `GE` | `historical` | `HIST.IS.NET_INCOME.FY2023A` | net_income (FY2023A) | Differs from latest statutory SEC XBRL by 3.12% (downgraded to WARN: matches earlier SEC filing prior to recast/restatement). |
| `GE` | `consistency` | `CONS.FIN_TABLE.RESEARCH_MD` | Financial Table Sync (model vs research_md) | 2/8 FY cells differ >1.5% vs research_md: fcf FY2024 (research_md=6,129.00 vs model=4,898.00, 25.13%); fcf FY2025 (research_md=7,668.00 vs model=7,393.00, 3.72%). |
| `GE` | `consistency` | `INV.SBC_CONSISTENCY` | GAAP / Non-GAAP & SBC Labeling | Deliverable(s) ['valuation_md', 'thesis_md'] reference Non-GAAP/Adjusted metrics without explicit GAAP label. |
| `HLT` | `consistency` | `INV.SBC_CONSISTENCY` | GAAP / Non-GAAP & SBC Labeling | Deliverable(s) ['thesis_md'] reference Non-GAAP/Adjusted metrics without explicit GAAP label. |
| `KYCCF` | `market` | `MKT.PRICE.SECONDARY` | Secondary/ADR Price (KYCCF, 2026-11-27) | Secondary/ADR price (93.04) vs yfinance (95.00): delta 2.06%. |
| `MNST` | `historical` | `HIST.IS.DILUTED_EPS.FY2021A` | diluted_eps (FY2021A) | Model EPS (0.64) matches SEC XBRL (1.29) after verified 2x stock-split adjustment (2026-08-11 (2:1)). |
| `MNST` | `historical` | `HIST.IS.DILUTED_EPS.FY2022A` | diluted_eps (FY2022A) | Model EPS (0.56) matches SEC XBRL (1.12) after verified 2x stock-split adjustment (2026-08-11 (2:1)). |
| `MNST` | `historical` | `HIST.IS.DILUTED_EPS.FY2023A` | diluted_eps (FY2023A) | Model EPS (0.77) matches SEC XBRL (1.54) after verified 2x stock-split adjustment (2026-08-11 (2:1)). |
| `MNST` | `historical` | `HIST.IS.DILUTED_EPS.FY2024A` | diluted_eps (FY2024A) | Model EPS (0.74) matches SEC XBRL (1.49) after verified 2x stock-split adjustment (2026-08-11 (2:1)). |
| `MNST` | `historical` | `HIST.IS.DILUTED_EPS.FY2025A` | diluted_eps (FY2025A) | Model EPS (0.97) matches SEC XBRL (1.94) after verified 2x stock-split adjustment (2026-08-11 (2:1)). |
| `MNST` | `consistency` | `INV.EV_BRIDGE` | Enterprise Value Bridge | EV bridge MktCap(84,307.9) + Debt(4.1) + Pref/NCI(0.0) - Cash(2,765.2) = 81,546.8 vs stated 79,680.7 (delta 2.34%). |
| `MSCI` | `consistency` | `INV.FCF_MATH` | Free Cash Flow Arithmetic (CFO - CapEx) | FCF ('Free Cash Flow (FCF = CFO - PP&E - Cap. Software)') differs from CFO - \|CapEx\| in 9/9 column(s): FY2022A (Cash Flow Statement!C23): FCF=1,022.50 vs CFO-CapEx=1,081.80; FY2023A (Cash Flow Statement!D23): FCF=1,145.10 vs CFO-CapEx=1,213.20; FY2024A (Cash Flow Statement!E23): FCF=1,386.40 vs CFO-CapEx=1,467.80. |
| `NFLX` | `historical` | `HIST.IS.DILUTED_EPS.FY2022A` | diluted_eps (FY2022A) | Model EPS (1.00) matches SEC XBRL (9.95) after verified 10x stock-split adjustment (2025-11-17 (10:1)). |
| `NOW` | `historical` | `HIST.IS.DILUTED_EPS.FY2022A` | diluted_eps (FY2022A) | Model EPS (0.32) matches SEC XBRL (1.60) after verified 5x stock-split adjustment (2025-12-18 (5:1)). |
| `NOW` | `consistency` | `INV.EV_BRIDGE` | Enterprise Value Bridge | EV bridge MktCap(97,440.0) + Debt(7,524.0) + Pref/NCI(0.0) - Cash(6,961.0) = 98,003.0 vs stated 95,953.0 (delta 2.14%). |
| `NSKFF` | `historical` | `HIST.NONSEC.IS.NET_INCOME.FY2024` | net_income (FY2024) | Differs from yfinance (Net Income Continuous Operations) by 2.99% (within 2.5%–5.0% non-SEC continuing-ops cap). |
| `NSKFF` | `historical` | `HIST.NONSEC.IS.DILUTED_EPS.FY2024` | diluted_eps (FY2024) | Differs from yfinance (Derived Continuing Ops Diluted EPS (Net Income From Continuing Operation Net Minority Interest / Diluted Average Shares)) by 3.69% (within 2.5%–10.0% non-SEC vendor taxonomy buffer). |
| `NSKFF` | `historical` | `HIST.NONSEC.CF.CAPEX.FY2025` | capex (FY2025) | Differs from yfinance (Capital Expenditure) by 3.44% (within 2.5%–10.0% non-SEC vendor taxonomy buffer). |
| `NSKFF` | `market` | `MKT.PRICE.SECONDARY` | Secondary/ADR Price (NSKFF, 2026-11-27) | Secondary/ADR price (36.32) vs yfinance (33.44): delta 8.61%. |
| `NSKFF` | `consistency` | `INV.EV_BRIDGE` | Enterprise Value Bridge | EV bridge MktCap(313,404.8) + Debt(3,477.0) + Pref/NCI(1,188.0) - Cash(6,365.0) = 311,704.8 vs stated 306,469.8 (delta 1.71%). |
| `NVDA` | `historical` | `HIST.LTM.LTM_Q3_FY27` | LTM/Stub Period (LTM Q3 FY27) | Stub column 'LTM Q3 FY27' (Q3 FY2027) post-dates newest XBRL 10-Q (10-Q Q2 FY2027 (end=2026-07-26, filed=2026-08-26)); likely sourced from 8-K earnings release. |
| `ORLY` | `historical` | `HIST.IS.DILUTED_EPS.FY2021A` | diluted_eps (FY2021A) | Model EPS (2.07) matches SEC XBRL (31.10) after verified 15x stock-split adjustment (2025-06-10 (15:1)). |
| `ORLY` | `historical` | `HIST.IS.DILUTED_EPS.FY2022A` | diluted_eps (FY2022A) | Model EPS (2.23) matches SEC XBRL (33.44) after verified 15x stock-split adjustment (2025-06-10 (15:1)). |
| `PLD` | `historical` | `HIST.LTM.LTM_Q3_2026` | LTM/Stub Period (LTM Q3 2026) | Stub column 'LTM Q3 2026' (Q3 FY2026) post-dates newest XBRL 10-Q (10-Q Q1 FY2026 (end=2026-03-31, filed=2026-04-30)); likely sourced from 8-K earnings release. |
| `PLD` | `consistency` | `INV.SBC_CONSISTENCY` | GAAP / Non-GAAP & SBC Labeling | Deliverable(s) ['thesis_md'] reference Non-GAAP/Adjusted metrics without explicit GAAP label. |
| `ROST` | `historical` | `HIST.LTM.LTM_Q3_FY26A` | LTM/Stub Period (LTM Q3 FY26A) | Stub column 'LTM Q3 FY26A' (Q3 FY2026) post-dates newest XBRL 10-Q (10-Q Q2 FY2026 (end=2026-08-01, filed=2026-09-01)); likely sourced from 8-K earnings release. |
| `SAF.PA` | `historical` | `HIST.NONSEC.IS.OPERATING_INCOME.FY2025` | operating_income (FY2025) | Differs from yfinance (Operating Income) by 4.25% (within 2.5%–10.0% non-SEC vendor taxonomy buffer). |
| `SAF.PA` | `historical` | `HIST.NONSEC.IS.DILUTED_EPS.FY2023` | diluted_eps (FY2023) | Model (8.07) matches maintainer-pinned audited value (8.07); known vendor bug in yfinance:SAF.PA:Diluted EPS (4.70 vs buggy 4.70, delta 71.70%): Safran FY2024 Consolidated Financial Statements (released 2025-02-14) & FY2025 Consolidated Financial Statements (released 2026-02-13): audited FY2023 IFRS Diluted EPS = EUR 8.07; Yahoo Finance erroneously serves Adjusted Diluted EPS EUR 4.70. |
| `SAP` | `historical` | `HIST.LTM.LTM_Q3_26` | LTM/Stub Period (LTM Q3 26) | Stub column 'LTM Q3 26' cannot be verified against XBRL 10-Q (foreign 6-K filer or 8-K-only press release). |
| `SCHW` | `consistency` | `INV.SBC_CONSISTENCY` | GAAP / Non-GAAP & SBC Labeling | Deliverable(s) ['thesis_md'] reference Non-GAAP/Adjusted metrics without explicit GAAP label. |
| `SPGI` | `historical` | `HIST.IS.REVENUE.FY2023A` | revenue (FY2023A) | Differs from latest statutory SEC XBRL by 11.87% (downgraded to WARN: post-10-K discontinued-operations recast evidenced in SEC XBRL (post-10-K disposal group 21.2% of assets >= 2.0%; post-10-K disc-ops NI 5.5% of net income >= 5.0%; <= 15% cap); row/statement declares continuing-ops basis ('Revenue (Continuing Operations)')). |
| `SPGI` | `historical` | `HIST.IS.REVENUE.FY2024A` | revenue (FY2024A) | Differs from latest statutory SEC XBRL by 11.32% (downgraded to WARN: post-10-K discontinued-operations recast evidenced in SEC XBRL (post-10-K disposal group 21.2% of assets >= 2.0%; post-10-K disc-ops NI 5.5% of net income >= 5.0%; <= 15% cap); row/statement declares continuing-ops basis ('Revenue (Continuing Operations)')). |
| `SPGI` | `historical` | `HIST.IS.REVENUE.FY2025A` | revenue (FY2025A) | Differs from latest statutory SEC XBRL by 11.39% (downgraded to WARN: post-10-K discontinued-operations recast evidenced in SEC XBRL (post-10-K disposal group 21.2% of assets >= 2.0%; post-10-K disc-ops NI 5.5% of net income >= 5.0%; <= 15% cap); row/statement declares continuing-ops basis ('Revenue (Continuing Operations)')). |
| `SPGI` | `historical` | `HIST.IS.OPERATING_INCOME.FY2023A` | operating_income (FY2023A) | Differs from latest statutory SEC XBRL by 7.89% (downgraded to WARN: post-10-K discontinued-operations recast evidenced in SEC XBRL (post-10-K disposal group 21.2% of assets >= 2.0%; post-10-K disc-ops NI 5.5% of net income >= 5.0%; <= 15% cap); row/statement declares continuing-ops basis ('GAAP Operating Profit (EBIT)')). |
| `SPGI` | `historical` | `HIST.IS.OPERATING_INCOME.FY2024A` | operating_income (FY2024A) | Differs from latest statutory SEC XBRL by 6.70% (downgraded to WARN: post-10-K discontinued-operations recast evidenced in SEC XBRL (post-10-K disposal group 21.2% of assets >= 2.0%; post-10-K disc-ops NI 5.5% of net income >= 5.0%; <= 15% cap); row/statement declares continuing-ops basis ('GAAP Operating Profit (EBIT)')). |
| `SPGI` | `historical` | `HIST.IS.OPERATING_INCOME.FY2025A` | operating_income (FY2025A) | Differs from latest statutory SEC XBRL by 5.76% (downgraded to WARN: post-10-K discontinued-operations recast evidenced in SEC XBRL (post-10-K disposal group 21.2% of assets >= 2.0%; post-10-K disc-ops NI 5.5% of net income >= 5.0%; <= 15% cap); row/statement declares continuing-ops basis ('GAAP Operating Profit (EBIT)')). |
| `SPGI` | `historical` | `HIST.IS.INCOME_TAX.FY2023A` | income_tax (FY2023A) | Differs from latest statutory SEC XBRL by 8.10% (downgraded to WARN: post-10-K discontinued-operations recast evidenced in SEC XBRL (post-10-K disposal group 21.2% of assets >= 2.0%; post-10-K disc-ops NI 5.5% of net income >= 5.0%; <= 15% cap); row/statement declares continuing-ops basis ('Provision for Income Taxes')). |
| `SPGI` | `historical` | `HIST.IS.INCOME_TAX.FY2024A` | income_tax (FY2024A) | Differs from latest statutory SEC XBRL by 8.06% (downgraded to WARN: post-10-K discontinued-operations recast evidenced in SEC XBRL (post-10-K disposal group 21.2% of assets >= 2.0%; post-10-K disc-ops NI 5.5% of net income >= 5.0%; <= 15% cap); row/statement declares continuing-ops basis ('Provision for Income Taxes')). |
| `SPGI` | `historical` | `HIST.IS.INCOME_TAX.FY2025A` | income_tax (FY2025A) | Differs from latest statutory SEC XBRL by 4.90% (downgraded to WARN: post-10-K discontinued-operations recast evidenced in SEC XBRL (post-10-K disposal group 21.2% of assets >= 2.0%; post-10-K disc-ops NI 5.5% of net income >= 5.0%; <= 15% cap); row/statement declares continuing-ops basis ('Provision for Income Taxes')). |
| `SPGI` | `historical` | `HIST.IS.DILUTED_EPS.FY2023A` | diluted_eps (FY2023A) | Differs from latest statutory SEC XBRL by 9.66% (downgraded to WARN: post-10-K discontinued-operations recast evidenced in SEC XBRL (post-10-K disposal group 21.2% of assets >= 2.0%; post-10-K disc-ops NI 5.5% of net income >= 5.0%; <= 15% cap); row/statement declares continuing-ops basis ('GAAP Diluted EPS — Continuing Operations ($)')). |
| `SPGI` | `historical` | `HIST.IS.DILUTED_EPS.FY2024A` | diluted_eps (FY2024A) | Differs from latest statutory SEC XBRL by 7.35% (downgraded to WARN: post-10-K discontinued-operations recast evidenced in SEC XBRL (post-10-K disposal group 21.2% of assets >= 2.0%; post-10-K disc-ops NI 5.5% of net income >= 5.0%; <= 15% cap); row/statement declares continuing-ops basis ('GAAP Diluted EPS — Continuing Operations ($)')). |
| `SPGI` | `historical` | `HIST.IS.DILUTED_EPS.FY2025A` | diluted_eps (FY2025A) | Differs from latest statutory SEC XBRL by 6.86% (downgraded to WARN: post-10-K discontinued-operations recast evidenced in SEC XBRL (post-10-K disposal group 21.2% of assets >= 2.0%; post-10-K disc-ops NI 5.5% of net income >= 5.0%; <= 15% cap); row/statement declares continuing-ops basis ('GAAP Diluted EPS — Continuing Operations ($)')). |
| `SPGI` | `historical` | `HIST.LTM.IS.REVENUE.LTM_Q3_26` | revenue (LTM Q3'26 LTM) | LTM flow 'Revenue (Continuing Operations)' (14,546.00) differs from XBRL LTM (16,293.00) by 10.72%. |
| `SPGI` | `consistency` | `INV.FCF_MATH` | Free Cash Flow Arithmetic (CFO - CapEx) | FCF ('Free Cash Flow (Attributable to SPGI = CFO - CapEx - NCI Dist)') differs from CFO - \|CapEx\| in 9/9 column(s): FY2023A (Cash Flow Statement!B37): FCF=3,287.00 vs CFO-CapEx=3,567.00; FY2024A (Cash Flow Statement!C37): FCF=5,278.00 vs CFO-CapEx=5,565.00; FY2025A (Cash Flow Statement!D37): FCF=5,135.00 vs CFO-CapEx=5,456.00. |
| `SPOT` | `historical` | `HIST.LTM.LTM_Q3_26A` | LTM/Stub Period (LTM Q3'26A) | Stub column 'LTM Q3'26A' cannot be verified against XBRL 10-Q (foreign 6-K filer or 8-K-only press release). |
| `SPOT` | `consistency` | `CONS.FIN_TABLE.RESEARCH_MD` | Financial Table Sync (model vs research_md) | Reconciled 12 overlapping FY cells with research_md (max delta 0.59%). |
| `TJX` | `historical` | `HIST.LTM.LTM_Q3_FY27` | LTM/Stub Period (LTM Q3 FY27) | Stub column 'LTM Q3 FY27' (Q3 FY2027) post-dates newest XBRL 10-Q (10-Q Q2 FY2027 (end=2026-08-01, filed=2026-08-28)); likely sourced from 8-K earnings release. |
| `V` | `consistency` | `INV.CF_TIEOUT` | Cash Flow Ending Cash Tie-Out to Balance Sheet | CF ending cash ('Ending Cash, Cash Equivalents & Restricted Cash') differs from BS cash ('Cash and cash equivalents') in 8/8 column(s): FY2022A (Cash Flow Statement!B39): CF End=20,377.00 vs BS Cash=15,689.00; FY2023A (Cash Flow Statement!C39): CF End=21,990.00 vs BS Cash=16,286.00; FY2024A (Cash Flow Statement!D39): CF End=19,763.00 vs BS Cash=11,975.00. |
| `WMT` | `historical` | `HIST.LTM.LTM_Q3_FY27` | LTM/Stub Period (LTM Q3 FY27) | Stub column 'LTM Q3 FY27' (Q3 FY2027) post-dates newest XBRL 10-Q (10-Q Q2 FY2027 (end=2026-07-31, filed=2026-08-28)); likely sourced from 8-K earnings release. |
| `WMT` | `market` | `MKT.52W_RANGE` | 52-Week Range (WMT) | 52W range max deviation 3.20% (low 3.20%, high 0.00%). |
| `WST` | `consistency` | `INV.SBC_CONSISTENCY` | GAAP / Non-GAAP & SBC Labeling | Deliverable(s) ['thesis_md'] reference Non-GAAP/Adjusted metrics without explicit GAAP label. |

## 4. Per-Company Audit Matrix

| Ticker | Status | Currency | Taxonomy | Valuation Date | PASS | WARN | FAIL | SKIP |
|---|---|---|---|---|---:|---:|---:|---:|
| `ABNB` | `PASS` | `USD` | `us-gaap` | `2026-11-27` | 99 | 0 | 0 | 2 |
| `ABT` | `PASS` | `USD` | `us-gaap` | `2026-11-27` | 73 | 0 | 0 | 0 |
| `ADBE` | `PASS` | `USD` | `us-gaap` | `2026-11-27` | 67 | 0 | 0 | 0 |
| `ADYEN.AS` | `PASS_WITH_WARNINGS` | `EUR` | `non-sec` | `2026-11-27` | 47 | 5 | 0 | 0 |
| `AIR.PA` | `PASS` | `EUR` | `non-sec` | `2026-11-27` | 61 | 0 | 0 | 0 |
| `AMZN` | `PASS_WITH_WARNINGS` | `USD` | `us-gaap` | `2026-11-27` | 106 | 1 | 0 | 0 |
| `ASML` | `PASS` | `EUR` | `us-gaap` | `2026-11-27` | 70 | 0 | 0 | 0 |
| `AVGO` | `PASS` | `USD` | `us-gaap` | `2026-11-27` | 67 | 0 | 0 | 0 |
| `AZN` | `PASS_WITH_WARNINGS` | `USD` | `ifrs-full` | `2026-11-27` | 64 | 1 | 0 | 0 |
| `BKNG` | `PASS_WITH_WARNINGS` | `USD` | `us-gaap` | `2026-11-27` | 69 | 4 | 0 | 1 |
| `BLK` | `PASS_WITH_WARNINGS` | `USD` | `us-gaap` | `2026-11-27` | 84 | 1 | 0 | 1 |
| `BRK-A` | `PASS` | `USD` | `us-gaap` | `2026-11-27` | 49 | 0 | 0 | 3 |
| `CME` | `PASS` | `USD` | `us-gaap` | `2026-11-27` | 78 | 0 | 0 | 1 |
| `COST` | `PASS_WITH_WARNINGS` | `USD` | `us-gaap` | `2026-11-27` | 97 | 1 | 0 | 0 |
| `CP` | `PASS` | `CAD` | `us-gaap` | `2026-11-27` | 71 | 0 | 0 | 0 |
| `CTAS` | `PASS` | `USD` | `us-gaap` | `2026-11-27` | 83 | 0 | 0 | 0 |
| `EQIX` | `PASS` | `USD` | `us-gaap` | `2026-11-27` | 78 | 0 | 0 | 1 |
| `EW` | `PASS` | `USD` | `us-gaap` | `2026-11-28` | 77 | 0 | 0 | 0 |
| `FTNT` | `PASS` | `USD` | `us-gaap` | `2026-11-28` | 92 | 0 | 0 | 0 |
| `GE` | `PASS_WITH_WARNINGS` | `USD` | `us-gaap` | `2026-11-27` | 42 | 3 | 0 | 1 |
| `GOOGL` | `PASS` | `USD` | `us-gaap` | `2026-11-27` | 68 | 0 | 0 | 1 |
| `HLT` | `PASS_WITH_WARNINGS` | `USD` | `us-gaap` | `2026-11-27` | 83 | 1 | 0 | 0 |
| `HRMS.PA` | `PASS` | `EUR` | `non-sec` | `2026-11-28` | 59 | 0 | 0 | 0 |
| `ICE` | `PASS` | `USD` | `us-gaap` | `2026-11-27` | 75 | 0 | 0 | 1 |
| `IDXX` | `PASS` | `USD` | `us-gaap` | `2026-11-27` | 88 | 0 | 0 | 0 |
| `INTU` | `PASS` | `USD` | `us-gaap` | `2026-11-28` | 67 | 0 | 0 | 2 |
| `ISRG` | `PASS` | `USD` | `us-gaap` | `2026-11-27` | 97 | 0 | 0 | 0 |
| `KO` | `PASS` | `USD` | `us-gaap` | `2026-11-27` | 74 | 0 | 0 | 0 |
| `KYCCF` | `PASS_WITH_WARNINGS` | `JPY` | `non-sec` | `2026-11-27` | 60 | 1 | 0 | 0 |
| `LLY` | `PASS` | `USD` | `us-gaap` | `2026-11-27` | 80 | 0 | 0 | 2 |
| `MA` | `PASS` | `USD` | `us-gaap` | `2026-11-27` | 85 | 0 | 0 | 0 |
| `MCO` | `PASS` | `USD` | `us-gaap` | `2026-11-27` | 77 | 0 | 0 | 0 |
| `MELI` | `PASS` | `USD` | `us-gaap` | `2026-11-27` | 61 | 0 | 0 | 0 |
| `META` | `PASS` | `USD` | `us-gaap` | `2026-11-27` | 81 | 0 | 0 | 0 |
| `MNST` | `PASS_WITH_WARNINGS` | `USD` | `us-gaap` | `2026-11-27` | 87 | 6 | 0 | 0 |
| `MSCI` | `PASS_WITH_WARNINGS` | `USD` | `us-gaap` | `2026-11-28` | 84 | 1 | 0 | 0 |
| `MSFT` | `PASS` | `USD` | `us-gaap` | `2026-11-27` | 102 | 0 | 0 | 0 |
| `NFLX` | `PASS_WITH_WARNINGS` | `USD` | `us-gaap` | `2026-11-27` | 75 | 1 | 0 | 0 |
| `NOW` | `PASS_WITH_WARNINGS` | `USD` | `us-gaap` | `2026-11-27` | 87 | 2 | 0 | 0 |
| `NSKFF` | `PASS_WITH_WARNINGS` | `NOK` | `non-sec` | `2026-11-27` | 32 | 5 | 0 | 0 |
| `NVDA` | `PASS_WITH_WARNINGS` | `USD` | `us-gaap` | `2026-11-27` | 71 | 1 | 0 | 0 |
| `ORLY` | `PASS_WITH_WARNINGS` | `USD` | `us-gaap` | `2026-11-28` | 107 | 2 | 0 | 0 |
| `PGR` | `PASS` | `USD` | `us-gaap` | `2026-11-27` | 61 | 0 | 0 | 2 |
| `PLD` | `PASS_WITH_WARNINGS` | `USD` | `us-gaap` | `2026-11-27` | 68 | 2 | 0 | 1 |
| `ROST` | `PASS_WITH_WARNINGS` | `USD` | `us-gaap` | `2026-11-27` | 91 | 1 | 0 | 1 |
| `SAF.PA` | `PASS_WITH_WARNINGS` | `EUR` | `non-sec` | `2026-11-28` | 56 | 2 | 0 | 0 |
| `SAP` | `PASS_WITH_WARNINGS` | `EUR` | `ifrs-full` | `2026-11-27` | 56 | 1 | 0 | 0 |
| `SCHW` | `PASS_WITH_WARNINGS` | `USD` | `us-gaap` | `2026-11-27` | 84 | 1 | 0 | 2 |
| `SHOP` | `PASS` | `USD` | `us-gaap` | `2026-11-27` | 78 | 0 | 0 | 0 |
| `SNPS` | `PASS` | `USD` | `us-gaap` | `2026-11-28` | 70 | 0 | 0 | 0 |
| `SPGI` | `PASS_WITH_WARNINGS` | `USD` | `us-gaap` | `2026-11-28` | 39 | 14 | 0 | 0 |
| `SPOT` | `PASS_WITH_WARNINGS` | `EUR` | `ifrs-full` | `2026-11-27` | 75 | 2 | 0 | 0 |
| `SYK` | `PASS` | `USD` | `us-gaap` | `2026-11-27` | 73 | 0 | 0 | 0 |
| `TJX` | `PASS_WITH_WARNINGS` | `USD` | `us-gaap` | `2026-11-27` | 98 | 1 | 0 | 1 |
| `TMO` | `PASS` | `USD` | `us-gaap` | `2026-11-27` | 69 | 0 | 0 | 2 |
| `TSM` | `PASS` | `TWD` | `ifrs-full` | `2026-11-28` | 83 | 0 | 0 | 13 |
| `V` | `PASS_WITH_WARNINGS` | `USD` | `us-gaap` | `2026-11-27` | 88 | 1 | 0 | 1 |
| `VEEV` | `PASS` | `USD` | `us-gaap` | `2026-11-27` | 88 | 0 | 0 | 1 |
| `VRTX` | `PASS` | `USD` | `us-gaap` | `2026-11-27` | 73 | 0 | 0 | 0 |
| `WMT` | `PASS_WITH_WARNINGS` | `USD` | `us-gaap` | `2026-11-27` | 70 | 2 | 0 | 0 |
| `WST` | `PASS_WITH_WARNINGS` | `USD` | `us-gaap` | `2026-11-27` | 78 | 1 | 0 | 0 |
