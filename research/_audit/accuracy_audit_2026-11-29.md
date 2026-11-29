# Deterministic Equity Research Accuracy Audit Report

- **Generated At (UTC):** `2026-11-29T13:07:20Z`
- **Overall Status:** `FAIL`
- **Mode:** `offline=False`, `use_disk_cache=False`, `cache_used=True`, `pillars=historical,market,consistency`, `tolerance=1.0%`
- **Companies Audited:** **61**

## 1. Universe Scoreboard

| Company Status | Count |
|---|---:|
| `PASS` | 25 |
| `PASS_WITH_WARNINGS` | 22 |
| `FAIL` | 14 |
| `UNVERIFIED` | 0 |
| `ERROR` | 0 |

### Per-Pillar Check Breakdown

| Pillar | PASS | WARN | FAIL | SKIP | Total |
|---|---:|---:|---:|---:|---:|
| `historical` | 3175 | 48 | 24 | 44 | 3291 |
| `market` | 190 | 3 | 4 | 0 | 197 |
| `consistency` | 1079 | 17 | 4 | 8 | 1108 |

## 2. Hard Failures (`FAIL`) Requiring Remediation

Total `FAIL` checks: **32**

| Ticker | Pillar | Check ID | Metric | Details |
|---|---|---|---|---|
| `ASML` | `market` | `MKT.52W_RANGE` | 52-Week Range (ASML.AS) | 52W range max deviation 39.98% (low 39.98%, high 16.64%). |
| `CME` | `historical` | `HIST.IS.DILUTED_EPS.FY2022A` | diluted_eps (FY2022A) | Model 'GAAP Diluted EPS ($/share)' (7.49) differs from SEC XBRL (7.40) by 1.24% (> 1.0%). |
| `CME` | `historical` | `HIST.IS.DILUTED_EPS.FY2023A` | diluted_eps (FY2023A) | Model 'GAAP Diluted EPS ($/share)' (8.97) differs from SEC XBRL (8.86) by 1.29% (> 1.0%). |
| `CME` | `historical` | `HIST.IS.DILUTED_EPS.FY2024A` | diluted_eps (FY2024A) | Model 'GAAP Diluted EPS ($/share)' (9.80) differs from SEC XBRL (9.67) by 1.30% (> 1.0%). |
| `CME` | `historical` | `HIST.IS.DILUTED_EPS.FY2025A` | diluted_eps (FY2025A) | Model 'GAAP Diluted EPS ($/share)' (11.30) differs from SEC XBRL (11.16) by 1.27% (> 1.0%). |
| `CP` | `historical` | `HIST.CF.CAPEX.FY2023A` | capex (FY2023A) | Model 'Capital Expenditures (Properties & Meridian Speedway)' (-2,499.00) differs from SEC XBRL (2,468.00) by 1.26% (> 1.0%). |
| `CP` | `historical` | `HIST.CF.CAPEX.FY2024A` | capex (FY2024A) | Model 'Capital Expenditures (Properties & Meridian Speedway)' (-2,863.00) differs from SEC XBRL (2,825.00) by 1.35% (> 1.0%). |
| `CP` | `historical` | `HIST.CF.CAPEX.FY2025A` | capex (FY2025A) | Model 'Capital Expenditures (Properties & Meridian Speedway)' (-3,140.00) differs from SEC XBRL (3,102.00) by 1.23% (> 1.0%). |
| `CP` | `historical` | `HIST.CF.SBC.FY2023A` | sbc (FY2023A) | Model 'Stock-Based Compensation (Equity-Settled Options)' (12.00) differs from SEC XBRL (122.00) by 90.16% (> 1.0%). |
| `CP` | `historical` | `HIST.CF.SBC.FY2024A` | sbc (FY2024A) | Model 'Stock-Based Compensation (Equity-Settled Options)' (12.00) differs from SEC XBRL (108.00) by 88.89% (> 1.0%). |
| `CP` | `historical` | `HIST.CF.SBC.FY2025A` | sbc (FY2025A) | Model 'Stock-Based Compensation (Equity-Settled Options)' (14.00) differs from SEC XBRL (59.00) by 76.27% (> 1.0%). |
| `HLT` | `historical` | `HIST.CF.CFO.FY2023A` | cfo (FY2023A) | Model 'NET CASH PROVIDED BY OPERATING ACTIVITIES (CFO)' (1,846.00) differs from SEC XBRL (1,946.00) by 5.14% (> 1.0%). |
| `ICE` | `market` | `MKT.52W_RANGE` | 52-Week Range (ICE) | 52W range max deviation 16.45% (low 16.45%, high 4.39%). |
| `LLY` | `consistency` | `CONS.FIN_TABLE.VALUATION_MD` | Financial Table Sync (model vs valuation_md) | 1/4 FY cells differ >1.5% vs valuation_md: revenue FY2029 (valuation_md=141,111.00 vs model=138,821.24, 1.65%). |
| `MELI` | `historical` | `HIST.CF.CAPEX.FY2025A` | capex (FY2025A) | Model 'Capital Expenditures (PP&E & Intangibles)' (-1,327.00) differs from SEC XBRL (1,343.00) by 1.19% (> 1.0%). |
| `META` | `market` | `MKT.52W_RANGE` | 52-Week Range (META) | 52W range max deviation 7.78% (low 7.78%, high 2.11%). |
| `NSKFF` | `consistency` | `INV.CF_TIEOUT` | Cash Flow Ending Cash Tie-Out to Balance Sheet | CF ending cash ('Ending Cash and Cash Equivalents (Ties to Balance Sheet)') differs from BS cash ('Cash and Cash Equivalents') in 1/4 column(s): FY2025A (Cash Flow Statement!C27): CF End=21,049.00 vs BS Cash=20,189.00. |
| `PLD` | `historical` | `HIST.IS.OPERATING_INCOME.FY2022A` | operating_income (FY2022A) | Model 'Operating Income before Gains on Real Estate Transactions' (2,280.40) differs from SEC XBRL (3,467.54) by 34.24% (> 1.0%). |
| `PLD` | `historical` | `HIST.IS.OPERATING_INCOME.FY2023A` | operating_income (FY2023A) | Model 'Operating Income before Gains on Real Estate Transactions' (3,084.40) differs from SEC XBRL (3,707.79) by 16.81% (> 1.0%). |
| `PLD` | `historical` | `HIST.IS.OPERATING_INCOME.FY2024A` | operating_income (FY2024A) | Model 'Operating Income before Gains on Real Estate Transactions' (3,098.00) differs from SEC XBRL (4,415.92) by 29.84% (> 1.0%). |
| `PLD` | `historical` | `HIST.IS.OPERATING_INCOME.FY2025A` | operating_income (FY2025A) | Model 'Operating Income before Gains on Real Estate Transactions' (3,414.50) differs from SEC XBRL (4,357.86) by 21.65% (> 1.0%). |
| `PLD` | `consistency` | `CONS.FIN_TABLE.VALUATION_MD` | Financial Table Sync (model vs valuation_md) | 4/8 FY cells differ >1.5% vs valuation_md: operating_income FY2026 (valuation_md=4,321.70 vs model=4,741.74, 8.86%); operating_income FY2027 (valuation_md=4,890.90 vs model=5,190.85, 5.78%); operating_income FY2028 (valuation_md=5,383.00 vs model=5,683.04, 5.28%). |
| `SAF.PA` | `historical` | `HIST.NONSEC.IS.DILUTED_EPS.FY2023` | diluted_eps (FY2023) | Differs from yfinance (Diluted EPS) by 75.32% (> 10.0% non-SEC hard failure gate). |
| `SAF.PA` | `consistency` | `CONS.FIN_TABLE.DOCX` | Financial Table Sync (model vs docx) | 1/30 FY cells differ >1.5% vs docx: diluted_eps FY2023 (docx=7.99 vs model=8.24, 3.03%). |
| `SCHW` | `historical` | `HIST.CF.CFO.FY2021A` | cfo (FY2021A) | Model 'Net Cash Provided by Operating Activities (CFO)' (158.00) differs from SEC XBRL (2,118.00) by 92.54% (> 1.0%). |
| `SCHW` | `historical` | `HIST.CF.CFO.FY2022A` | cfo (FY2022A) | Model 'Net Cash Provided by Operating Activities (CFO)' (1,917.00) differs from SEC XBRL (2,057.00) by 6.81% (> 1.0%). |
| `SCHW` | `historical` | `HIST.CF.CFO.FY2023A` | cfo (FY2023A) | Model 'Net Cash Provided by Operating Activities (CFO)' (20,579.00) differs from SEC XBRL (19,587.00) by 5.06% (> 1.0%). |
| `SCHW` | `historical` | `HIST.CF.CFO.FY2024A` | cfo (FY2024A) | Model 'Net Cash Provided by Operating Activities (CFO)' (86.00) differs from SEC XBRL (2,670.00) by 96.78% (> 1.0%). |
| `SCHW` | `historical` | `HIST.CF.CFO.FY2025A` | cfo (FY2025A) | Model 'Net Cash Provided by Operating Activities (CFO)' (8,875.00) differs from SEC XBRL (9,311.00) by 4.68% (> 1.0%). |
| `SCHW` | `market` | `MKT.52W_RANGE` | 52-Week Range (SCHW) | 52W range max deviation 21.53% (low 21.53%, high 1.69%). |
| `SPOT` | `historical` | `HIST.IS.DILUTED_EPS.FY2022A` | diluted_eps (FY2022A) | Model 'Diluted Earnings Per Share (€)' (-2.20) differs from SEC XBRL (-2.93) by 25.07% (> 1.0%). |
| `WMT` | `historical` | `HIST.CF.SBC.FY2025A` | sbc (FY2025A) | Model 'Stock-Based Compensation' (2,800.00) differs from SEC XBRL (2,769.00) by 1.12% (> 1.0%). |

## 3. Warnings (`WARN`) for Human Review

Total `WARN` checks: **68**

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
| `BLK` | `historical` | `HIST.LTM.LTM_Q3_26` | LTM/Stub Period (LTM Q3 26) | Stub column 'LTM Q3 26' (Q3 FY2026) post-dates newest XBRL 10-Q (10-Q Q2 FY2024 (end=2024-06-30, filed=2024-08-06)); likely sourced from 8-K earnings release. |
| `BLK` | `consistency` | `INV.CF_TIEOUT` | Cash Flow Ending Cash Tie-Out to Balance Sheet | CF ending cash ('Ending Cash, Equivalents & Restricted Cash (GAAP)') differs from BS cash ('Cash & Cash Equivalents (incl. CIPs)') in 1/10 column(s): FY2022A (Cash Flow Statement!D32): CF End=7,433.00 vs BS Cash=7,416.00. |
| `COST` | `consistency` | `INV.EV_BRIDGE` | Enterprise Value Bridge | EV bridge MktCap(488,817.5) + Debt(7,575.0) + Pref/NCI(0.0) - Cash(21,301.0) = 475,091.5 vs stated 488,389.5 (delta 2.72%). |
| `EW` | `historical` | `HIST.LTM.IS.NET_INCOME.LTM_Q3_26A` | net_income (LTM Q3 26A LTM) | LTM flow 'Net Income from Continuing Operations (GAAP)' (987.70) differs from XBRL LTM (1,021.30) by 3.29%. |
| `GE` | `historical` | `HIST.IS.NET_INCOME.FY2023A` | net_income (FY2023A) | Differs from latest statutory SEC XBRL by 3.12% (downgraded to WARN: matches earlier SEC filing prior to recast/restatement; issuer reported discontinued operations in period; row/statement declares continuing-ops basis ('GAAP Continuing Net Income Attributable to Common')). |
| `GE` | `consistency` | `CONS.FIN_TABLE.RESEARCH_MD` | Financial Table Sync (model vs research_md) | 2/8 FY cells differ >1.5% vs research_md: fcf FY2024 (research_md=6,129.00 vs model=4,898.00, 25.13%); fcf FY2025 (research_md=7,668.00 vs model=7,393.00, 3.72%). |
| `GE` | `consistency` | `INV.SBC_CONSISTENCY` | GAAP / Non-GAAP & SBC Labeling | Deliverable(s) ['valuation_md', 'thesis_md'] reference Non-GAAP/Adjusted metrics without explicit GAAP label. |
| `HLT` | `consistency` | `INV.CF_TIEOUT` | Cash Flow Ending Cash Tie-Out to Balance Sheet | CF ending cash ('CASH & RESTRICTED CASH, END OF PERIOD') differs from BS cash ('Cash and Cash Equivalents (Unrestricted)') in 1/9 column(s): FY2023A (Cash Flow Statement!C34): CF End=775.00 vs BS Cash=800.00. |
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
| `NSKFF` | `historical` | `HIST.NONSEC.IS.NET_INCOME.FY2024` | net_income (FY2024) | Differs from yfinance (Net Income Continuous Operations) by 2.99% (within 2.5%–10.0% non-SEC vendor taxonomy buffer). |
| `NSKFF` | `historical` | `HIST.NONSEC.IS.DILUTED_EPS.FY2024` | diluted_eps (FY2024) | Differs from yfinance (Diluted EPS) by 46.85% (downgraded to WARN: continuing-ops basis confirmed by yfinance discontinued operations). |
| `NSKFF` | `historical` | `HIST.NONSEC.IS.DILUTED_EPS.FY2025` | diluted_eps (FY2025) | Differs from yfinance (Diluted EPS) by 47.52% (downgraded to WARN: continuing-ops basis confirmed by yfinance discontinued operations). |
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
| `SAP` | `historical` | `HIST.LTM.LTM_Q3_26` | LTM/Stub Period (LTM Q3 26) | Stub column 'LTM Q3 26' cannot be verified against XBRL 10-Q (foreign 6-K filer or 8-K-only press release). |
| `SCHW` | `consistency` | `INV.SBC_CONSISTENCY` | GAAP / Non-GAAP & SBC Labeling | Deliverable(s) ['thesis_md'] reference Non-GAAP/Adjusted metrics without explicit GAAP label. |
| `SNPS` | `historical` | `HIST.IS.NET_INCOME.FY2024A` | net_income (FY2024A) | Differs from latest statutory SEC XBRL by 1.91% (downgraded to WARN: issuer reported discontinued operations in period; row/statement declares continuing-ops basis ('Net Income from Continuing Operations')). |
| `SPGI` | `historical` | `HIST.IS.REVENUE.FY2023A` | revenue (FY2023A) | Differs from latest statutory SEC XBRL by 11.87% (downgraded to WARN: issuer reported discontinued operations in SEC XBRL filings (>= FY2023); row/statement declares continuing-ops basis ('Revenue (Continuing Operations)')). |
| `SPGI` | `historical` | `HIST.IS.REVENUE.FY2024A` | revenue (FY2024A) | Differs from latest statutory SEC XBRL by 11.32% (downgraded to WARN: issuer reported discontinued operations in SEC XBRL filings (>= FY2024); row/statement declares continuing-ops basis ('Revenue (Continuing Operations)')). |
| `SPGI` | `historical` | `HIST.IS.REVENUE.FY2025A` | revenue (FY2025A) | Differs from latest statutory SEC XBRL by 11.39% (downgraded to WARN: issuer reported discontinued operations in SEC XBRL filings (>= FY2025); row/statement declares continuing-ops basis ('Revenue (Continuing Operations)')). |
| `SPGI` | `historical` | `HIST.IS.OPERATING_INCOME.FY2023A` | operating_income (FY2023A) | Differs from latest statutory SEC XBRL by 7.89% (downgraded to WARN: issuer reported discontinued operations in SEC XBRL filings (>= FY2023); row/statement declares continuing-ops basis ('GAAP Operating Profit (EBIT)')). |
| `SPGI` | `historical` | `HIST.IS.OPERATING_INCOME.FY2024A` | operating_income (FY2024A) | Differs from latest statutory SEC XBRL by 6.70% (downgraded to WARN: issuer reported discontinued operations in SEC XBRL filings (>= FY2024); row/statement declares continuing-ops basis ('GAAP Operating Profit (EBIT)')). |
| `SPGI` | `historical` | `HIST.IS.OPERATING_INCOME.FY2025A` | operating_income (FY2025A) | Differs from latest statutory SEC XBRL by 5.76% (downgraded to WARN: issuer reported discontinued operations in SEC XBRL filings (>= FY2025); row/statement declares continuing-ops basis ('GAAP Operating Profit (EBIT)')). |
| `SPGI` | `historical` | `HIST.IS.INCOME_TAX.FY2023A` | income_tax (FY2023A) | Differs from latest statutory SEC XBRL by 8.10% (downgraded to WARN: issuer reported discontinued operations in SEC XBRL filings (>= FY2023); row/statement declares continuing-ops basis ('Provision for Income Taxes')). |
| `SPGI` | `historical` | `HIST.IS.INCOME_TAX.FY2024A` | income_tax (FY2024A) | Differs from latest statutory SEC XBRL by 8.06% (downgraded to WARN: issuer reported discontinued operations in SEC XBRL filings (>= FY2024); row/statement declares continuing-ops basis ('Provision for Income Taxes')). |
| `SPGI` | `historical` | `HIST.IS.INCOME_TAX.FY2025A` | income_tax (FY2025A) | Differs from latest statutory SEC XBRL by 4.90% (downgraded to WARN: issuer reported discontinued operations in SEC XBRL filings (>= FY2025); row/statement declares continuing-ops basis ('Provision for Income Taxes')). |
| `SPGI` | `historical` | `HIST.IS.DILUTED_EPS.FY2023A` | diluted_eps (FY2023A) | Differs from latest statutory SEC XBRL by 9.66% (downgraded to WARN: issuer reported discontinued operations in SEC XBRL filings (>= FY2023); row/statement declares continuing-ops basis ('GAAP Diluted EPS — Continuing Operations ($)')). |
| `SPGI` | `historical` | `HIST.IS.DILUTED_EPS.FY2024A` | diluted_eps (FY2024A) | Differs from latest statutory SEC XBRL by 7.35% (downgraded to WARN: issuer reported discontinued operations in SEC XBRL filings (>= FY2024); row/statement declares continuing-ops basis ('GAAP Diluted EPS — Continuing Operations ($)')). |
| `SPGI` | `historical` | `HIST.IS.DILUTED_EPS.FY2025A` | diluted_eps (FY2025A) | Differs from latest statutory SEC XBRL by 6.86% (downgraded to WARN: issuer reported discontinued operations in SEC XBRL filings (>= FY2025); row/statement declares continuing-ops basis ('GAAP Diluted EPS — Continuing Operations ($)')). |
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
| `ABNB` | `PASS` | `USD` | `us-gaap` | `2026-11-27` | 98 | 0 | 0 | 2 |
| `ABT` | `PASS` | `USD` | `us-gaap` | `2026-11-27` | 72 | 0 | 0 | 0 |
| `ADBE` | `PASS` | `USD` | `us-gaap` | `2026-11-27` | 66 | 0 | 0 | 0 |
| `ADYEN.AS` | `PASS_WITH_WARNINGS` | `EUR` | `non-sec` | `2026-11-27` | 47 | 5 | 0 | 0 |
| `AIR.PA` | `PASS` | `EUR` | `non-sec` | `2026-11-27` | 61 | 0 | 0 | 0 |
| `AMZN` | `PASS_WITH_WARNINGS` | `USD` | `us-gaap` | `2026-11-27` | 105 | 1 | 0 | 0 |
| `ASML` | `FAIL` | `EUR` | `us-gaap` | `2026-11-27` | 68 | 0 | 1 | 0 |
| `AVGO` | `PASS` | `USD` | `us-gaap` | `2026-11-27` | 66 | 0 | 0 | 0 |
| `AZN` | `PASS_WITH_WARNINGS` | `USD` | `ifrs-full` | `2026-11-27` | 63 | 1 | 0 | 0 |
| `BKNG` | `PASS_WITH_WARNINGS` | `USD` | `us-gaap` | `2026-11-27` | 68 | 4 | 0 | 1 |
| `BLK` | `PASS_WITH_WARNINGS` | `USD` | `us-gaap` | `2026-11-27` | 55 | 2 | 0 | 13 |
| `BRK-A` | `PASS` | `USD` | `us-gaap` | `2026-11-27` | 48 | 0 | 0 | 3 |
| `CME` | `FAIL` | `USD` | `us-gaap` | `2026-11-27` | 73 | 0 | 4 | 1 |
| `COST` | `PASS_WITH_WARNINGS` | `USD` | `us-gaap` | `2026-11-27` | 96 | 1 | 0 | 0 |
| `CP` | `FAIL` | `CAD` | `us-gaap` | `2026-11-27` | 64 | 0 | 6 | 0 |
| `CTAS` | `PASS` | `USD` | `us-gaap` | `2026-11-27` | 82 | 0 | 0 | 0 |
| `EQIX` | `PASS` | `USD` | `us-gaap` | `2026-11-27` | 77 | 0 | 0 | 1 |
| `EW` | `PASS_WITH_WARNINGS` | `USD` | `us-gaap` | `2026-11-28` | 75 | 1 | 0 | 0 |
| `FTNT` | `PASS` | `USD` | `us-gaap` | `2026-11-28` | 91 | 0 | 0 | 0 |
| `GE` | `PASS_WITH_WARNINGS` | `USD` | `us-gaap` | `2026-11-27` | 41 | 3 | 0 | 1 |
| `GOOGL` | `PASS` | `USD` | `us-gaap` | `2026-11-27` | 67 | 0 | 0 | 1 |
| `HLT` | `FAIL` | `USD` | `us-gaap` | `2026-11-27` | 80 | 2 | 1 | 0 |
| `HRMS.PA` | `PASS` | `EUR` | `non-sec` | `2026-11-28` | 59 | 0 | 0 | 0 |
| `ICE` | `FAIL` | `USD` | `us-gaap` | `2026-11-27` | 73 | 0 | 1 | 1 |
| `IDXX` | `PASS` | `USD` | `us-gaap` | `2026-11-27` | 87 | 0 | 0 | 0 |
| `INTU` | `PASS` | `USD` | `us-gaap` | `2026-11-28` | 66 | 0 | 0 | 2 |
| `ISRG` | `PASS` | `USD` | `us-gaap` | `2026-11-27` | 96 | 0 | 0 | 0 |
| `KO` | `PASS` | `USD` | `us-gaap` | `2026-11-27` | 73 | 0 | 0 | 0 |
| `KYCCF` | `PASS_WITH_WARNINGS` | `JPY` | `non-sec` | `2026-11-27` | 60 | 1 | 0 | 0 |
| `LLY` | `FAIL` | `USD` | `us-gaap` | `2026-11-27` | 78 | 0 | 1 | 2 |
| `MA` | `PASS` | `USD` | `us-gaap` | `2026-11-27` | 84 | 0 | 0 | 0 |
| `MCO` | `PASS` | `USD` | `us-gaap` | `2026-11-27` | 76 | 0 | 0 | 0 |
| `MELI` | `FAIL` | `USD` | `us-gaap` | `2026-11-27` | 59 | 0 | 1 | 0 |
| `META` | `FAIL` | `USD` | `us-gaap` | `2026-11-27` | 79 | 0 | 1 | 0 |
| `MNST` | `PASS_WITH_WARNINGS` | `USD` | `us-gaap` | `2026-11-27` | 86 | 6 | 0 | 0 |
| `MSCI` | `PASS_WITH_WARNINGS` | `USD` | `us-gaap` | `2026-11-28` | 83 | 1 | 0 | 0 |
| `MSFT` | `PASS` | `USD` | `us-gaap` | `2026-11-27` | 101 | 0 | 0 | 0 |
| `NFLX` | `PASS_WITH_WARNINGS` | `USD` | `us-gaap` | `2026-11-27` | 74 | 1 | 0 | 0 |
| `NOW` | `PASS_WITH_WARNINGS` | `USD` | `us-gaap` | `2026-11-27` | 86 | 2 | 0 | 0 |
| `NSKFF` | `FAIL` | `NOK` | `non-sec` | `2026-11-27` | 30 | 6 | 1 | 0 |
| `NVDA` | `PASS_WITH_WARNINGS` | `USD` | `us-gaap` | `2026-11-27` | 70 | 1 | 0 | 0 |
| `ORLY` | `PASS_WITH_WARNINGS` | `USD` | `us-gaap` | `2026-11-28` | 106 | 2 | 0 | 0 |
| `PGR` | `PASS` | `USD` | `us-gaap` | `2026-11-27` | 60 | 0 | 0 | 2 |
| `PLD` | `FAIL` | `USD` | `us-gaap` | `2026-11-27` | 62 | 2 | 5 | 1 |
| `ROST` | `PASS_WITH_WARNINGS` | `USD` | `us-gaap` | `2026-11-27` | 90 | 1 | 0 | 1 |
| `SAF.PA` | `FAIL` | `EUR` | `non-sec` | `2026-11-28` | 55 | 1 | 2 | 0 |
| `SAP` | `PASS_WITH_WARNINGS` | `EUR` | `ifrs-full` | `2026-11-27` | 55 | 1 | 0 | 0 |
| `SCHW` | `FAIL` | `USD` | `us-gaap` | `2026-11-27` | 77 | 1 | 6 | 2 |
| `SHOP` | `PASS` | `USD` | `us-gaap` | `2026-11-27` | 77 | 0 | 0 | 0 |
| `SNPS` | `PASS_WITH_WARNINGS` | `USD` | `us-gaap` | `2026-11-28` | 68 | 1 | 0 | 0 |
| `SPGI` | `PASS_WITH_WARNINGS` | `USD` | `us-gaap` | `2026-11-28` | 38 | 14 | 0 | 0 |
| `SPOT` | `FAIL` | `EUR` | `ifrs-full` | `2026-11-27` | 73 | 2 | 1 | 0 |
| `SYK` | `PASS` | `USD` | `us-gaap` | `2026-11-27` | 72 | 0 | 0 | 0 |
| `TJX` | `PASS_WITH_WARNINGS` | `USD` | `us-gaap` | `2026-11-27` | 97 | 1 | 0 | 1 |
| `TMO` | `PASS` | `USD` | `us-gaap` | `2026-11-27` | 68 | 0 | 0 | 2 |
| `TSM` | `PASS` | `TWD` | `ifrs-full` | `2026-11-28` | 72 | 0 | 0 | 13 |
| `V` | `PASS_WITH_WARNINGS` | `USD` | `us-gaap` | `2026-11-27` | 87 | 1 | 0 | 1 |
| `VEEV` | `PASS` | `USD` | `us-gaap` | `2026-11-27` | 87 | 0 | 0 | 1 |
| `VRTX` | `PASS` | `USD` | `us-gaap` | `2026-11-27` | 72 | 0 | 0 | 0 |
| `WMT` | `FAIL` | `USD` | `us-gaap` | `2026-11-27` | 68 | 2 | 1 | 0 |
| `WST` | `PASS_WITH_WARNINGS` | `USD` | `us-gaap` | `2026-11-27` | 77 | 1 | 0 | 0 |
