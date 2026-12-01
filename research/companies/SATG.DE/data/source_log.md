# Data Source Log — Sartorius AG (`SATG.DE` | XETRA: `SRT.DE` / `SRT3.DE`)

**Report Date:** 2026-11-30  
**Market Close Reference:** 2026-11-27 (Official XETRA / Euronext Paris Closing Prices)  
**Accounting Basis:** IFRS (EUR millions, unless otherwise specified) | Non-SEC Foreign Issuer (Germany)

## 1. Primary Issuer Filings & Investor Relations Publications
| Source Document | Publication Date | URL / Reference | Key Data Extracted |
|---|---|---|---|
| Sartorius Group Earnings Release 9M 2026 | 2026-10-22 | https://www.sartorius.com/download/1886540/9m-2026-download-earnings-release-sag-en-data.pdf | 9M & Q3 2026 IFRS P&L, BS, CF, BPS/LPS segments, regions, refined FY26 guidance |
| Sartorius Group Financial Data 9M 2026 (XLSX) | 2026-10-21 | https://www.sartorius.com/download/1886586/9m-2026-download-financial-data-sag-data.xlsx | Exact 9M/Q3 2026 & 9M/Q3 2025 P&L, Sept 30, 2026 BS, 9M CF, Underlying Net Profit reconciliation |
| Sartorius Group 9M 2026 Conference Call Presentation | 2026-10-22 | https://www.sartorius.com/download/1886584/9m-2026-download-conference-call-presentation-data.pdf | FY26 modeling parameters (p. 20), IFRS 18 (p. 9), 2027 "One Sartorius" operating model & segment realignment (p. 11–12), financial calendar (p. 22) |
| Sartorius Stedim Biotech (`DIM.PA`) Financial Data 9M 2026 (XLSX) | 2026-10-21 | https://www.sartorius.com/download/1886588/9m-2026-download-financial-data-ssb-data.xlsx | SSB 9M/Q3 2026 P&L, Sept 30, 2026 Net Debt (€2,138.3M), SSB-level NCI (€12.4M), 97.3M shares |
| Sartorius Group First-Half Financial Report H1 2026 | 2026-07-22 | https://www.sartorius.com/download/1845862/h1-2026-download-half-year-report-sag-en-data.pdf | H1 2026 IFRS interim review & net debt progression |
| Sartorius Group Capital Markets Day 2026 Presentation | 2026-03-17 | https://www.sartorius.com/download/1807064/sag-capital-markets-day-2026-data.pdf | Mid-term 2027+ organic CAGR targets (Group 8–11%, BPS 9–12%, LPS 5–7%), margin expansion (+50–75 bps/yr), CapEx normalization, debt maturity schedule (p. 37), recurring mix (~80%, p. 14) |
| Sartorius Group Annual Report 2025 | 2026-02-16 | https://www.sartorius.com/download/1796536/fy-2025-download-annual-report-sag-en-data.pdf | Audited FY2025/FY2024 IFRS IS/BS/CF, 5Y Key Figures (p. 2), Note 21 Issued/Treasury Shares (p. 304–305), Note 23 NCI / 71.5% SSB stake (p. 307), Note 32 Debt (p. 313), Note 36 Financial Assets (p. 319), Governance & Community of Heirs / Bio-Rad (p. 95–96) |
| Sartorius Group Annual Report 2024 | 2025-02-17 | https://www.sartorius.com/download/1661808/fy-2024-download-sag-annual-report-en-data.pdf | Audited FY2024/FY2023 (restated for Polyplus PPA), Order Intake FY2020–FY2024 |
| Sartorius Group Annual Report 2023 | 2024-02-16 | https://www.sartorius.com/download/1518214/sag-annual-report-2023-en-data.pdf | Audited FY2023/FY2022 IFRS IS/BS/CF, Regional & Divisional splits, Polyplus €2.24B acquisition CF |
| Sartorius AG Shares & Governance IR Pages | 2026-11-27 | https://www.sartorius.com/en/company/sartorius-ag-investor-relations/shares | Confirmed Nov 27, 2026 close (`SRT3.DE` €288.00, Ordinary MCap €7.72B, Preference MCap €10.02B) |
| Sartorius Executive Board CVs & Appointments | 2024–2026 | https://www.sartorius.com/en/company/about-sartorius-ag/management | Verified biographies for Dr. Michael Grosse (CEO), Dr. Florian Funck (CFO, extended to 2032), Dr. René Fáber (BPS / CPO 2027), Dr. Alexandra Gatzemeyer (LPS / CCO 2027) |

## 2. Credit Rating, Macro & Market Data Feeds
| Source | As-Of Date | URL / Reference | Key Data Extracted |
|---|---|---|---|
| S&P Global RatingsDirect — Sartorius AG | 2026-04-30 | https://www.sartorius.com/download/1823750/ratingsdirect-sartoriusag-3554406-apr-30-2026-data.pdf | BBB- / Stable rating (affirmed Apr 30, 2026; downgraded from BBB Apr 25, 2025), liquidity assessment, S&P adjustments (securitizations €364M, cap R&D €109M, put options €85M) |
| Deutsche Bundesbank / Investing.com / TradingEconomics | 2026-11-27 | https://www.investing.com/rates-bonds/germany-10-year-bond-yield-historical-data | German 10-Year Bund Yield = 3.27% (3.2683% close on Nov 27, 2026) |
| Yahoo Finance (`yfinance` Python API) | 2026-11-27 / 2026-11-30 | `yfinance_market_snapshot.json`, `SRT_DE_price_history.csv`, `SRT3_DE_price_history.csv`, `DIM_PA_price_history.csv`, `GDAXI_price_history.csv` | Historical daily OHLCV (5Y) for `SRT.DE`, `SRT3.DE`, `DIM.PA`, `^GDAXI`; live peer multiples & financials (`DHR`, `TMO`, `MRK.DE`, `LONN.SW`, `A`, `MTD`, `RGEN`, `AVTR`); FX (`EURUSD=X` 1.0890, `CHFEUR=X` 1.0898) |
