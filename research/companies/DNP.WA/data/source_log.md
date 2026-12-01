# DATA SOURCE LOG — Dino Polska S.A. (WSE: DNP.WA)

**Report Date:** 2026-11-30  
**Market Close Reference:** 2026-11-27  
**Issuer Status:** Non-SEC Foreign Issuer (Warsaw Stock Exchange `WSE: DNP.WA`, WIG20 constituent; EU-IFRS reporting in PLN)

---

## 1. PRIMARY COMPANY FILINGS (DINO POLSKA IR / WSE ESPI — DOWNLOADED LOCALLY)

All primary filings were retrieved from Dino Polska S.A. official Investor Relations (`https://grupadino.pl/en/`) and stored locally under `research/companies/DNP.WA/data/`:

| Local File | Document Title | Period Covered | Publication / Approval Date | Primary Source URL |
|---|---|---|---|---|
| `Dino_Polska_Q3_2026_Report.pdf` | Consolidated Quarterly Report for Q3 2026 (9M 2026) | Q3 / 9M 2026 (ended 2026-09-30) | 2026-11-05 | https://grupadino.pl/en/periodic-reports/ |
| `Dino_Polska_Q3_2026_Presentation.pdf` | Results Presentation for 1–3Q 2026 | 9M 2026 | 2026-11-05 | https://grupadino.pl/en/presentations/ |
| `Dino_Polska_H1_2026_Report.pdf` | Condensed Consolidated Half-Year Report for H1 2026 | H1 2026 (ended 2026-06-30) | 2026-08-20 | https://grupadino.pl/en/periodic-reports/ |
| `Dino_Polska_2025_Consolidated_FS.pdf` | Audited Consolidated Financial Statements for FY2025 (EU-IFRS) | FY2025 & FY2024 | 2026-03-26 | https://grupadino.pl/en/periodic-reports/ |
| `Dino_Polska_2025_Activity_Report.pdf` | Management Board Report on Operations of Dino Polska Group FY2025 | FY2025 | 2026-03-26 | https://grupadino.pl/en/periodic-reports/ |
| `Dino_Polska_2025_Presentation.pdf` | FY2025 Full-Year Results Presentation | FY2025 | 2026-03-26 | https://grupadino.pl/en/presentations/ |
| `Dino_Polska_2024_Consolidated_FS.pdf` | Audited Consolidated Financial Statements for FY2024 (EU-IFRS) | FY2024 & FY2023 | 2025-04-03 | https://grupadino.pl/en/periodic-reports/ |
| `Dino_Polska_2023_Consolidated_FS.pdf` | Audited Consolidated Financial Statements for FY2023 (EU-IFRS) | FY2023 & FY2022 | 2024-03-21 | https://grupadino.pl/en/periodic-reports/ |
| `Dino_Polska_2023_Activity_Report.pdf` | Management Board Report on Operations of Dino Polska Group FY2023 | FY2023 | 2024-03-21 | https://grupadino.pl/en/periodic-reports/ |

---

## 2. LIVE MARKET, FX & PEER DATA (`yfinance` — AS OF 2026-11-27 CLOSE)

Pulled via `yfinance` on `2026-11-30` (latest trading close `2026-11-27`) and persisted locally:
- `market_data_2026-11-30.json`: Snapshot for `DNP.WA` (`PLN 37.38`, 52W `PLN 26.89–42.67`, `980.40M` post-split shares), `EURPLN=X` (`4.4746`), `PLN=X` (`4.0777` USD/PLN), `EPOL` (iShares MSCI Poland ETF for 60M Beta regression), and 8 public grocery peers:
  - `ZAB.WA` (Żabka Group, Poland, PLN)
  - `JMT.LS` (Jerónimo Martins / Biedronka, Portugal/Poland, EUR)
  - `EUR.WA` (Eurocash S.A., Poland, PLN)
  - `AD.AS` (Ahold Delhaize, Netherlands, EUR)
  - `TSCO.L` (Tesco PLC, UK, GBP)
  - `SBRY.L` (J Sainsbury PLC, UK, GBP)
  - `CA.PA` (Carrefour S.A., France, EUR)
  - `KR` (The Kroger Co., USA, USD)
- 5-Year Historical Price CSVs: `price_history_DNP.WA.csv`, `price_history_EPOL.csv`, `price_history_JMT.LS.csv`, `price_history_ZAB.WA.csv`, `price_history_EURPLN_X.csv`, `price_history_PLN_X.csv`.
- **Vendor Data Note:** Yahoo Finance `DNP.WA` `forwardEps` (`18.18`) / `forwardPE` (`2.06x`) reflects unadjusted pre-split consensus (10-for-1 split effective `2025-07-31`); our model and peer table properly use audited post-split FY2027E EPS (`PLN 2.07`, `18.1x` FY27E P/E).

---

## 3. MACROECONOMIC, SOVEREIGN YIELD & REGULATORY SOURCES

- **Poland 10-Year Government Bond Yield (`Rf = 6.11%`):** WorldGovernmentBonds / Investing.com Poland 10Y sovereign yield as of `2026-11-27` (`6.106%–6.111%`).
- **Poland CPI & Food Inflation:** Statistics Poland (GUS — Główny Urząd Statystyczny) monthly CPI and food-price releases (2022–Q3 2026) as cited in Dino Polska Q3 2026 Presentation (`-0.6%` YoY food CPI in Q3 2026).
- **Poland Minimum Wage Legislation:** Polish Council of Ministers / Ministry of Family, Labor and Social Policy regulations (2022 `PLN 3,010` -> 2023 `PLN 3,600` -> 2024 `PLN 4,300` -> 2025 `PLN 4,666` -> 2026 `PLN 4,806` -> 2027 proposal `PLN 4,950`).
- **UOKiK Antitrust Investigation (June 2026):** Office of Competition and Consumer Protection (`UOKiK`) press release & WSE ESPI filings regarding labor-market / transport-contractor proceedings (June 2026).
- **Polish Deposit-Return System (DRS / System Kaucyjny):** Polish Ministry of Climate and Environment legislation effective October 2025 (`>200 sqm` grocery stores mandatory collection participation).
- **Sovereign Rating & ERP Reference:** Damodaran Country Risk Premium dataset (Poland S&P `A-` / Moody's `A2`, CRP `0.70%` + Mature Market ERP `4.50%` = `5.20%`).
