# Data Source & Provenance Log — Bank of Montreal (NYSE: BMO / TSX: BMO.TO)

- **Issuer:** Bank of Montreal (`BMO Financial Group`)
- **Tickers:** `TSX: BMO.TO` (Primary, CAD) | `NYSE: BMO` (Secondary, USD, 1:1 common parity)
- **SEC CIK:** `0000927971` (Foreign Private Issuer — Form 40-F / Form 6-K, Audited IFRS in CAD)
- **Fiscal Year-End:** October 31 (`FYE 1031`)
- **Report Date:** `2026-11-30` | **Market Anchor Date:** `2026-11-27`
- **Next Earnings Catalyst:** Q4 FY2026 & Full-Year FY2026 Results — December 2, 2026 (8:15 AM ET)

## Primary SEC EDGAR Filings Downloaded (`research/companies/BMO/data/`)
1. **FY2025 Form 40-F** (`0001193125-25-307982`, filed `2025-12-04`, FY ended `2025-10-31`; amended `40-F/A` `2025-12-17`):
   - `fy2025_aif.txt` (`d938207dex991.htm`) — Annual Information Form (executive officers, CFO transition to Rahul Nalgirkar eff. Jan 1, 2026, corporate history)
   - `fy2025_mda.txt` (`d938207dex992.htm`) — FY2025 MD&A (Table 3 Financial Highlights, Table 61 10-Year Statistical Review FY2016–FY2025, Table 62 NIM/Average Balances, Capital & RWA tables, CRE & Canadian Residential Mortgage LTV disclosures)
   - `fy2025_fs.txt` (`d938207dex993.htm`) — Audited FY2025 Consolidated Financial Statements (IS, BS, CF, Changes in Equity, Note 20 SBC, Note 25 Operating & Geographic Segmentation)
2. **Q3 FY2026 Form 6-K** (`0000927971-26-000108` & `0000927971-26-000106`, filed `2026-08-25`, period ended `2026-07-31`):
   - `q3_2026_er.txt` (`q32026earningsrelease.htm`) — Q3 FY2026 Earnings Release (Adjusted EPS C$3.96, Q4 dividend C$1.71, new 25M-share NCIB)
   - `q3_2026_mda.txt` (`q32026mda.htm`) — Q3 FY2026 MD&A (Tables 1, 6, 11–18, 8-quarter PCL normalization Q4 FY24–Q3 FY26, OSFI DSB reduction to 3.0% / 11.0% CET1 min effective June 19, 2026)
   - `q3_2026_fs.txt` (`bmo-20260731_d2.htm`) — Interim Consolidated Financial Statements (Note 6 Share Capital & 697.15M shares, Note 10 EPS & 2.32M TSM option dilution, Note 13 Divestitures/Acquisitions)
3. **Q2 FY2026 Form 6-K** (`0000927971-26-000088`, filed `2026-05-27`): `q2_2026_er.txt`
4. **Q1 FY2026 Form 6-K** (`0000927971-26-000057`, filed `2026-02-25`): `q1_2026_er.txt`
5. **2026 Management Proxy Circular Form 6-K** (`0001193125-26-102176`, filed `2026-03-11`): `proxy_2026.txt` (Board of Directors chaired by George A. Cope, FY2025 NEO compensation, governance committees)
6. **SEC EDGAR XBRL Companyfacts & Submissions:** `sec_companyfacts_0000927971.json` (278 `ifrs-full` tags FY2021–FY2025) & `sec_submissions_0000927971.json`

## Corporate Events & Investor Day Releases (2025–2026)
- **Burgundy Asset Management Acquisition:** Announced June 19, 2025 (`~C$625M`), closed November 3, 2025 (`2.72M` BMO shares issued valued at `C$481M` + contingent consideration; added `~C$27B` AUM to BMO Wealth Management).
- **2026 BMO Investor Day (March 26, 2026):** Management committed to **15% ROE** and **18% ROTCE** exiting FY2027, **12%+ U.S. Banking ROE**, and `~C$1B` annual AI-driven PPPT benefits by 2030.
- **Sale of 138 U.S. Branches to First Citizens Bank:** Announced October 16, 2025; completed September 4, 2026 (`~US$5.7B` deposits, `~US$1.1B` loans), paired with 150-branch densification plan led by California.
- **Sale of Transportation Finance & Vendor Finance to Stonepeak (Longview Capital Solutions):** Announced May 11, 2026 (`C$14.5B` portfolio; Q3 FY26 `C$973M` after-tax divestiture charge in Corporate Services); closed October 29, 2026 (75% / `~C$11B` transferred at Q4 close, remaining 25% Q1 FY27; BMO retains `19.9%` equity stake; `+23 bps` Q4 FY26 CET1 / `+28 bps` pro forma).
- **Sale of Moneris Solutions Corp. (50/50 JV with RBC) to Francisco Partners:** Announced August 10, 2026 (`C$2.0B` cash consideration, BMO 50% share = `C$1.0B`; expected `~C$600M` after-tax gain and `+15 bps` CET1 upon Q1 FY2027 close).
- **Acquisition of Euroz Hartleys Group Australia Capital Markets Business:** Announced June 29, 2026 (`A$145M` cash); completed November 1, 2026 (expands BMO Capital Markets global metals & mining franchise).

## Live Market Data & Sovereign Benchmarks (`yfinance` & MacroMicro/TradingEconomics)
- `bmo_cad_history.csv`, `bmo_usd_history.csv`, `usdcad_history.csv`, `tnx_history.csv`, `sp500_history.csv`, `tsx_history.csv`, `xlf_history.csv`, `zeb_history.csv` (5-year daily series through `2026-11-30`).
- `BMO.TO` (`2026-11-27` close: `C$225.70`; `2026-11-30` close: `C$227.09`) | `BMO` NYSE (`2026-11-27` close: `US$159.12`; `2026-11-30` close: `US$158.62`) | `CAD=X` (`2026-11-27`: `1.42453`).
- Canada 10-Year GoC Benchmark Yield: `3.70%` (`2026-11-27` / `2026-11-30`, MacroMicro / TradingEconomics) | US 10Y Treasury (`^TNX`): `4.936%` (`2026-11-27`).
- `verified_peers.json`: 11 North American Big Banks (`RY.TO`, `TD.TO`, `BNS.TO`, `CM.TO`, `NA.TO`, `JPM`, `BAC`, `WFC`, `USB`, `PNC`, `TFC`) anchored on `2026-11-27` closes and latest Q3 2026 balance sheets.
