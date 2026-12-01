# Primary Data & Source Log — Royal Bank of Canada (`NYSE: RY` / `TSX: RY.TO`)

**Report Date:** 2026-11-30  
**Market Valuation Close Date:** 2026-11-27  
**SEC CIK:** `0001000275` | **Reporting Standard:** IFRS (CAD Millions) | **Fiscal Year End:** October 31

---

## 1. Primary SEC EDGAR & SEDAR+ Filings
| Filing / Document | Period Covered | Filing Date | SEC Accession / Source | Local File |
|---|---|---|---|---|
| **FY2025 Form 40-F** (Annual Report & Audited IFRS Financial Statements + AIF) | FY ended Oct 31, 2025 (with FY2024 comparatives) | 2025-12-03 | `0001193125-25-305927` (`d95203dex2.htm`, `d95203dex1.htm`) | `fy2025_ar.txt`, `fy2025_aif.txt` |
| **FY2024 Form 40-F** (Annual Report & Audited IFRS 17 Restated FY2023 Comparatives) | FY ended Oct 31, 2024 & Restated FY2023 | 2024-12-04 | SEC EDGAR CIK `0001000275` (`submissions-003.json`) | Extracted to model & notes |
| **Q1 FY2026 Form 6-K** (Earnings Release & Report to Shareholders) | Q1 ended Jan 31, 2026 | 2026-02-26 | `0001193125-26-073265` (`d52068dex991.htm`) | `q1_2026_er.txt` |
| **2026 Management Proxy Circular (Form 6-K)** | Executive Compensation, NEO Bios, Board Governance | 2026-03-05 | `0001193125-26-093323` (`d13046dex991.htm`) | `proxy_2026.txt` |
| **Q2 FY2026 Form 6-K** (Earnings Release & Report to Shareholders) | Q2 ended Apr 30, 2026 | 2026-05-28 | `0001193125-26-242928` (`d20518dex991.htm`) | `q2_2026_er.txt` |
| **Q3 FY2026 Form 6-K** (Earnings Release & Report to Shareholders, MD&A, Interim IFRS FS) | Q3 & 9M ended Jul 31, 2026 | 2026-08-27 | `0001193125-26-369461` (`d91595dex991.htm`, `d91595dex992.htm`) | `q3_2026_er.txt`, `q3_2026_rts.txt` |
| **SEC XBRL Company Facts & Submissions** | Multi-year `ifrs-full` facts | 2026-11-30 | `https://data.sec.gov/api/xbrl/companyfacts/CIK0001000275.json` | `sec_companyfacts.json`, `sec_submissions.json` |

---

## 2. Market, FX, Sovereign Yield & Peer Data (Verified as of 2026-11-27)
| Data Feed / Metric | Verified Value (2026-11-27) | Source | Local File |
|---|---|---|---|
| **TSX: RY.TO Closing Price / 52W Range** | `C$267.95` / `C$213.31 – C$306.38` | Yahoo Finance (`yfinance`) | `ry_cad_history.csv`, `yfinance_market_peers.json` |
| **NYSE: RY Closing Price / 52W Range** | `US$189.33` / `US$152.51 – US$218.57` | Yahoo Finance (`yfinance`) | `ry_usd_history.csv`, `yfinance_market_peers.json` |
| **Spot USD/CAD FX Rate (`CAD=X`)** | `1.4245` (`1 CAD = US$0.7020`) | Yahoo Finance (`yfinance`) | `usdcad_history.csv` |
| **Canada 10-Year GoC Benchmark Yield (`Rf`)** | `3.70%` (`3.698%`) | World Government Bonds / MacroMicro (2026-11-27) | Verified via web search |
| **Bank of Canada Overnight Policy Rate** | `2.50%` (+25 bps hike on Oct 28, 2026; Prime `4.70%`) | Bank of Canada Press Release (2026-10-28) | Verified via web search |
| **OSFI Domestic Stability Buffer (DSB)** | `3.0%` (cut from `3.5%` on Jun 19, 2026; min CET1 `11.0%`) | Q3 FY2026 Report to Shareholders p. 41 | `q3_2026_rts.txt` |
| **5-Year Raw Monthly Beta** | `0.916` (Yahoo Finance) / `0.933` (OLS vs `^GSPTSE`) | Yahoo Finance (`yfinance`) | `yfinance_market_peers.json` |
| **Peer Group Comps (Big-6 CAD + U.S. Banks)** | `TD.TO`, `BMO.TO`, `BNS.TO`, `CM.TO`, `NA.TO`, `JPM`, `BAC`, `USB` | Yahoo Finance (`2026-11-27`) & Q3 2026 Filings | `yfinance_market_peers.json`, `peer_bank_details.json` |
| **Upcoming Catalyst — Q4 & FY2026 Earnings** | Scheduled **December 3, 2026 (6:00 a.m. ET)** | RBC Newsroom Press Release (2026-11-02) | Verified via web search |
