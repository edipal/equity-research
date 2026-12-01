# CBRE Group, Inc. (`NYSE: CBRE`, CIK `0001138118`) — Primary Data & Source Log

**Compiled:** November 30, 2026  
**Market Close Reference Date:** November 27, 2026  

## 1. SEC EDGAR Primary Filings (`SEC_EDGAR_USER_AGENT="EquityResearchHarness research@example.com"`)

| Local File (`research/companies/CBRE/data/`) | Filing Type | Period / Event Date | Filed Date | Accession Number | Key Data Extracted |
|---|---|---|---|---|---|
| `sec_companyfacts.json` | SEC XBRL API | FY2009–Q3 2026 | Live 2026-11-30 | CIK `0001138118` | Canonical US-GAAP XBRL ground truth for `verify_coverage.py` |
| `sec_submissions.json` | SEC Submissions API | All filings | Live 2026-11-30 | CIK `0001138118` | Complete filing ledger, SIC 6500, FYE Dec 31 |
| `fy2025_10k.htm` / `tables_fy2025_10k.txt` | Form 10-K | FY2025 (ended 2025-12-31) | 2026-02-12 | `0001138118-26-000005` | Audited FY23–FY25 IS/CF, FY24–FY25 BS, 4-segment & geo tables, Note 4 M&A (Pearce $1,188M, Industrious $841M, J&J $819M, T&T 70% Put), Note 12 Debt, Note 22 Telford, 155,000+ employees |
| `fy2023_10k.htm` / `tables_fy2023_10k.txt` | Form 10-K | FY2023 (ended 2023-12-31) | 2024-02-20 | `0001138118-24-000006` | Audited FY21–FY23 IS/CF, FY22–FY23 BS, FY21–FY23 geographic revenue |
| `q1_2026_10q.htm` | Form 10-Q | Q1 2026 (ended 2026-03-31) | 2026-04-23 | `0001138118-26-000015` | Q1 2026 quarterly progression |
| `q2_2026_10q.htm` | Form 10-Q | Q2 2026 (ended 2026-06-30) | 2026-07-29 | `0001138118-26-000024` | Q2 2026 quarterly progression, $750M 5.250% Senior Notes due 2036 |
| `q3_2026_10q.htm` / `tables_q3_2026_10q.txt` | Form 10-Q | Q3 2026 (ended 2026-09-30) | 2026-10-22 | `0001138118-26-000031` | 9M 2026 & Q3 2026 IS/CF, Sep 30, 2026 BS ($31,329M assets), Debt schedule ($6,978M corp / $936M warehouse), 288.20M cover shares (Oct 20, 2026), $155.5B AUM, $3.70B buyback auth |
| `8k_q4_2025_cbre-20260212x8kexx991.htm` | Form 8-K (Ex. 99.1) | Q4 & FY2025 Earnings | 2026-02-12 | `0001138118-26-000002` | FY25 Core EBITDA ($3,308M), Core EPS ($6.38), initial FY26 Core EPS guidance ($7.30–$7.60), FCF ($1,652M) |
| `8k_q3_2026_cbre-20261022x8kexx991.htm` | Form 8-K (Ex. 99.1) | Q3 2026 Earnings | 2026-10-22 | `0001138118-26-000028` | Q3 2026 Core EBITDA ($1,001M; LTM $3,902M), Core EPS ($2.05), Net Leverage (1.36x on $5,295M Net Debt), $29.6B dev pipeline, $500B+ loan servicing |
| `8k_20261020_cbre-ex99_1.htm` | Form 8-K (Ex. 99.1) | Onnec Group Acquisition | 2026-10-20 | `0001193125-26-426827` | Definitive agreement to acquire Onnec (£460M / ~$610M initial cash + up to £300M earnout; ~$498M rev & >$67M Core EBITDA in FY27E; ~$4.5B Critical Infra & ~$7.0B total infra target) |
| `8k_20261105_cbre-20261105.htm` | Form 8-K | $1.0B Senior Notes Offering | 2026-11-05 | `0001193125-26-450081` | $500M 5.650% Senior Notes due 2032 & $500M 5.900% Senior Notes due 2037 to repay CP and fund Onnec |
| `def14a_2026.htm` | Form DEF 14A | 2026 Annual Proxy | 2026-04-03 | `0001193125-26-141285` | Executive compensation, Sulentic bio, 10 Board nominees (8/10 independent), beneficial ownership (BlackRock 9.6%, insiders 1.34M shares), governance & clawback policies |

## 2. Market, Benchmark & Peer Consensus Data (`Yahoo Finance` as of `2026-11-27` Close)

| Local File | Tickers Covered | Key Metrics |
|---|---|---|
| `yfinance_market_peers.json` | `CBRE`, `JLL`, `CWK`, `CIGI`, `NMRK`, `MMI`, `FSV`, `ACM`, `J`, `^TNX`, `^GSPC` | Latest close (`CBRE` $139.80, `^TNX` 4.936%, `^GSPC` 7,297.49), 52W range (`$121.44–$174.27`), Market Cap, EV, LTM Rev, LTM EBITDA, Beta |
| `yfinance_peer_estimates.json` | `CBRE` + 8 peers | Forward FY26E (`0y`) and FY27E (`+1y`) consensus revenue and EPS |
| `hist_*.csv` | `CBRE`, `^GSPC`, `^TNX`, and all 8 peers | 5-year daily OHLCV history for beta regression (`1.18`), 52W range, and performance charts |
| `model_snapshot.json` | Recalculated `CBRE_Financial_Model_2026-11-30.xlsx` | Single-source-of-truth LibreOffice-cached outputs across all 9 model tabs |

## 3. Credit Ratings & Executive Bios (Primary IR / Rating Agencies)
- **CBRE Investor Relations (`ir.cbre.com/leadership/executive-leadership`):** Official biographies and education for Emma Giamartino, Vikram Kohli, Jamie Hodari, Chad Doellinger.
- **S&P Global Ratings:** Affirmed `BBB+` long-term issuer credit rating (April 24, 2026).
- **Fitch Ratings:** Assigned `BBB+` / Stable (July 10, 2025) and affirmed `BBB+` (June 25, 2026).
