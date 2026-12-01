# Data Source Log — Roche Holding AG (`SIX: RO.SW` / Workspace Ticker `RO.S`)

**As-of Date:** 2026-11-30 (Market Close: 2026-11-27)
**Issuer Type:** Non-SEC Swiss SIX Swiss Exchange Issuer (IFRS in CHF)
**Securities:**
- Bearer Voting Shares: `SIX: RO` (`RO.SW` on Yahoo Finance; `106,691,000` issued; CHF 0.001 nominal value post-March 2026 AGM)
- Participation Certificates (exchanged 1:1 from Genussscheine `ROG` on 17 March 2026): `SIX: ROP` (`ROP.SW` on Yahoo Finance; `702,562,700` issued; CHF 0.001 nominal value)
- US OTCQX ADR: `OTCQX: RHHBY` (`8 ADRs = 1 ROP`)

## 1. Primary Company Filings & Investor Releases (Roche Investor Relations)
| Document | Date | Primary Source URL | Local Extract |
|---|---|---|---|
| Roche Finance Report 2025 (Audited IFRS FY2025 & FY2024) | 2026-01-29 | https://assets.roche.com/f/176343/x/fca190f63e/fb25e.pdf | `data/extracted_fb25e_core.txt`, `data/extracted_fb25e_extra.txt` |
| Roche FY2025 Full-Year Results Investor Update (Ad Hoc Art. 53 LR) | 2026-01-29 | https://www.roche.com/investors/updates/inv-update-2026-01-29 | Browsed directly |
| Roche Half-Year Report 2026 (Reviewed IFRS H1 2026 & H1 2025) | 2026-07-23 | https://assets.roche.com/f/176343/x/8a0b362d66/hy26e.pdf | `data/extracted_hy26e_core.txt`, `data/extracted_hy26e_extra.txt` |
| Roche H1 2026 Results Investor Update (Ad Hoc Art. 53 LR) | 2026-07-23 | https://www.roche.com/investors/updates/inv-update-2026-07-23 | Browsed directly |
| Roche 9M / Q3 2026 Sales Release & Appendix Tables | 2026-10-22 | https://www.roche.com/media/releases/med-cor-2026-10-22 ; https://assets.roche.com/f/176343/x/042f4a071d/appendix-tables-q3-2026.pdf | `data/extracted_q3_2026_tables.txt` |
| Roche Finance Report 2023 (Audited IFRS FY2023 & FY2022 Restated) | 2024-02-01 | https://assets.roche.com/f/176343/x/3b1fb647e2/fb23e.pdf | `data/extracted_fb23e_extra.txt` |
| FDA Approval of Wilserdly (giredestrant) — Early-Stage & Advanced ER+ Breast Cancer | 2026-11-16 & 2026-11-23 | https://www.roche.com/media/releases/med-cor-2026-11-23 ; https://www.fda.gov/news-events/press-announcements/fda-approves-first-new-hormone-therapy-early-stage-breast-cancer-more-20-years | Browsed directly |
| FDA Priority Review for Fenebrutinib (RMS & PPMS) | 2026-09-30 | https://www.roche.com/media/releases/med-cor-2026-09-30 | Search verified |
| Launch of AXELIOS 1 (SBX Sequencing) | 2026-06-29 | https://www.roche.com/media/releases/med-cor-2026-06-29 | Search verified |
| Obesity Pipeline Updates (Enicepatide / CT-388 & Petrelintide / Zealand Pharma) | 2025-03-12, 2026-01-27, 2026-06-01, 2026-09-22 | https://www.roche.com/media/releases/med-cor-2025-03-12 ; https://www.roche.com/media/releases/med-cor-2026-06-01 | Search verified |
| Share, Bond & Controlling Shareholder Information | 2026-11-29 | https://www.roche.com/investors/bonds | Search verified |
| Corporate Executive Committee Biographies | 2026 | https://www.roche.com/about/governance/executive-committee | Search verified |

## 2. Market, FX, Sovereign Yield & Peer Data (As of 2026-11-27 Close)
- **Yahoo Finance (`yfinance`):** `data/yfinance_market_snapshot.json` and 5-year daily price CSVs (`hist_RO_SW.csv`, `hist_ROP_SW.csv`, `hist_4519_T.csv`, `hist_CHF_X.csv`, `hist_EURCHF_X.csv`, `hist_JPYCHF_X.csv`, `hist_SSMI.csv`, `hist_GSPC.csv`, `hist_XLV.csv`, plus 10 global peers `NVS`, `AZN`, `LLY`, `ABBV`, `JNJ`, `MRK`, `SNY`, `GSK`, `ABT`, `DHR`).
- **Switzerland 10-Year Confederation Bond Yield:** `0.55%` as of Nov 27–30, 2026 (Trading Economics, https://tradingeconomics.com/switzerland/government-bond-yield).
- **Industry Market Sizing:** IQVIA Global Medicine Use Trends 2026 (`$1.7T` 2025 global Rx medicine spending, 5–8% CAGR to 2030); Evaluate 2026 World Preview (`>$2T` by 2032, >7% CAGR); Grand View Research / Precedence Research 2026 IVD Market Reports (`~$112B–$128B` global IVD market, 5.6%–5.8% CAGR).
