# DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

**VALUATION ANALYSIS: Rolls-Royce Holdings plc (`OTCMKTS: RYCEY` | `LSE: RR.L`)**  
**Valuation Date:** 2026-11-27 (Market Close) | **Report Date:** 2026-11-30  
**Prepared for Review By:** `[ANALYST NAME — REVIEW REQUIRED]`  
**Model Reference:** `research/companies/RYCEY/models/RYCEY_Financial_Model_2026-11-30.xlsx` (9 tabs, 1,398 live formulas, 0 errors, `validate_dcf.py` PASS)

---

## 1. EXECUTIVE VALUATION SUMMARY

| Metric | LSE Primary (`RR.L`, GBP £ / GBp) | USD OTC ADR (`RYCEY`, 1:1) | Notes / Source |
|---|---:|---:|---|
| **Investment Rating** | **HOLD** | **HOLD** | Standardized scale: Buy ≥+15%, Hold -10% to +15%, Sell ≤-10% |
| **Current Share Price (2026-11-27)** | **£13.10 (1,310.0p)** | **$17.19** | `yfinance` close; Spot FX `GBP/USD = 1.310736` (parity $17.17) |
| **12-Month Price Target (Rounded)** | **£13.25 (1,325p)** | **$17.37** | Blended raw: £13.32 ($17.46); 0.0% ADR FX parity variance |
| **Implied 12-Month Price Return** | **+1.15%** | **+1.05%** | Implied Total Return (incl. 1.25% FY27E div. yield): **+2.39%** |
| **52-Week Trading Range** | **£9.90 – £15.86 (990p – 1,586p)** | **$13.75 – $21.27** | `yfinance` 52-week intraday OHLCV ending 2026-11-27 |
| **Fully Diluted Shares Outstanding** | **8,187.7M** | **8,187.7M** | 8,169.7M basic (post-buybacks) + 18.0M dilutive LTIP awards |
| **Diluted Market Capitalization** | **£107,259M (£107.26B)** | **$140,588M ($140.59B)** | Current Price × 8,187.7M diluted shares |
| **Enterprise Value (Standard EV)** | **£105,115M (£105.11B)** | **$137,778M ($137.78B)** | MktCap + £4,311M Gross Debt + £29M NCI − £6,484M Cash |
| **Bear / Base / Bull Implied Value** | **£9.71 / £13.32 / £16.54** | **$12.73 / $17.46 / $21.68** | Prob.-Weighted Expected Value (25/50/25): **£13.22 ($17.33)** |

**Core Valuation Conclusion:** We initiate coverage on Rolls-Royce Holdings plc (`RR.L` / `RYCEY`) with a **HOLD** rating and a 12-month Price Target of **£13.25 (1,325p) per LSE ordinary share (`RR.L`)** / **$17.37 per 1:1 USD ADR (`RYCEY`)**, representing **+1.15%** implied upside (+2.39% total return including dividends). Rolls-Royce's operational transformation is genuinely world-class: underlying operating margins have surged from 5.1% (FY2022A) to 17.3% (FY2025A) and 22.5% (H1 2026A), reported net cash reached £2,136 million (£3,829 million financial net cash ex-IFRS 16 leases), S&P Global upgraded the issuer to **`A-` (Stable)** in September 2026, and management accelerated its **£7B–£9B 2026–2028 buyback** ahead of an anticipated mid-term target upgrade on 25 February 2027. However, at £13.10 ($17.19)—a **£107.3 billion ($140.6 billion)** market cap, **18.0x FY26E EV/EBITDA (16.1x FY27E)**, and **28.7x FY26E Underlying P/E (25.7x FY27E)**—the equity already prices in substantial outperformance beyond management's February 2026 targets. Under an elevated **5.18% UK 10-Year Gilt yield** (`GBP WACC = 9.58%`), disciplined Perpetuity DCF (`g = 3.00%`) that normalizes Civil LTSA cash inflows implies **£10.29 ($13.48)**, whereas peer-anchored Exit Multiple DCF (`18.0x FY30E EBITDA`) and FY27E EV/EBITDA Trading Comps (`17.6x` peer median) support **£15.26 ($20.00)** and **£14.46 ($18.96)**, respectively. Our blended valuation reflects this intrinsic-vs-relative tension honestly, warranting a **HOLD** pending either a wider entry margin of safety (<£11.50 / <$15.00) or an upward structural step-change in FY2028–FY2030 cash-flow targets on 25 February 2027.

---

## 2. FINANCIAL FORECAST SUMMARY & LTSA CASH FLOW NORMALIZATION

Our 5-year Base Case (`Case = 2`) financial model is built in **UK-adopted IFRS GBP (`£ millions`)** on an **Underlying operational basis** (excluding volatile non-cash FX hedge book mark-to-market swings, with full statutory reconciliations on Tab 2), keeping **Share-Based Compensation strictly expensed** inside Operating Profit and DCF UFCF.

| Base Case Projections (GBP £M, except per-share) | FY2023A | FY2024A | FY2025A | LTM 1H26A | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| **Underlying Revenue** | **15,409** | **17,848** | **20,059** | **22,281** | **23,779** | **26,596** | **29,481** | **32,230** | **34,900** |
| *YoY Revenue Growth (%)* | *+21.4%* | *+15.8%* | *+12.4%* | *+11.1%* | *+18.5%* | *+11.8%* | *+10.8%* | *+9.3%* | *+8.3%* |
| Civil Aerospace Revenue | 7,348 | 9,040 | 10,382 | 11,782 | 12,355 | 13,652 | 14,949 | 16,145 | 17,275 |
| Defence Revenue | 4,077 | 4,522 | 4,772 | 5,033 | 5,392 | 5,824 | 6,261 | 6,699 | 7,134 |
| Power Systems Revenue | 3,968 | 4,271 | 4,892 | 5,454 | 6,017 | 7,100 | 8,236 | 9,307 | 10,331 |
| All Other Businesses Revenue | 16 | 15 | 13 | 12 | 15 | 20 | 35 | 80 | 160 |
| **Underlying Gross Profit** | **3,231** | **4,091** | **5,126** | **5,951** | **6,682** | **7,473** | **8,343** | **9,153** | **9,946** |
| *Underlying Gross Margin (%)* | *21.0%* | *22.9%* | *25.6%* | *26.7%* | *28.1%* | *28.1%* | *28.3%* | *28.4%* | *28.5%* |
| **Underlying Operating Profit (EBIT)** | **1,590** | **2,464** | **3,462** | **4,263** | **4,845** | **5,457** | **6,169** | **6,847** | **7,524** |
| *Underlying EBIT Margin (%)* | *10.3%* | *13.8%* | *17.3%* | *19.1%* | *20.4%* | *20.5%* | *20.9%* | *21.2%* | *21.6%* |
| **Underlying EBITDA** | **2,568** | **3,317** | **4,362** | **5,156** | **5,820** | **6,548** | **7,377** | **8,168** | **8,955** |
| *Underlying EBITDA Margin (%)* | *16.7%* | *18.6%* | *21.7%* | *23.1%* | *24.5%* | *24.6%* | *25.0%* | *25.3%* | *25.7%* |
| **Underlying Net Income (Attrib.)** | **1,150** | **1,702** | **2,487** | **3,011** | **3,713** | **4,135** | **4,648** | **5,136** | **5,680** |
| **Underlying Diluted EPS (GBp)** | **13.68p** | **20.17p** | **29.44p** | **35.98p** | **44.76p** | **51.04p** | **58.60p** | **66.25p** | **75.03p** |
| **Operating Cash Flow (CFO)** | **2,485** | **3,782** | **4,565** | **5,117** | **5,237** | **6,280** | **7,096** | **7,411** | **7,807** |
| *of which: Civil Net LTSA Cash Inflow* | *1,079* | *691* | *572* | *186* | *380* | *820* | *940* | *680* | *440* |
| **Management Free Cash Flow (FCF)** | **1,285** | **2,425** | **3,270** | **3,652** | **3,860** | **4,790** | **5,524** | **5,775** | **6,121** |
| **DCF Unlevered FCF (UFCF)** | — | — | — | — | **3,805** | **4,723** | **5,415** | **5,611** | **5,908** |
| **Reported Net Cash / (Debt) (incl. Leases)** | **(1,952)** | **475** | **1,895** | **2,136** | **1,832** | **2,587** | **4,112** | **5,431** | **6,722** |
| **Financial Net Cash / (Debt) (ex-Leases)** | **(315)** | **1,998** | **3,442** | **3,829** | **3,314** | **4,081** | **5,618** | **6,950** | **8,253** |

*Source: Rolls-Royce Holdings plc FY2023–FY2025 Annual Reports & H1 2026 Half Year Results; FY2026E–FY2030E draft estimates `[ASSUMPTION]` from `RYCEY_Financial_Model_2026-11-30.xlsx`.*

**Key Cash-Quality & Accounting Guardrails Modeled:**
- **FY2026E Guidance Alignment:** Base Case FY2026E Underlying EBIT of **£4,845M** sits solidly within raised guidance (**£4.7B–£4.9B**), and Management FCF of **£3,860M** sits squarely within guidance (**£3.8B–£4.0B**), explicitly capturing lower H2 2026 Civil contract catch-ups after H1's £497M boost and the £150M–£200M supply-chain cash headwind.
- **Explicit Civil LTSA Cash-Flow Normalization:** Civil net LTSA balance growth (net of RRSA prepayments) contributed £1,079M (FY23), £691M (FY24), and £572M (FY25). We model LTSA net cash inflows dipping to **£380M in FY2026E** (elevated shop visits of ~1,510), expanding to **£820M in FY2027E** and **£940M in FY2028E** (inside management's £0.8B–£1.2B mid-term range as Time-on-Wing upgrades cut shop visits to ~1,360), and then **deliberately moderating to £680M (FY29E) and £440M (FY30E)**—representing just **7.2%** of FY30E Management FCF (vs. 84% in FY23 and 17.5% in FY25)—so our terminal DCF never extrapolates peak deferred-revenue inflows into perpetuity.
- **IFRS 16 Lease & SBC Discipline:** Under UK-adopted IFRS 16, right-of-use depreciation is added back in D&A; accordingly, we deduct ongoing **IFRS 16 capital lease payments (£235M–£255M/yr)** directly inside DCF UFCF AND include **£1,656M of IFRS 16 lease liabilities** inside Total Gross Debt (£4,311M, separated transparently from £2,655M financial unsecured debt). Share-Based Compensation (~0.50% of revenue, £119M–£175M/yr) remains strictly expensed in EBIT and UFCF.

---

## 3. WEIGHTED AVERAGE COST OF CAPITAL (GBP GROSS-CAPITALIZATION WACC)

To ensure exact currency consistency with Rolls-Royce's GBP IFRS cash flows, we construct a **GBP gross-capitalization WACC** (`E + D + P`, bounding weights within `[0%, 100%]` and excluding negative net-debt distortion):

| WACC Component | Value | Basis / Citation |
|---|---:|---|
| **Risk-Free Rate (`Rf`)** | **5.18%** | UK 10-Year Gilt Yield (Nov 2026, Trading Economics / BoE benchmark) |
| **Forward Equity Beta (`β`)** | **1.00** | Peer-blended forward beta (`[ASSUMPTION]`): tempers COVID-skewed 5Y raw beta (1.29) toward A&D peer median (0.94) reflecting S&P `A-` net cash balance sheet |
| **Equity Risk Premium (`ERP`)** | **4.60%** | Developed-market implied ERP (Damodaran 2026 benchmark `[ASSUMPTION]`) |
| **Cost of Equity (`Ke`)** | **9.78%** | `5.18% + 1.00 × 4.60%` |
| **Pre-Tax Cost of Debt (`Kd`)** | **6.03%** | UK 10Y Gilt `5.18%` + `85 bps` S&P `A-` GBP corporate spread `[ASSUMPTION]` |
| **UK Marginal Corporate Tax Rate** | **25.00%** | Enacted UK main statutory corporation tax rate |
| **After-Tax Cost of Debt** | **4.52%** | `6.03% × (1 − 25.00%)` |
| **Market Value of Equity (`E`)** | **£107,258.9M (96.14%)** | £13.10 × 8,187.7M fully diluted shares |
| **Total Gross Debt (`D`, incl. Leases)** | **£4,311.0M (3.86%)** | £2,655.0M financial unsecured debt + £1,656.0M IFRS 16 leases (H1 2026 Note 14) |
| **Preferred Stock (`P`)** | **£0.0M (0.00%)** | Zero preferred equity (NCI £29.0M deducted in equity bridge) |
| **GBP WACC (`DCF_WACC`)** | **9.58%** | `(96.14% × 9.78%) + (3.86% × 4.52%)` |

---

## 4. DISCOUNTED CASH FLOW (DCF) VALUATION

### 4.1 Explicit UFCF & Terminal Value Bridge (Base Case)

We discount explicit FY2026E–FY2030E UFCFs using the **mid-year convention** (`t = 0.5, 1.5, 2.5, 3.5, 4.5`) at `WACC = 9.58%`. Perpetuity Growth TV (`g = 3.00%`, strictly `<= 3.5%` and `< WACC`) is discounted consistently at mid-year `t = 4.5` (`(1 + WACC)^4.5`), while Exit Multiple TV (`18.0x FY30E EBITDA`) is discounted strictly at **end-of-year `t = 5.0`** (`(1 + WACC)^5.0`).

| DCF Valuation Bridge (GBP £M unless noted) | Perpetuity Growth (`g = 3.00%`) | Exit Multiple (`18.0x FY30E EBITDA`) |
|---|---:|---:|
| Sum of PV of Explicit UFCFs (FY26E–FY30E, mid-year) | £19,953.5M | £19,953.5M |
| Undiscounted Terminal Value | £92,431.4M | £161,196.7M |
| Discount Period (`t`) | `4.5` (mid-year perpetuity) | `5.0` (strict EOY exit) |
| **PV of Terminal Value** | **£61,241.0M** | **£102,004.7M** |
| **Implied Enterprise Value (EV)** | **£81,194.5M** | **£121,958.2M** |
| *Terminal Value % of EV (Diagnostic)* | *75.4%* | *83.6%* |
| *Implied Exit EV / FY30E EBITDA (EOY Equivalent)* | *10.8x* | *18.0x* |
| Less: Total Gross Debt (Financial £2,655M + IFRS 16 Leases £1,656M) | (£4,311.0M) | (£4,311.0M) |
| Less: Preferred Stock (£0M) & Non-Controlling Interest (£29M) | (£29.0M) | (£29.0M) |
| Plus: Cash & Cash Equivalents (H1 2026 BS) | £6,484.0M | £6,484.0M |
| Plus: Non-Operating Equity Investment (57.8% Rolls-Royce SMR Stake) | £732.0M | £732.0M |
| **Implied Equity Value (£M)** | **£84,070.5M** | **£124,834.2M** |
| Divided by: Fully Diluted Shares (Millions) | 8,187.7M | 8,187.7M |
| **Implied Share Price — LSE: `RR.L` (GBP £ / GBp)** | **£10.29 (1,029p)** | **£15.26 (1,526p)** |
| **Implied ADR Price — OTCMKTS: `RYCEY` (USD $)** | **$13.48** | **$20.00** |
| **Implied Upside / (Downside) vs. Current (£13.10 / $17.19)** | **-21.5%** | **+16.5%** |

*Diagnostic Disclosure on TV % of EV:* Perpetuity Terminal Value represents **75.4%** of implied EV, modestly above the 50%–70% mature-company benchmark (`validate_dcf.py` informational warning). We explicitly retain our fundamental GBP WACC (`9.58%`) and conservative terminal growth (`3.00%`) rather than artificially tuning parameters: elevated terminal value share is economically inherent to Rolls-Royce's long-duration propulsion lifecycle—where ~2,500 widebody engines on order, 2028+ Power Systems Series 4000 data-center deployments, AUKUS/GCAP defense ramps, and 2030+ SMR commercialization push steady-state cash harvest into the 2030s. Notably, the Perpetuity DCF implies an exit multiple of just **10.8x FY30E EBITDA**—a steep ~40% discount to the current A&D peer median (17.6x) and nearly half of Safran's 20.5x—explaining why we co-weight Exit Multiple DCF (35%) alongside Perpetuity DCF (25%).

### 4.2 5×5 Live DCF Sensitivity Matrices

**Table 4A — Perpetuity DCF Implied Share Price (GBP £/sh | USD $/ADR in parentheses):**

| WACC \ Terminal Growth (`g`) | 2.00% | 2.50% | **3.00% (Base)** | 3.50% | 4.00% |
|---|---:|---:|---:|---:|---:|
| **8.58% (-100 bps)** | £10.59 ($13.87) | £11.26 ($14.76) | £12.06 ($15.81) | £13.02 ($17.06) | £14.18 ($18.59) |
| **9.08% (-50 bps)** | £9.86 ($12.93) | £10.44 ($13.68) | £11.10 ($14.55) | £11.89 ($15.58) | £12.83 ($16.81) |
| **9.58% (Base WACC)** | £9.24 ($12.11) | £9.73 ($12.75) | **£10.29 ($13.48)** | £10.94 ($14.34) | £11.72 ($15.36) |
| **10.08% (+50 bps)** | £8.69 ($11.39) | £9.11 ($11.94) | £9.59 ($12.57) | £10.14 ($13.30) | £10.79 ($14.14) |
| **10.58% (+100 bps)** | £8.20 ($10.75) | £8.57 ($11.23) | £8.98 ($11.78) | £9.46 ($12.40) | £10.00 ($13.11) |

**Table 4B — Exit Multiple DCF Implied Share Price (GBP £/sh, Strict EOY `t = 5.0`):**

| WACC \ Exit EV/EBITDA | 14.0x | 16.0x | **18.0x (Base)** | 20.0x | 22.0x |
|---|---:|---:|---:|---:|---:|
| **8.58% (-100 bps)** | £13.00 | £14.45 | £15.90 | £17.35 | £18.80 |
| **9.08% (-50 bps)** | £12.75 | £14.16 | £15.58 | £17.00 | £18.41 |
| **9.58% (Base WACC)** | £12.49 | £13.88 | **£15.26** | £16.65 | £18.03 |
| **10.08% (+50 bps)** | £12.25 | £13.60 | £14.95 | £16.31 | £17.66 |
| **10.58% (+100 bps)** | £12.01 | £13.33 | £14.65 | £15.98 | £17.30 |

---

## 5. COMPARABLE COMPANY ANALYSIS (9 GLOBAL PEERS)

We benchmark Rolls-Royce against nine public aerospace propulsion, defense, and power-systems peers as of **2026-11-27** (`yfinance`, FX-normalized to USD millions):

| Company | Ticker | Mkt Cap ($M) | EV ($M) | LTM Rev ($M) | EBITDA Margin | EV / Rev | EV / EBITDA | Fwd P/E | 5Y Beta |
|---|---|---:|---:|---:|---:|---:|---:|---:|---:|
| GE Aerospace | `GE` | 334,744 | 345,758 | 52,576 | 22.1% | 6.6x | 29.8x | 34.8x | 1.41 |
| Safran SA | `SAF.PA` | 138,081 | 137,742 | 36,832 | 18.2% | 3.7x | 20.5x | 24.3x | 0.94 |
| RTX Corporation | `RTX` | 267,837 | 299,280 | 95,987 | 17.7% | 3.1x | 17.6x | 24.5x | 0.28 |
| MTU Aero Engines | `MTX.DE` | 20,451 | 22,302 | 10,449 | 15.0% | 2.1x | 14.2x | 16.7x | 0.85 |
| Melrose Industries | `MRO.L` | 8,265 | 10,605 | 4,905 | 17.1% | 2.2x | 12.6x | 11.3x | 0.89 |
| BAE Systems | `BA.L` | 74,233 | 82,393 | 38,509 | 12.8% | 2.1x | 16.7x | 20.2x | -0.06 |
| Howmet Aerospace | `HWM` | 86,455 | 90,569 | 9,731 | 31.4% | 9.3x | 29.6x | 32.7x | 1.29 |
| TransDigm Group | `TDG` | 64,161 | 96,815 | 10,557 | 50.7% | 9.2x | 18.1x | 21.0x | 0.95 |
| Cummins Inc. | `CMI` | 59,069 | 64,053 | 35,829 | 15.0% | 1.8x | 11.9x | 12.8x | 1.24 |
| **Maximum** | | — | — | — | **50.7%** | **9.3x** | **29.8x** | **34.8x** | **1.41** |
| **75th Percentile** | | — | — | — | **22.1%** | **6.6x** | **20.5x** | **24.5x** | **1.24** |
| **Peer Median** | | — | — | — | **17.7%** | **3.1x** | **17.6x** | **21.0x** | **0.94** |
| **25th Percentile** | | — | — | — | **15.0%** | **2.1x** | **14.2x** | **16.7x** | **0.85** |
| **Minimum** | | — | — | — | **12.8%** | **1.8x** | **11.9x** | **11.3x** | **-0.06** |
| **Rolls-Royce (FY26E)** | **`RYCEY`** | **140,588** | **137,778** | **31,168** | **24.5%** | **4.4x** | **18.0x** | **28.7x** | **1.00** |

*Source: `yfinance` closing prices & LTM data as of 2026-11-27; Rolls-Royce FY26E draft model estimates `[ASSUMPTION]`.*

**Comps-Implied Valuation (Live Peer Quartiles Applied to FY2027E Metrics):**
- **EV / FY2027E EBITDA (£6,548M):** Applying the live peer interquartile range (**14.2x / 17.6x / 20.5x**) + equity bridge implies **£11.73 – £14.46 – £16.74** per share (**$15.38 – $18.96 – $21.95** per ADR).
- **Forward P/E on FY2027E Underlying Diluted EPS (51.04p / £0.5104):** Applying the live peer interquartile range (**16.7x / 21.0x / 24.5x**) implies **£8.52 – £10.72 – £12.50** per share (**$11.17 – $14.05 – $16.39** per ADR).
- **Precedent M&A Cross-Check (0% Target Weight):** Due to the UK Government's permanent £1 Special Share (15% foreign ownership limit and nuclear propulsion veto), a hostile takeover of Rolls-Royce is legally precluded; accordingly, Precedent M&A carries **0% weight** in our standalone 12-month Price Target.

---

## 6. VALUATION RECONCILIATION, SCENARIOS & CATALYSTS

### 6.1 Blended 12-Month Price Target & Football Field Reconciliation

| Valuation Methodology | Low (£) | Base (£) | High (£) | Weight | Low ($ ADR) | Base ($ ADR) | High ($ ADR) |
|---|---:|---:|---:|---:|---:|---:|---:|
| DCF — Perpetuity Growth (`WACC 9.58%`, `g 3.00%`) | £9.11 | £10.29 | £11.89 | 25% | $11.94 | $13.48 | $15.58 |
| DCF — Exit Multiple (`18.0x FY30E EBITDA`, EOY `t=5.0`) | £13.60 | £15.26 | £17.00 | 35% | $17.83 | $20.00 | $22.28 |
| Trading Comps — EV / FY27E EBITDA (`14.2x/17.6x/20.5x`) | £11.73 | £14.46 | £16.74 | 30% | $15.38 | $18.96 | $21.95 |
| Trading Comps — Fwd P/E (`16.7x/21.0x/24.5x` FY27E EPS) | £8.52 | £10.72 | £12.50 | 10% | $11.17 | $14.05 | $16.39 |
| 52-Week Trading Range (Reference Only) | £9.90 | £13.10 | £15.86 | 0% | $13.75 | $17.19 | $21.27 |
| **Blended Implied Valuation (Unrounded Raw)** | **£11.41** | **£13.32** | **£15.19** | **100%** | **$14.96** | **$17.46** | **$19.92** |
| **Rounded 12-Month Price Target** | — | **£13.25 (1,325p)** | — | — | — | **$17.37** | — |

### 6.2 Scenario Analysis (Bear / Base / Bull Probability-Weighted Cross-Check)

| Scenario | Probability | FY25–30E Rev CAGR | FY30E EBIT Mgn | FY30E Mgmt FCF | Implied Value (£/sh) | Implied Value ($/ADR) | Implied Return |
|---|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (`Case 1`)** | 25% | 7.5% | 18.7% | £4,071M | £9.71 (971p) | $12.73 | -25.9% |
| **Base Case (`Case 2`)** | 50% | 11.7% | 21.6% | £6,121M | £13.32 (1,332p) | $17.46 | +1.7% |
| **Bull Case (`Case 3`)** | 25% | 14.4% | 23.9% | £7,874M | £16.54 (1,654p) | $21.68 | +26.3% |
| **Prob.-Weighted Expected Value** | **100%** | — | — | — | **£13.22 (1,322p)** | **$17.33** | **+0.9%** |

### 6.3 Upcoming Catalysts & Key Risks to Target
- **25 February 2027 (Primary Catalyst):** FY2026 Full Year Results, completion of the £1.5B interim buyback, and **formal revision of 2028/2030 mid-term profit and FCF targets**—a target lift to >£6.2B EBIT and >£5.8B FCF could trigger an upgrade to BUY.
- **H1 2027:** Finalization of the multi-year hyperscaler backup engine framework agreement (to 2031) and announcement of the first UK Rolls-Royce SMR factory site.
- **2027 Entry into Service & Certification Milestones:** Airbus A350F freighter entry into service (Trent XWB-97 exclusive), Trent XWB-97 durability certification (end-2027), and Istanbul Turkish Technic MRO center launch (end-2027).
- **Key Upside Risks to HOLD:** Faster UK Gilt yield normalization toward 4.0%–4.25% (each -50 bps WACC adds ~£0.80–£1.10/sh), multi-GW European SMR FIDs re-rating Rolls-Royce SMR well above its £732M book mark, or sustained >25% Power Systems margins.
- **Key Downside Risks to HOLD:** Post-catch-up Civil Aerospace margin fade below 21%, widebody EFH deceleration from global recession or fuel shocks, or hyperscaler AI capex digestion slowing Power Systems orders.
