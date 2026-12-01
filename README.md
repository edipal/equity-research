# Equity Research AI Harness for Google Antigravity

An institutional-grade **Google Antigravity** AI harness — plus a verified **222-company initiating coverage library** and a **deterministic 3-pillar accuracy validation engine** — for public equity research, financial modeling, sector & competitive analysis, and ongoing coverage management.

This repository started from [`anthropics/financial-services`](https://github.com/anthropics/financial-services) (`@3e32c22`, Apache-2.0) and has been substantially re-architected, hardened, and expanded for Google Antigravity and standalone public-equity workflows.

---

## How This Repo Differs from `anthropics/financial-services`

While the initial 18 skill blueprints and 3 specialist agent patterns were extracted from `anthropics/financial-services@3e32c22`, this repository is no longer a simple port. Below is what changed and what was built from scratch:

| Dimension | `anthropics/financial-services` (`@3e32c22`) | `edipal/equity-research` (This Repo) |
|---|---|---|
| **Target Platform** | Claude Cowork plugins, Claude Code marketplace, Claude Managed Agents (`agent.yaml`), and Microsoft 365 add-in tooling | Native **Google Antigravity** workspace (`AGENTS.md`, trigger-scoped `.agents/rules/`, `.agents/skills/`, `.agents/agents/`) — zero manual plugin install |
| **Domain Scope** | Broad multi-vertical FSI suite (IB, PE, equity research, fund admin, GL recon, KYC/ops, wealth advisory, partner plugins) | Focused, end-to-end **public equity research** harness (equity research + core financial modeling + public-equity unit economics) |
| **Agents & Orchestration** | 10 vertical/ops agents; no dedicated equity-coverage lead coordinator; separate plugin-bundled skill copies | **4 tightly integrated agents** sharing one canonical skill tree, including an original **`equity-analyst`** lead coordinator, single-revision post-earnings flow (`model-update` → `audit-xls` → note), and interactive/subagent review checkpoints |
| **Rules & Guardrails** | Plugin hooks & per-skill prompts; no always-on trigger-scoped rule layer | **3 modular trigger-scoped rules** (`always_on` research integrity & anti-prompt-injection, `model_decision` financial modeling standards, `glob` output standards) |
| **Data Sources** | Centered on paid institutional MCP connectors (`financial-analysis/.mcp.json`, LSEG, S&P Global) | **Free public-data-first** (SEC EDGAR XBRL, official filings/releases, `yfinance`) with institutional MCP connectors strictly opt-in ([`docs/data-sources.md`](docs/data-sources.md)) |
| **Modeling & Valuation Rigor** | Baseline DCF (`Net Debt / EV` WACC weights), template-first 3-statement, PE-oriented unit economics, Office JS/GUI authoring | **Institutional methodology fixes**: 3-tranche gross-debt WACC (`E+D+P`), mid-year UFCF & perpetuity TV vs. EOY exit-multiple discounting, strict GAAP SBC expensing, ASC 740 NOL/DTA & ASC 842 lease guards, sector-specific methodologies (banks/insurers/HoldCos/Up-C), scratch-build 3-statement, public-equity unit economics |
| **Deliverable Authoring** | Claude / Cowork / Office JS GUI workflows | **Programmatic Python pipeline** (`openpyxl`, `python-docx`, `python-pptx`, `matplotlib`, `seaborn`, `pypdf`) + headless LibreOffice PDF/PNG visual verification |
| **Formula & Accuracy QA** | Basic `validate_dcf.py`; no LibreOffice recalculator, no OOXML safety scanner, no ground-truth verifier | **Full deterministic QA stack**: `recalc_xlsx.py` + `xlsx_scan.py` (non-destructive audit, What-If Data Table & lossy-feature guardrails), `build_dcf_skeleton.py`, hardened `validate_dcf.py`, `validate_harness.py`, and **3-pillar `verify_coverage.py`** (live SEC EDGAR XBRL + market data + cross-artifact/accounting invariants) |
| **Automated Tests & CI** | Plugin manifest/secret checks | **180 automated `unittest` & real-LibreOffice integration tests** (`131` harness/Excel + `49` coverage-verifier) enforced non-skipping in GitHub Actions CI |
| **Research Deliverables** | None (templates & prompts only) | **222 public companies** of full initiating coverage drafts (`222` `.xlsx` models, `222` `.docx`/`.pdf` reports, `222` `thesis.md`, `4,740` charts) |

### Summary of Key Additions & Upgrades

1. **Native Antigravity Architecture & Lead Agent:** Consolidated upstream commands and skills into 18 auto-discovered skills/slash commands under `.agents/skills/`, added 3 trigger-scoped rules under `.agents/rules/`, created the original **`equity-analyst`** lead coverage agent, and fixed post-earnings agent sequencing so models are updated and audited *before* notes are drafted.
2. **Deterministic 3-Pillar Coverage Accuracy Engine (`scripts/verify_coverage.py` + `scripts/validators/`):** Newly built verification engine that checks every coverage package against (1) **SEC EDGAR XBRL** (`us-gaap` + `ifrs-full`, predecessor-CIK allowlists, ASC 205-20 recasts, split history, live EDGAR integrity) and non-SEC `yfinance` ground truth, (2) **live market data** (prices, 52W ranges, FX, ADR parity, risk-free rates), and (3) **cross-artifact consistency & accounting invariants** across `.xlsx`, `.md`, and `.docx` files. Supports reproducible `--offline` mode (`UNVERIFIED` exit `2`, never silent pass) and an international/financial/post-reorg issuer registry (`scripts/validators/registry.py`).
3. **OOXML Safety, Headless LibreOffice QA & DCF Skeletons (`scripts/recalc_xlsx.py`, `scripts/xlsx_scan.py`, `build_dcf_skeleton.py`):** Low-memory `read_only=True` OOXML scanner that flags formula errors, uncached formulas, Excel What-If Data Tables, and LibreOffice-lossy features (`charts`, `pivot_tables`, `vba_macros`, `sparklines`, etc.); non-destructive recalculation by default with fail-closed write protection and `--strip-data-tables --output` throwaway evaluation; plus a programmatic Bear/Base/Bull DCF workbook generator using live `SUMPRODUCT` 5×5 sensitivity grids instead of volatile Data Tables.
4. **Institutional Financial Modeling, GAAP & Research Integrity Fixes:** Corrected WACC capitalization weights, mid-year vs. end-of-year discounting, terminal growth caps (`≤ 3.5%` / nominal GDP), TSM/if-converted share counts, GAAP SBC expensing in EBIT & UFCF, ASC 740 NOL/DTA & full equity roll-forwards, strict pre-print consensus rules (prohibiting post-print Yahoo Finance or unverified whisper numbers), mandatory `[UNSOURCED]` / `[ASSUMPTION]` tagging, and drafts-only disclaimers (`DRAFT — FOR INTERNAL ANALYST REVIEW ONLY`). Full per-file provenance and modifications are tracked in [`NOTICE`](NOTICE).
5. **Pre-Built 222-Company Initiating Coverage Library (`research/companies/`):** Complete institutional draft packages across the Current Portfolio, A-Tier Watchlist, and B-Tier Watchlist (US and international issuers), including sector-appropriate methodologies for regulated banks, managed care, HoldCos, REITs, retail (ASC 842), and Up-C structures.

---

## Quickstart

1. **Open this repository in Google Antigravity** (App, CLI `agy`, or IDE extension). Antigravity automatically discovers `AGENTS.md`, `.agents/rules/`, `.agents/skills/`, and `.agents/agents/` — no manual installation required.
2. *(Optional)* **Install Python dependencies** for Excel modeling, charts, Word/PowerPoint assembly, and coverage verification:
   ```bash
   python3 -m venv .venv
   source .venv/bin/activate
   pip install -r requirements.txt
   ```
3. *(Optional)* **Set your SEC EDGAR User-Agent** (required by SEC fair-access policy for live EDGAR verification) and/or configure institutional MCP connectors (FactSet, S&P Global, Daloopa, LSEG, etc.) — see [`docs/data-sources.md`](docs/data-sources.md):
   ```bash
   export SEC_EDGAR_USER_AGENT="YourName your.email@example.com"
   ```
   The harness works out of the box with free public sources (SEC EDGAR, earnings releases, `yfinance`, web research, and local/Drive files).
4. **Start researching** by typing a natural prompt or invoking any skill directly as a slash command (e.g., `/sector-overview AI networking`, `/competitive-analysis Cloud Observability`, `/dcf-model MSFT`, `/earnings-analysis NVDA Q3 FY26`), or switch to a specialist agent via `/agents` (or `agy --agent equity-analyst`).

---

## Harness Architecture

```text
equity-research/
├── AGENTS.md                        # Always-on workspace operating guide & canonical file naming
├── .agents/
│   ├── rules/                       # Modular Antigravity rules (trigger-scoped)
│   │   ├── research-integrity.md    # always_on: anti-prompt-injection, citations, drafts-only, verify gate
│   │   ├── financial-modeling.md    # model_decision: Excel formulas, palette, QA gates
│   │   └── research-outputs.md      # glob (research/**/*): directory & formatting standards
│   ├── agents/                      # 4 custom agents (primary or background subagents)
│   │   ├── equity-analyst.md        # Lead coverage analyst & subagent coordinator (original)
│   │   ├── earnings-reviewer.md     # End-to-end post-earnings print & model reviewer
│   │   ├── market-researcher.md     # Sector primer, competitive landscape, comps & ideas
│   │   └── model-builder.md         # Scratch 3-statement, DCF, comps & unit economics builder
│   └── skills/                      # 18 skills (auto-discovered + /<name> slash commands)
├── config/
│   └── mcp_config.example.json      # Opt-in institutional MCP connector template (illustrative)
├── docs/
│   └── data-sources.md              # Public filings (SEC EDGAR) & optional MCP setup
├── scripts/
│   ├── verify_coverage.py           # 3-pillar deterministic coverage accuracy verification CLI
│   ├── validators/                  # SEC XBRL, yfinance market, cross-artifact & issuer registry engine
│   ├── recalc_xlsx.py               # LibreOffice Excel formula recalculation & error scan
│   ├── xlsx_scan.py                 # Shared low-memory read_only=True OOXML & formula scanner
│   └── validate_harness.py          # Automated Antigravity harness schema validator
├── tests/
│   ├── test_scripts.py              # 131 harness, OOXML, LibreOffice & DCF integration tests
│   └── test_verify_coverage.py      # 49 deterministic coverage-validator & regression tests
└── research/                        # 222-company initiating coverage library & audit reports
    ├── companies/<TICKER>/          # Per-company thesis, .xlsx model, .md/.docx/.pdf reports, charts, data
    ├── _audit/                      # Machine-readable & Markdown coverage accuracy audit reports
    ├── Portfolio_Master_Summary_2026-11-28.md
    └── A_Tier_Master_Summary_2026-11-28.md
```

---

## Coverage Library (`research/`)

All coverage deliverables are staged strictly as **`DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)`**.

- **Universe:** **222 public companies** under `research/companies/` (`14` Current Portfolio holdings including `MA`, `47` additional A-Tier Watchlist names, and `161` B-Tier Watchlist names across US and international markets).
- **Scale & Verification:** **222** integrated `.xlsx` financial models (~**315,825** live formulas, `0` formula errors, `0` uncached formulas, `222/222` `validate_dcf.py` PASS), **222** `.docx` & `.pdf` initiation reports (**7,313** rendered PDF pages), **222** living `thesis.md` files, and **4,740** 300-DPI PNG charts.
- **Summaries & Audits:** See [`research/Portfolio_Master_Summary_2026-11-28.md`](research/Portfolio_Master_Summary_2026-11-28.md), [`research/A_Tier_Master_Summary_2026-11-28.md`](research/A_Tier_Master_Summary_2026-11-28.md), [`research/README.md`](research/README.md), and [`research/_audit/accuracy_audit_2026-11-29.md`](research/_audit/accuracy_audit_2026-11-29.md).

---

## Included Skills & Slash Commands (18)

Every folder in `.agents/skills/` is both **semantically discovered** by Antigravity and directly callable via `/<skill-name>` (grouped identically to [`AGENTS.md`](AGENTS.md)):

### Single-Name Coverage & Earnings (7)
| Slash Command | Purpose |
|---|---|
| `/initiating-coverage` | 5-task institutional initiation draft workflow (company research, 5-tab model, 4-tab valuation, charts where disclosed, DOCX report assembly) with templates and quality checklists |
| `/earnings-preview` | Pre-earnings setup with verified consensus benchmarks, KPIs to watch, and bull/base/bear stock reaction scenarios |
| `/earnings-analysis` | Fast-turnaround post-earnings update draft (timeliness check, strict pre-print consensus variance, call read, revised estimates, thesis impact) |
| `/model-update` | Roll an existing coverage model forward with new quarterly actuals, guidance, and assumption changes |
| `/thesis-tracker` | Maintain a living investment thesis with pillars, bull/base/bear cases, and disconfirming evidence checks |
| `/catalyst-calendar` | Track upcoming earnings dates (`Confirmed` / `Projected [ASSUMPTION]`), investor days, launches, regulatory milestones, and macro prints |
| `/morning-note` | Concise 7am-style morning meeting draft summarizing overnight developments and actionable ideas |

### Sector, Competitive & Idea Sourcing (3)
| Slash Command | Purpose |
|---|---|
| `/sector-overview` | Comprehensive industry primer (market sizing, value chain, structural drivers, and thematic trends) |
| `/competitive-analysis` | Competitive landscape reports & decks, positioning matrices, competitor deep-dives, and moat synthesis |
| `/idea-generation` | Quantitative stock screens (SEC EDGAR XBRL, `yfinance`, Form 4, FINRA short interest) and thematic sweeps (`5–10` candidates) |

### Valuation, Modeling & Unit Economics (4)
| Slash Command | Purpose |
|---|---|
| `/comps-analysis` | Comparable company trading multiples (full EV, LTM/NTM calendarized `EV/Rev`, `EV/EBITDA`, `P/E`, `"NM"` guards) with Max/75th/Median/25th/Min statistics |
| `/dcf-model` | Institutional 2-sheet DCF model (gross-capitalization `E + D + P` WACC, Bear/Base/Bull `INDEX` blocks, mid-year FCF & `N - 0.5` perpetuity TV, end-of-year exit-multiple TV, `IF(WACC<=g,"NM",...)` `SUMPRODUCT` 5×5 live sensitivities) + `build_dcf_skeleton.py` & `validate_dcf.py` |
| `/three-statement-model` | Scratch-built or template-populated integrated Income Statement, Balance Sheet, and Cash Flow model (ASC 740 NOL/DTA, revolver sweep, equity roll-forwards) |
| `/unit-economics` | Public-equity & SaaS recurring-revenue unit economics (ARR/billings bridge, cohorts/proxies, lagged CAC, NDR/GRR, LTV/CAC, Rule of 40) |

### Quality Assurance & Deliverable Authoring (4)
| Slash Command | Purpose |
|---|---|
| `/audit-xls` | Read-only spreadsheet & model audit (non-destructive `recalc_xlsx.py` default / `--check-only`, balance checks, cash tie-out, hardcode detection) |
| `/clean-data-xls` | Clean and normalize raw spreadsheet exports (text-stored numbers, mixed dates, duplicates, errors) |
| `/xlsx-author` | Programmatic institutional `.xlsx` creation via `openpyxl` + automated LibreOffice formula verification |
| `/pptx-author` | Programmatic `.pptx` research & pitch deck creation via `python-pptx` + visual PDF/PNG verification |

### Upstream Slash-Command Mapping (`anthropics/financial-services`)
If you are migrating from Anthropic's upstream Claude plugin commands, use the Antigravity skill equivalents:

| Upstream Command | Antigravity Slash Command |
|---|---|
| `/earnings` | `/earnings-analysis` |
| `/dcf` | `/dcf-model` |
| `/comps` | `/comps-analysis` |
| `/initiate` | `/initiating-coverage` |
| `/3-statement-model` | `/three-statement-model` |
| `/debug-model` | `/audit-xls` |
| `/screen` | `/idea-generation` |
| `/sector` | `/sector-overview` |
| `/thesis` | `/thesis-tracker` |
| `/catalysts` | `/catalyst-calendar` |

---

## Custom Agents (4)

Select any agent as your primary session agent (`/agents` in CLI, `agy --agent <name>`, or in the Antigravity App) or let the main agent delegate tracks in parallel:

- **`equity-analyst`** — Lead equity analyst for initiating coverage, thesis tracking, catalyst monitoring, and coordinating subagents *(original to this repo)*.
- **`earnings-reviewer`** — End-to-end earnings cycle processor (variance read → `model-update` → `audit-xls` → `earnings-analysis` / `morning-note` → `thesis-tracker`).
- **`market-researcher`** — Sector & thematic researcher (`sector-overview` → `competitive-analysis` → `comps-analysis` → `idea-generation` shortlisting `3–5` high-conviction ideas from `5–10` candidates → optional `pptx-author`).
- **`model-builder`** — Institutional modeler (`three-statement-model`, `dcf-model`, `comps-analysis`, `unit-economics`, `xlsx-author` → `audit-xls`, with human review checkpoint).

---

## Validation, Accuracy Auditing & Maintenance

Run the built-in harness validator after editing any rule, skill, or custom agent:

```bash
python3 scripts/validate_harness.py
```

Run the 3-pillar deterministic coverage accuracy verifier against live SEC EDGAR + market data (or offline for local historical/consistency checks):

```bash
# Live 3-pillar verification for one ticker (requires SEC_EDGAR_USER_AGENT):
python3 scripts/verify_coverage.py --ticker MSFT

# Live verification across all covered companies:
python3 scripts/verify_coverage.py --all

# Offline SEC-filer historical + cross-artifact consistency check (no network):
python3 scripts/verify_coverage.py --ticker MSFT --pillars historical,consistency --offline
```

Recalculate and audit Excel models for formula errors (`recalc_xlsx.py` is **non-destructive by default** / `--check-only`; pass `--in-place` on newly Python-generated `.xlsx` files or `--output <PATH>` to write recalculated cached values to disk before running `validate_dcf.py`):

```bash
# Non-destructive read-only audit of an untouched workbook:
python3 scripts/recalc_xlsx.py research/companies/MSFT/models/MSFT_Financial_Model_2026-11-28.xlsx

# Recalculate a newly openpyxl-generated workbook in place so cached values are populated on disk:
python3 scripts/recalc_xlsx.py research/companies/MSFT/models/MSFT_Financial_Model_2026-11-28.xlsx 30 --in-place
python3 .agents/skills/dcf-model/scripts/validate_dcf.py research/companies/MSFT/models/MSFT_Financial_Model_2026-11-28.xlsx
```

Run the automated test suite (`180` tests across harness, OOXML, real LibreOffice recalculation, DCF validation, and coverage verification):

```bash
python3 -m unittest discover -s tests -v
```

---

## License & Attribution

Licensed under the **Apache License 2.0** (see [`LICENSE`](LICENSE) and [`NOTICE`](NOTICE)). Originally adapted from [`anthropics/financial-services`](https://github.com/anthropics/financial-services) (`@3e32c22`) and substantially expanded for Google Antigravity, deterministic financial verification, and public equity coverage.