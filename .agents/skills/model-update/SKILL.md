---
name: model-update
description: Update financial models with new data — quarterly earnings, management guidance, macro changes, or revised assumptions. Adjusts estimates, recalculates valuation, and flags material changes. Use after earnings, guidance updates, or when assumptions need refreshing. Triggers on "update model", "plug earnings", "refresh estimates", "update numbers for [company]", "new guidance", or "revise estimates".
---

<!-- Derived from anthropics/financial-services@3e32c22 (plugins/vertical-plugins/equity-research/skills/model-update/SKILL.md), Apache-2.0; modified for Google Antigravity. -->

# Model Update

## Workflow

### Step 1: Identify What Changed

Determine the update trigger:
- **Earnings release**: New quarterly actuals to plug in
- **Guidance change**: Company updated forward outlook
- **Estimate revision**: Analyst changing assumptions based on new data
- **Macro update**: Interest rates, FX, commodity prices changed
- **Event-driven**: M&A, restructuring, new product, management change

### Step 2: Plug New Data

#### After Earnings
Update the model with reported actuals:

| Line Item | Prior Estimate | Actual | Delta | Notes |
|-----------|---------------|--------|-------|-------|
| Revenue | | | | |
| Gross Margin | | | | |
| Operating Expenses | | | | |
| EBITDA | | | | |
| EPS | | | | |
| [Key metric 1] | | | | |
| [Key metric 2] | | | | |

**Segment Detail** (if applicable):
- Update each segment's revenue and margin
- Note any segment mix shifts

**Balance Sheet / Cash Flow Updates**:
- Cash and debt balances
- Share count (buybacks, dilution)
- Capex actual vs. estimate
- Working capital changes

### Step 3: Revise Forward Estimates

Based on the new data, adjust forward estimates:

| | Old FY Est | New FY Est | Change | Old Next FY | New Next FY | Change |
|---|-----------|-----------|--------|------------|------------|--------|
| Revenue | | | | | | |
| EBITDA | | | | | | |
| EPS | | | | | | |

**Key Assumption Changes:**
- What assumptions are you changing and why?
- Revenue growth rate: old → new (reason)
- Margin assumption: old → new (reason)
- Any new items (restructuring charges, one-time gains, etc.)

### Step 4: Valuation Impact

Recalculate valuation with updated estimates:

| Valuation Method | Prior | Updated | Change |
|-----------------|-------|---------|--------|
| DCF fair value | | | |
| P/E (NTM EPS × target multiple) | | | |
| EV/EBITDA (NTM EBITDA × target multiple) | | | |
| **Price Target** | | | |

### Step 5: Summary & Action

**Estimate Change Summary:**
- One paragraph: what changed, why, and what it means for the stock
- Is this a thesis-changing event or noise?

**Rating / Price Target:**
- Maintain or change rating?
- New price target (if changed) with methodology
- Upside/downside to current price

### Step 6: Output

- **Excel Feature Preservation Warning (`openpyxl` & LibreOffice):** Loading and saving an existing analyst workbook with `openpyxl` (and any subsequent LibreOffice re-export) can strip or alter Excel-only features — including **charts, pivot tables, slicers/timelines, shapes/text boxes/images, form/ActiveX controls, sparklines, VBA macros (`.xlsm`), What-If data tables, and newer-Excel conditional formatting**. Before editing an existing workbook, inspect it with read-only `python3 scripts/recalc_xlsx.py <original.xlsx>` (`--check-only`), which reports `lossy_features`, `data_tables`, `data_table_values_unverified`, and `lossy_features_inspected` without modifying the file. Never overwrite the prior-quarter source workbook:
  - **Interactive mode:** If `lossy_features` or `data_tables` are non-empty **or `lossy_features_inspected` is `false`** (e.g., legacy `.xls` or `.ods` inputs that cannot be pre-inspected), **pause and ask the user before modifying**.
  - **Subagent mode (e.g., delegated via `invoke_subagent` inside `earnings-reviewer`):** Do **not** stall waiting for interactive input. Leave the original source workbook 100% untouched, save the updated model to a new versioned canonical copy following the recalculation rules below, and prominently list the untouched source path plus any `data_tables` / stripped or uninspected `lossy_features` (`lossy_feature_details` / `lossy_features_inspected: false`) in the final handoff summary.
- **Updated Excel model (cached canonical file on disk):** Never overwrite the prior-quarter source workbook and **never leave an uncached `openpyxl` file at the canonical filename** `research/companies/<TICKER>/models/<TICKER>_Model_YYYY-MM-DD.xlsx` (except when native What-If data tables must be preserved for Microsoft Excel recalculation per Option 3):
  1. *Clean copy (`lossy_features_inspected: true`, zero `lossy_features`, zero `data_tables`):* Save to the canonical versioned path and recalculate with `--in-place`:
     `python3 scripts/recalc_xlsx.py research/companies/<TICKER>/models/<TICKER>_Model_YYYY-MM-DD.xlsx 30 --in-place`
  2. *Non-data-table `lossy_features` (charts, `customXml/`, shapes, etc., when `data_tables` is empty — or when staging is preferred):* Write the uncached `openpyxl` output to a temporary staging file (e.g., `/tmp/<TICKER>_Model_YYYY-MM-DD_staged.xlsx`), write the LibreOffice-recalculated output **directly to the canonical versioned path** via `--output`:
     `python3 scripts/recalc_xlsx.py /tmp/<TICKER>_Model_YYYY-MM-DD_staged.xlsx 30 --output research/companies/<TICKER>/models/<TICKER>_Model_YYYY-MM-DD.xlsx`
     and delete the temporary staging file.
  3. *Excel What-If Data Tables (`data_tables` non-empty):* `scripts/recalc_xlsx.py` refuses **both `--in-place` and plain `--output`** because LibreOffice converts `<f t="dataTable">` to Calc-only `TABLE(...)` formulas (unreadable by Excel) and miscalculates indirect chains to flat base values. **Preferred:** replace the What-If data table(s) in the new versioned copy with explicit live formulas (e.g., horizon-independent `SUMPRODUCT` DCF sensitivity formulas per `dcf-model`) and then recalculate via Option 1 or Option 2. **If native What-If data tables must be preserved:**
     - Keep the `openpyxl`-saved versioned copy (`research/companies/<TICKER>/models/<TICKER>_Model_YYYY-MM-DD.xlsx`) as the **canonical Excel workbook** with native What-If data tables intact (never overwriting the prior-quarter workbook, and never running `--in-place` or plain `--output` on it).
     - Run a throwaway LibreOffice recalculation with data-table cells blanked:
       `python3 scripts/recalc_xlsx.py research/companies/<TICKER>/models/<TICKER>_Model_YYYY-MM-DD.xlsx 30 --strip-data-tables --output /tmp/<TICKER>_Model_YYYY-MM-DD_audit.xlsx`
     - Run `python3 .agents/skills/dcf-model/scripts/validate_dcf.py /tmp/<TICKER>_Model_YYYY-MM-DD_audit.xlsx` (when a `DCF` tab is present) and read **every non-sensitivity financial metric** (Revenue, EBITDA, EBIT, EPS, FCF, WACC, EV, Implied Share Price) strictly from `/tmp/<TICKER>_Model_YYYY-MM-DD_audit.xlsx` so the drafted note ties 100% to the updated model.
     - Tag any changed What-If sensitivity grid `[UNVERIFIED — REQUIRES EXCEL RECALC]` (or cite unchanged grids only from the untouched prior Excel-cached file), delete `/tmp/<TICKER>_Model_YYYY-MM-DD_audit.xlsx` after drafting, and note prominently in the handoff (including in Subagent Mode) that the canonical model file preserves native What-If data tables and must be opened/saved in Microsoft Excel to populate cached values.
  Then confirm exit `0` (`"status": "success"`, `uncached_formulas: 0` on the recalculated canonical file or throwaway `--strip-data-tables` audit copy), run `python3 .agents/skills/dcf-model/scripts/validate_dcf.py` on that recalculated file whenever a `DCF` tab is present, and read all note/summary metrics strictly from it (never quoting unverified What-If data-table cells as recalculated). *(For read-only audits of untouched existing workbooks without `openpyxl` edits, use the default non-destructive `python3 scripts/recalc_xlsx.py <file.xlsx>` / `--check-only`.)*
- Estimate change summary & updated price target derivation (`DRAFT — FOR INTERNAL ANALYST REVIEW ONLY`): `research/companies/<TICKER>/notes/<TICKER>_Model_Update_YYYY-MM-DD.md` (markdown or Word)

## Important Notes

- Always reconcile your estimates to the company's reported figures before projecting forward
- Always inspect existing workbooks for Excel-only features (`lossy_features`, `data_tables`, and `lossy_features_inspected`) first and never overwrite the original file — in interactive mode ask the user before modifying when `lossy_features`/`data_tables` are non-empty or `lossy_features_inspected` is `false`; in subagent mode proceed on a new versioned canonical copy (never routing `data_tables` through `--in-place` or plain `--output`; use `--strip-data-tables --output /tmp/<name>_audit.xlsx` when native tables must be preserved) and surface all untouched-source / `data_tables` / `lossy_features` details prominently in the handoff
- Note any non-recurring items and whether your estimates are GAAP or adjusted
- Track your estimate revision history — it shows your analytical progression
- If the quarter was noisy, separate signal from noise in your estimate changes
- Check consensus after updating — how do your revised estimates compare to the Street?
- Share count matters — dilution from stock comp, converts, or buybacks can materially affect EPS
