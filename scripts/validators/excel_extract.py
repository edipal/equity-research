"""Single-pass Excel financial model extractor built on scripts/xlsx_scan.py."""

from __future__ import annotations

import math
import re
import sys
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path
from typing import Any

# Ensure scripts/ is importable for xlsx_scan reuse
_SCRIPTS_DIR = str(Path(__file__).resolve().parent.parent)
if _SCRIPTS_DIR not in sys.path:
    sys.path.insert(0, _SCRIPTS_DIR)

from xlsx_scan import (  # noqa: E402
    WorkbookLoadError,
    extract_formula_text,
    inspect_workbook_xml,
    scan_workbook_formulas,
)

VAL_SUMMARY_ALIASES = (
    "Valuation Summary",
    "Executive Summary",
    "Cover & Summary",
    "Summary",
    "Valuation",
)
WACC_ALIASES = ("WACC", "DCF")
DCF_ALIASES = ("DCF", "DCF Model", "DCF Valuation")
IS_ALIASES = ("Income Statement", "P&L", "Statements of Income", "Consolidated Income Statement")
BS_ALIASES = ("Balance Sheet", "Consolidated Balance Sheet")
CF_ALIASES = ("Cash Flow Statement", "Cash Flows", "Statement of Cash Flows")

# Strict period token detection (e.g., FY2024, FY24A, 2025A, FY2026E, LTM Q3 26A, 9M 2026)
PERIOD_TOKEN_RE = re.compile(
    r"^(?:"
    r"(?:FY\s*)?(?:20[1-4]\d|\d{2})\s*/\s*(?:20[1-4]\d|\d{2})\s*[AEFP]?(?:\s*\([^)]*\))?"
    r"|(?:FY\s*)?(?:20[1-4]\d|\d{2})\s*[AEFP]?(?:\s*\([^)]*\))?"
    r"|FY\s*20[1-4]\d\s*[AEFP]?"
    r"|FY\s*\d{2}\s*[AEFP]"
    r"|LTM(?:\s+.*)?"
    r"|TTM(?:\s+.*)?"
    r"|Q[1-4]\s*(?:FY)?\s*(?:20[1-4]\d|\d{2})\s*[AE]?"
    r"|(?:9M|6M|H1|H2)\s*(?:FY)?\s*(?:20[1-4]\d|\d{2})\s*[AE]?"
    r")$",
    re.IGNORECASE,
)

FY_YEAR_RE = re.compile(
    r"(?:^|\b)(?:FY\s*)?(20[1-4]\d|\d{2})(?:\s*([AEFP]))?(?:\b|$)",
    re.IGNORECASE,
)
LTM_RE = re.compile(r"\b(?:LTM|TTM|NTM|9M|6M|H1|H2|Q[1-4])\b", re.IGNORECASE)
PROJ_SUFFIX_RE = re.compile(r"(?:20[1-4]\d|\d{2})\s*[EFP]\b|\b(?:EST|PROJ|FORECAST)\b", re.IGNORECASE)
ACTUAL_SUFFIX_RE = re.compile(r"(?:20[1-4]\d|\d{2})\s*A\b|\bACTUAL\b", re.IGNORECASE)

# Word-boundary currency detection (avoids matching "CAD" inside "MERCADOLIBRE")
CURRENCY_UNIT_PATTERNS: list[tuple[re.Pattern[str], str]] = [
    (re.compile(r"(?:NT\$|\bTWD\b|\bNTD\b)", re.IGNORECASE), "TWD"),
    (re.compile(r"(?:\bMNOK\b|\bNOK\b(?:\s*(?:M|MILLIONS?|BN?|IN))?)", re.IGNORECASE), "NOK"),
    (re.compile(r"(?:\bJPY\b|¥\s*[MBT]|¥\s*MILLIONS?|\bYEN\b)", re.IGNORECASE), "JPY"),
    (re.compile(r"(?:\bCAD\b|C\$\s*[MB]|CA\$)", re.IGNORECASE), "CAD"),
    (re.compile(r"(?:\bEUR\b|€\s*[MB]|€\s*MILLIONS?|\bEUROS?\b)", re.IGNORECASE), "EUR"),
    (re.compile(r"(?:\bGBP\b|£\s*[MB])", re.IGNORECASE), "GBP"),
    (re.compile(r"(?:\bUSD\b|\$\s*[MB]\b|\$\s*MILLIONS?|\bUS\$\b|\bIN\s+MILLIONS\b)", re.IGNORECASE), "USD"),
]

# Per-row adjusted / non-statutory basis pattern (excludes "split-adjusted")
ADJUSTED_BASIS_RE = re.compile(
    r"(?<!split[\s-])\b(?:adjusted|non[\s-]?gaap|non[\s-]?ifrs|core\s+(?:diluted\s+)?(?:operating|eps|net|ebit)|recast|pro[\s-]forma)\b",
    re.IGNORECASE,
)
# Statement-level primary non-statutory banner pattern (e.g., "ADJUSTED INCOME STATEMENT", "NON-GAAP P&L")
PRIMARY_ADJUSTED_BANNER_RE = re.compile(
    r"\b(?:"
    r"(?:adjusted|non[\s-]?gaap|non[\s-]?ifrs)\s+(?:consolidated\s+)?(?:income\s+statement|statement\s+of\s+(?:operations|income|earnings)|p&l|profit\s+(?:and|&)\s+loss)"
    r"|primary\s+(?:operating\s+)?basis\s*:\s*[^|\n]*\b(?:adjusted|non[\s-]?gaap|non[\s-]?ifrs)\b"
    r")\b",
    re.IGNORECASE,
)
# Phrases indicating the statement's primary basis IS statutory GAAP/IFRS with a separate Non-GAAP memo/reconciliation
STATUTORY_WITH_MEMO_BANNER_RE = re.compile(
    r"(?:\b(?:u\.?s\.?\s+)?gaap\s*(?:&|\+|and|primary|basis)\b|\bifrs\s*(?:&|\+|and|reported|primary|basis)\b|"
    r"\bnon[\s-]?(?:gaap|ifrs)\s+(?:memo|reconciliation)\b|\bsplit[\s-]adjusted\b|"
    r"\bexplicit(?:ly)?\s+(?:separated|reconciled)\b)",
    re.IGNORECASE,
)
CONTINUING_OPS_RE = re.compile(
    r"\bcontinuing\s+(?:operations?|ops\.?)\b|\bex[\s-]mobility\b|"
    r"(?<!including\s)(?<!incl\.\s)(?<!incl\s)\bdiscontinued\b",
    re.IGNORECASE,
)
CONTINUING_OPS_BANNER_RE = re.compile(
    r"\bcontinuing\s+operations?\b|\bcontinuing\s+ops\b",
    re.IGNORECASE,
)

DATE_ISO_RE = re.compile(r"\b(202\d-\d{2}-\d{2})\b")
DATE_TEXT_RE = re.compile(
    r"\b(Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|Jun(?:e)?|Jul(?:y)?|"
    r"Aug(?:ust)?|Sep(?:t(?:ember)?)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)\s+(\d{1,2}),?\s+(202\d)\b",
    re.IGNORECASE,
)
MONTH_MAP = {
    "jan": 1, "feb": 2, "mar": 3, "apr": 4, "may": 5, "jun": 6,
    "jul": 7, "aug": 8, "sep": 9, "oct": 10, "nov": 11, "dec": 12,
}

# Negative filters so margin/growth/ratio rows are never misclassified as dollar lines
RATIO_OR_GROWTH_EXCLUDE_RE = re.compile(
    r"(?:%|\bmargin\b|\bgrowth\b|\byoy\b|\bqoq\b|\bcagr\b|\bbps\b|\bratio\b|"
    r"\bmultiple\b|\bturnover\b|\bdays\b|\bconversion\b|\byield\b|\bpayout\b|"
    r"\beffective\s+tax\s+rate\b|\btax\s+rate\b|(?:%|percent|share)\s+of\s+(?:rev(?:enue)?|sales)\b|"
    r"\bchange\b|\bdelta\b|\bvariance\b|\bvs\.?\b|\btarget\b|\bcheck\b)",
    re.IGNORECASE,
)

# Optional leading continuing-operations qualifier (matches "Continuing ", "Continuing Ops ", "Continuing Ops. ", "Continuing Operations ")
_CONT_OPS_PREFIX = r"(?:continuing\s+(?:(?:ops\.?|operations?)\s+)?)?"

# Canonical row matching rules per statement: (canonical_key, positive_patterns, extra_exclude_pattern)
IS_METRIC_RULES: list[tuple[str, tuple[re.Pattern[str], ...], re.Pattern[str] | None]] = [
    (
        "revenue",
        (
            re.compile(rf"^{_CONT_OPS_PREFIX}(?:(?:gaap|ifrs)\s+)?(?:total\s+)?(?:consolidated\s+)?(?:gaap\s+|ifrs\s+)?{_CONT_OPS_PREFIX}(?:gross\s+|net\s+)?(?:operating\s+)?revenues?(?:\s*\([^)]*\))?$", re.IGNORECASE),
            re.compile(rf"^{_CONT_OPS_PREFIX}(?:total\s+)?{_CONT_OPS_PREFIX}(?:net\s+)?sales(?:\s*\([^)]*\))?$", re.IGNORECASE),
            re.compile(rf"^{_CONT_OPS_PREFIX}(?:total\s+)?{_CONT_OPS_PREFIX}(?:net\s+)?revenues?\s*(?:and|&)\s*(?:other|sales)", re.IGNORECASE),
            re.compile(rf"^{_CONT_OPS_PREFIX}(?:total\s+)?{_CONT_OPS_PREFIX}net\s+revenue\b", re.IGNORECASE),
            re.compile(rf"^{_CONT_OPS_PREFIX}(?:(?:gaap|ifrs)\s+)?(?:total\s+)?(?:consolidated\s+)?(?:gaap\s+|ifrs\s+)?{_CONT_OPS_PREFIX}revenue\b", re.IGNORECASE),
            re.compile(rf"^(?:subtotal:\s*)?{_CONT_OPS_PREFIX}adjusted\s+revenues?\b", re.IGNORECASE),
        ),
        re.compile(r"\b(?:deferred|unearned|per\s+|segment|cost\s+of|recurring|remaining|backlog|other\s+rev)\b|(?<!consolidated\s)\bgross\b", re.IGNORECASE),
    ),
    (
        "cost_of_revenue",
        (
            re.compile(r"^(?:total\s+)?cost\s+of\s+(?:revenues?|goods\s+sold|sales)\b", re.IGNORECASE),
            re.compile(r"^cogs\b", re.IGNORECASE),
        ),
        re.compile(r"\b(?:excl|ex-)\b", re.IGNORECASE),
    ),
    (
        "gross_profit",
        (
            re.compile(r"^(?:total\s+)?(?:gaap\s+)?gross\s+profit\b", re.IGNORECASE),
            re.compile(r"^(?:total\s+)?gross\s+income\b", re.IGNORECASE),
        ),
        re.compile(r"\b(?:adjusted|non-gaap)\b", re.IGNORECASE),
    ),
    (
        "operating_income",
        (
            re.compile(rf"^{_CONT_OPS_PREFIX}(?:consolidated\s+)?(?:gaap\s+|ifrs\s+|reported\s+)?{_CONT_OPS_PREFIX}operating\s+(?:income|profit|earnings)(?:\s*\(ebit\))?(?:\s*\([^)]*\))?$", re.IGNORECASE),
            re.compile(rf"^{_CONT_OPS_PREFIX}income\s+from\s+operations\b", re.IGNORECASE),
            re.compile(rf"^{_CONT_OPS_PREFIX}(?:reported\s+)?{_CONT_OPS_PREFIX}ebit\b(?!da)", re.IGNORECASE),
            re.compile(rf"^{_CONT_OPS_PREFIX}(?:consolidated\s+)?(?:gaap\s+|ifrs\s+|reported\s+|adjusted\s+|recurring\s+)*{_CONT_OPS_PREFIX}operating\s+(?:income|profit)\b", re.IGNORECASE),
        ),
        re.compile(r"(?:^other\b|\b(?:non-operating|other\s+income|ebitda|before\s+tax|margin|cash\s+flow)\b)", re.IGNORECASE),
    ),
    (
        "ebitda",
        (
            re.compile(r"^(?:adjusted\s+|gaap\s+)?ebitda\b", re.IGNORECASE),
        ),
        re.compile(r"\b(?:margin|multiple|ev/|net\s+debt|debt/|capex|fcf|conversion)\b", re.IGNORECASE),
    ),
    (
        "pretax_income",
        (
            re.compile(rf"^{_CONT_OPS_PREFIX}(?:income|profit|earnings)\s+before\s+(?:income\s+)?tax(?:es)?\b", re.IGNORECASE),
            re.compile(rf"^{_CONT_OPS_PREFIX}pre[\s-]?tax\s+(?:income|profit|earnings)\b", re.IGNORECASE),
            re.compile(rf"^{_CONT_OPS_PREFIX}ebt\b", re.IGNORECASE),
        ),
        re.compile(r"\b(?:adjusted|non-gaap)\b", re.IGNORECASE),
    ),
    (
        "income_tax",
        (
            re.compile(rf"^{_CONT_OPS_PREFIX}(?:provision\s+for\s+|benefit\s+from\s+)?{_CONT_OPS_PREFIX}income\s+tax(?:es|\s+expense|\s+provision)?\b", re.IGNORECASE),
            re.compile(rf"^{_CONT_OPS_PREFIX}tax(?:es|\s+expense|\s+provision)\b", re.IGNORECASE),
        ),
        re.compile(r"\b(?:deferred|rate|payable|receivable|cash\s+tax|shield|before|pre[\s-]?tax|after|effective)\b", re.IGNORECASE),
    ),
    (
        "net_income",
        (
            re.compile(rf"^{_CONT_OPS_PREFIX}(?:gaap\s+)?{_CONT_OPS_PREFIX}net\s+(?:income|earnings|profit)(?:\s*\([^)]*\))?$", re.IGNORECASE),
            re.compile(rf"^{_CONT_OPS_PREFIX}net\s+(?:income|earnings|profit)\s+(?:attributable\s+to|available\s+to|from\s+continuing)\b", re.IGNORECASE),
            re.compile(rf"^{_CONT_OPS_PREFIX}net\s+(?:income|profit)\s*[—–-]\s*group\s+share\b", re.IGNORECASE),
            re.compile(rf"^{_CONT_OPS_PREFIX}(?:group\s+|consolidated\s+)?(?:gaap\s+|ifrs\s+|reported\s+)?{_CONT_OPS_PREFIX}net\s+(?:income|profit|earnings)\b", re.IGNORECASE),
            re.compile(rf"^{_CONT_OPS_PREFIX}profit\s+attributable\s+to\b", re.IGNORECASE),
            re.compile(rf"^{_CONT_OPS_PREFIX}(?:adjusted\s+)?{_CONT_OPS_PREFIX}net\s+(?:income|profit)\b", re.IGNORECASE),
        ),
        re.compile(
            r"\b(?:per\s+share|eps|non[\s-]?controlling|minority|comprehensive|cash\s+flow|associates?|equity\s+method)\b|"
            r"(?<!including\s)(?<!incl\.\s)(?<!incl\s)\bdiscontinued\b",
            re.IGNORECASE,
        ),
    ),
    (
        "diluted_eps",
        (
            re.compile(rf"^{_CONT_OPS_PREFIX}(?:consolidated\s+)?(?:gaap\s+|reported\s+|ifrs\s+)?{_CONT_OPS_PREFIX}diluted\s+eps\b", re.IGNORECASE),
            re.compile(rf"^{_CONT_OPS_PREFIX}(?:consolidated\s+)?(?:gaap\s+|reported\s+|ifrs\s+)?{_CONT_OPS_PREFIX}eps\s*[-–—(]?\s*diluted\b", re.IGNORECASE),
            re.compile(rf"^{_CONT_OPS_PREFIX}(?:consolidated\s+)?(?:gaap\s+|reported\s+|ifrs\s+)?{_CONT_OPS_PREFIX}(?:diluted\s+)?earnings\s+per\s+(?:diluted\s+)?share\b", re.IGNORECASE),
            re.compile(rf"^{_CONT_OPS_PREFIX}(?:adjusted\s+|non[\s-]?gaap\s+|non[\s-]?ifrs\s+|core\s+(?:operating\s+)?)?{_CONT_OPS_PREFIX}diluted\s+eps\b", re.IGNORECASE),
            re.compile(rf"^{_CONT_OPS_PREFIX}eps\s*\((?:diluted|reported|gaap|basic/diluted)\)", re.IGNORECASE),
            re.compile(rf"^{_CONT_OPS_PREFIX}diluted\s+eps\b", re.IGNORECASE),
        ),
        re.compile(r"\b(?:basic\s+eps|growth|p/e|multiple|adr|ads|consensus|street)\b", re.IGNORECASE),
    ),
    (
        "diluted_shares",
        (
            re.compile(r"^(?:weighted[\s-]average\s+)?diluted\s+shares\b", re.IGNORECASE),
            re.compile(r"^diluted\s+weighted[\s-]average\s+shares\b", re.IGNORECASE),
            re.compile(r"^shares\s+outstanding\s*\(diluted\)", re.IGNORECASE),
        ),
        re.compile(r"\b(?:basic|repurchase|buyback|price|per\s+share|eps)\b", re.IGNORECASE),
    ),
]

BS_METRIC_RULES: list[tuple[str, tuple[re.Pattern[str], ...], re.Pattern[str] | None]] = [
    (
        "cash",
        (
            re.compile(r"^cash\s*(?:and|&)\s*cash\s+equivalents?(?:\s*\([^)]*\))?$", re.IGNORECASE),
            re.compile(r"^cash\s*(?:,|&|and)\s*(?:short[\s-]term\s+investments|marketable\s+securities|equivalents)\b", re.IGNORECASE),
            re.compile(r"^cash\s*(?:and|&)\s*equivalents?\b", re.IGNORECASE),
            re.compile(r"^cash\s+and\s+restricted\s+cash\b", re.IGNORECASE),
        ),
        re.compile(r"\b(?:flow|beginning|ending|change|net\s+cash|free\s+cash|operating|investing|financing|per\s+share)\b", re.IGNORECASE),
    ),
    (
        "restricted_cash",
        (
            re.compile(r"^restricted\s+cash\b", re.IGNORECASE),
        ),
        re.compile(r"\b(?:flow|beginning|ending|change)\b", re.IGNORECASE),
    ),
    (
        "st_investments",
        (
            re.compile(r"^(?:short[\s-]term|marketable)\s+(?:investments|securities)\b", re.IGNORECASE),
        ),
        re.compile(r"\b(?:cash\s+and|long[\s-]term|non[\s-]current)\b", re.IGNORECASE),
    ),
    (
        "total_assets",
        (
            re.compile(r"^total\s+assets\b", re.IGNORECASE),
        ),
        re.compile(r"\b(?:current|non[\s-]current|intangible|fixed|tangible|return\s+on|roa|liabilities\s+and)\b", re.IGNORECASE),
    ),
    (
        "total_liabilities",
        (
            re.compile(r"^total\s+liabilities(?:\s*\([^)]*\))?$", re.IGNORECASE),
            re.compile(r"^total\s+liabilities\b", re.IGNORECASE),
        ),
        re.compile(r"(?:\b(?:current|non[\s-]current|and\s+(?:stockholders|shareholders|equity)|&\s+equity|to\s+equity|redeemable|rnci)\b|,\s*(?:redeemable|rnci|mezzanine))", re.IGNORECASE),
    ),
    (
        "total_equity",
        (
            re.compile(r"^total\s+(?:stockholders'?|shareholders'?|shareowners'?|members'?|berkshire\s+hathaway\s+shareholders'?)?\s*equity\b", re.IGNORECASE),
            re.compile(r"^total\s+equity\b", re.IGNORECASE),
            re.compile(r"^(?:stockholders'?|shareholders'?)\s+equity\b", re.IGNORECASE),
        ),
        re.compile(r"\b(?:liabilities|return\s+on|roe|debt[\s/]+to|implied|book\s+value\s+per|market|non[\s-]?controlling)\b", re.IGNORECASE),
    ),
    (
        "total_liabilities_and_equity",
        (
            re.compile(r"^total\s+liabilities(?:\s*,\s*[^&]+)?\s*(?:and|&)\s*(?:stockholders'?|shareholders'?|shareowners'?)?\s*equity\b", re.IGNORECASE),
        ),
        None,
    ),
    (
        "total_debt",
        (
            re.compile(r"^total\s+(?:gross\s+)?debt\b", re.IGNORECASE),
            re.compile(r"^gross\s+debt\b", re.IGNORECASE),
        ),
        re.compile(r"\b(?:net\s+debt|ebitda|equity|ratio|repayment|issuance|service|cost\s+of|weight)\b", re.IGNORECASE),
    ),
    (
        "nci",
        (
            re.compile(r"^(?:redeemable\s+|nonredeemable\s+)?(?:non[\s-]?controlling|minority)\s+interests?\b", re.IGNORECASE),
        ),
        re.compile(r"\b(?:income|net\s+income|attributable|dividend)\b", re.IGNORECASE),
    ),
]

CF_METRIC_RULES: list[tuple[str, tuple[re.Pattern[str], ...], re.Pattern[str] | None]] = [
    (
        "cfo",
        (
            re.compile(r"^(?:net\s+)?cash\s+(?:provided\s+by|from|generated\s+(?:by|from))\s+operating\s+activities\b", re.IGNORECASE),
            re.compile(r"^operating\s+cash\s+flow(?:\s*\(cfo\))?\b", re.IGNORECASE),
            re.compile(r"^cash\s+flow\s+from\s+operations\b", re.IGNORECASE),
            re.compile(r"^cfo\b", re.IGNORECASE),
        ),
        re.compile(r"\b(?:margin|conversion|growth|free|less|capex|per\s+share)\b", re.IGNORECASE),
    ),
    (
        "capex",
        (
            re.compile(r"^(?:less:?\s*)?total\s+(?:capital\s+expenditures?|capex)\b", re.IGNORECASE),
            re.compile(r"^(?:less:?\s*)?(?:capital\s+expenditures?|capex)\b", re.IGNORECASE),
            re.compile(r"^(?:purchases?\s+of|additions?\s+to|payments?\s+(?:for|to\s+acquire))\s+(?:property|pp&e|ppe|fixed\s+assets)\b", re.IGNORECASE),
        ),
        re.compile(r"\b(?:%|intensity|of\s+rev|of\s+sales|net\s+of|free\s+cash|ratio)\b", re.IGNORECASE),
    ),
    (
        "fcf",
        (
            re.compile(
                r"^(?:memo:?\s*)?(?:(?:gaap|reported|consolidated|traditional|corporate|non[\s-]?gaap|adjusted|management|unlevered|levered)\s+)*free\s+cash\s+flow(?:\s*\(fcf\))?\b",
                re.IGNORECASE,
            ),
            re.compile(
                r"^(?:memo:?\s*)?(?:(?:gaap|reported|consolidated|traditional|corporate|non[\s-]?gaap|adjusted|unlevered|levered)\s+)*fcf\b",
                re.IGNORECASE,
            ),
        ),
        re.compile(
            r"\b(?:margin|yield|conversion|per\s+share|growth|pv\s+of|present\s+value|multiple|ev/|cagr|"
            r"less\s+sbc|ex[\s-]?sbc|excl\.?\s*sbc|economic\s+(?:fcf|free\s+cash)|maintenance[\s-]adjusted)\b",
            re.IGNORECASE,
        ),
    ),
    (
        "sbc",
        (
            re.compile(r"^(?:stock|share)[\s-]based\s+compensation\b", re.IGNORECASE),
            re.compile(r"^sbc\b", re.IGNORECASE),
        ),
        re.compile(r"\b(?:%|of\s+rev|of\s+fcf|ex[\s-]?sbc|less\s+sbc|after\s+sbc|tax)\b", re.IGNORECASE),
    ),
    (
        "da",
        (
            re.compile(r"^depreciation(?:\s*,\s*depletion)?\s*(?:and|&)\s*amortization\b", re.IGNORECASE),
            re.compile(r"^d&a\b", re.IGNORECASE),
            re.compile(r"^depreciation\s*(?:and|&)\s*amortisation\b", re.IGNORECASE),
        ),
        re.compile(r"\b(?:%|of\s+rev|capex|ebitda|excl|ex-)\b", re.IGNORECASE),
    ),
    (
        "ending_cash",
        (
            re.compile(r"^(?:ending|closing)\s+(?:(?:corporate|unrestricted|total)\s+)?cash\b", re.IGNORECASE),
            re.compile(
                r"^cash(?:\s*(?:,|&|and)\s*(?:cash\s+equivalents?|equivalents?|restricted\s+cash|short[\s-]term\s+investments?))*\s*"
                r"(?:[,—–-]\s*|\bat\s+(?:the\s+)?)end\s+of\s+(?:the\s+)?(?:period|year)\b",
                re.IGNORECASE,
            ),
            re.compile(r"^cash\s*(?:&|and)\s*(?:cash\s+)?equivalents?\s*[-–—]\s*(?:ending|closing)\b", re.IGNORECASE),
        ),
        re.compile(r"\b(?:check|diff|variance|tie[\s-]?out\s+check|beginning|opening|change|net\s+change|dividend)\b", re.IGNORECASE),
    ),
]


@dataclass
class PeriodColumn:
    """Single period column detected in an Excel financial statement."""

    col_idx: int
    raw_header: str
    kind: str  # "historical_fy" | "ltm_stub" | "projected" | "other"
    fy_year: int | None = None
    norm_label: str = ""


@dataclass
class StatementRow:
    """Extracted metric row from an Excel statement."""

    metric: str
    row_idx: int
    label: str
    sheet: str
    is_adjusted: bool = False
    is_continuing_ops: bool = False
    values_by_period: dict[str, tuple[float, str]] = field(default_factory=dict)  # norm_label -> (value, coord)


@dataclass
class StatementTable:
    """Parsed financial statement tab."""

    sheet: str
    header_row: int | None = None
    label_col: int | None = None
    units_col: int | None = None
    periods: list[PeriodColumn] = field(default_factory=list)
    rows: dict[str, StatementRow] = field(default_factory=dict)
    all_metric_rows: dict[str, list[StatementRow]] = field(default_factory=dict)
    all_rows_by_label: list[tuple[int, str, dict[str, tuple[float, str]]]] = field(default_factory=list)
    sheet_adjusted_basis: bool = False
    sheet_continuing_ops: bool = False
    basis_notes: list[str] = field(default_factory=list)


@dataclass
class ModelExtraction:
    """Complete read-only extraction from a company's Excel financial model."""

    path: Path
    sheetnames: list[str] = field(default_factory=list)
    total_formulas: int = 0
    uncached_formulas: int = 0
    data_table_formulas: int = 0
    total_errors: int = 0
    error_summary: dict[str, Any] = field(default_factory=dict)
    defined_names: dict[str, tuple[Any, str]] = field(default_factory=dict)  # lower_name -> (value, Sheet!Coord)
    currency: str = "USD"
    unit_scale: float = 1_000_000.0
    statements: dict[str, StatementTable] = field(default_factory=dict)  # "is" | "bs" | "cf"
    # Headline & valuation fields
    rating: str | None = None
    raw_rating: str | None = None
    current_price: float | None = None
    current_price_coord: str | None = None
    secondary_price: float | None = None
    secondary_price_coord: str | None = None
    secondary_price_label: str = ""
    target_price_rounded: float | None = None
    target_price_raw: float | None = None
    target_price_coord: str | None = None
    secondary_target_price: float | None = None
    implied_return: float | None = None
    implied_total_return: float | None = None
    wacc: float | None = None
    wacc_coord: str | None = None
    terminal_growth: float | None = None
    tg_coord: str | None = None
    risk_free_rate: float | None = None
    rf_coord: str | None = None
    rf_note: str = ""
    fx_rate: float | None = None
    fx_coord: str | None = None
    adr_ratio: float | None = None
    diluted_shares: float | None = None
    market_cap: float | None = None
    current_ev: float | None = None
    gross_debt: float | None = None
    cash_and_st_inv: float | None = None
    nci: float | None = None
    preferred: float | None = None
    non_operating_investments: float = 0.0
    dcf_ev: float | None = None
    dcf_pv_tv: float | None = None
    valuation_date: str | None = None
    week52_low: float | None = None
    week52_high: float | None = None
    week52_currency: str | None = None
    methodology_weights: list[tuple[str, float, str]] = field(default_factory=list)
    sbc_ufcf_addback_suspects: list[str] = field(default_factory=list)
    # Extra flags (diagnostic only — never propagated across statements)
    is_adjusted_model: bool = False
    is_continuing_ops_model: bool = False
    basis_notes: list[str] = field(default_factory=list)


def _is_num(val: Any) -> bool:
    return isinstance(val, (int, float)) and not isinstance(val, bool) and math.isfinite(val)


def _parse_date_from_text(text: str) -> str | None:
    m = DATE_ISO_RE.search(text)
    if m:
        return m.group(1)
    m2 = DATE_TEXT_RE.search(text)
    if m2:
        mon = MONTH_MAP.get(m2.group(1)[:3].lower())
        if mon:
            day = int(m2.group(2))
            yr = int(m2.group(3))
            try:
                return date(yr, mon, day).isoformat()
            except ValueError:
                return None
    return None


def _normalize_rating(raw: Any) -> str | None:
    if not isinstance(raw, str):
        return None
    txt = raw.strip()
    if not txt or len(txt) > 60:
        return None
    low = txt.lower()
    # Reject scale legend lines like "Buy >= +15% | Hold -10% to +15% | Sell <= -10%"
    if "buy" in low and "hold" in low and "sell" in low:
        return None
    if re.search(r"\b(?:strong\s+)?(?:buy|outperform|overweight)\b", low):
        return "BUY"
    if re.search(r"\b(?:underperform|underweight|strong\s+sell|sell)\b", low):
        return "SELL"
    if re.search(r"\b(?:hold|neutral|market\s+perform|equal[\s-]weight|sector\s+perform)\b", low):
        return "HOLD"
    return None


def _find_sheet(sheetnames: list[str], aliases: tuple[str, ...]) -> str | None:
    by_lower = {s.lower(): s for s in sheetnames}
    for alias in aliases:
        if alias.lower() in by_lower:
            return by_lower[alias.lower()]
    for alias in aliases:
        al = alias.lower()
        for s in sheetnames:
            if al in s.lower():
                return s
    return None


def _classify_period_header(
    raw_val: Any,
    *,
    cutoff_year: int | None = None,
) -> tuple[str, int | None, str] | None:
    """Classify a column header cell as historical_fy, ltm_stub, projected, or None."""
    eff_cutoff = cutoff_year if cutoff_year is not None else (date.today().year - 1)
    if isinstance(raw_val, (int, float)) and not isinstance(raw_val, bool):
        iv = int(raw_val)
        if 2015 <= iv <= 2040 and float(iv) == float(raw_val):
            kind = "historical_fy" if iv <= eff_cutoff else "projected"
            return kind, iv, f"FY{iv}"
        return None
    if not isinstance(raw_val, str):
        return None
    s = re.sub(r"\s+", " ", raw_val.strip())
    if not s or len(s) > 40:
        return None
    # Ignore CAGR / range headers like "FY25A-30E CAGR" or "FY23-FY25"
    if re.search(r"(?:cagr|growth|delta|change|diff|–|—|-20\d\d|-\d{2}[AE])", s, re.IGNORECASE):
        return None
    if not PERIOD_TOKEN_RE.match(s) and not re.search(r"\b(?:FY\s*\d{2,4}[AE]?|LTM|TTM|20[1-4]\d[AE])\b", s, re.IGNORECASE):
        return None

    if LTM_RE.search(s):
        return "ltm_stub", None, s
    # Interim balance-sheet dates like "30 Sep 2026A" or "Sep 30, 2026A" (non-December month + day)
    if re.search(
        r"\b(?:\d{1,2}\s+(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Sept|Oct|Nov)[a-z]*|"
        r"(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Sept|Oct|Nov)[a-z]*\s+\d{1,2})\s*,?\s*20[1-4]\d[AE]?\b",
        s,
        re.IGNORECASE,
    ):
        return "ltm_stub", None, s

    # Strip trailing parenthetical notes (e.g. "FY2024A (31/12)") before checking slash-separated tokens
    m_paren = re.search(r"\(([^)]*)\)\s*$", s)
    s_core = s[: m_paren.start()].strip() if m_paren else s
    suffix_src = s
    dual_re = re.compile(
        r"\b(?:FY\s*)?(?:(20[1-4]\d)|(\d{2}))\s*/\s*(?:(20[1-4]\d)|(\d{2}))(?:\s*([AEFP]))?\b",
        re.IGNORECASE,
    )
    yr: int | None = None
    m_dual = dual_re.search(s_core)
    if m_dual:
        y1 = int(m_dual.group(1)) if m_dual.group(1) else 2000 + int(m_dual.group(2))
        y2 = int(m_dual.group(3)) if m_dual.group(3) else 2000 + int(m_dual.group(4))
        if 2015 <= y1 <= 2039 and y2 == y1 + 1:
            yr = y2
        else:
            # Before rejecting non-consecutive slash pairs (e.g. "31/12", "30/06"), check if a trailing
            # parenthetical explicitly carries a fiscal year or consecutive dual-year pair
            # (e.g. "31/12 (2024A)", "31/12 (FY25E)", "30/06 (2025/26)").
            paren_txt = m_paren.group(1).strip() if m_paren else ""
            m_pdual = dual_re.search(paren_txt)
            if m_pdual:
                py1 = int(m_pdual.group(1)) if m_pdual.group(1) else 2000 + int(m_pdual.group(2))
                py2 = int(m_pdual.group(3)) if m_pdual.group(3) else 2000 + int(m_pdual.group(4))
                if 2015 <= py1 <= 2039 and py2 == py1 + 1:
                    yr = py2
                    suffix_src = paren_txt
                else:
                    return None
            else:
                m_py = re.search(
                    r"\b(?:FY\s*)?(20[1-4]\d)(?:\s*([AEFP]))?\b|\bFY\s*(\d{2})(?:\s*([AEFP]))?\b",
                    paren_txt,
                    re.IGNORECASE,
                )
                if m_py:
                    yr = int(m_py.group(1)) if m_py.group(1) else 2000 + int(m_py.group(3))
                    suffix_src = paren_txt
                else:
                    return None
    if yr is None:
        m4 = re.search(r"\b(20[1-4]\d)(?:\s*([AEFP]))?\b", s_core, re.IGNORECASE)
        if m4:
            yr = int(m4.group(1))
        else:
            m = FY_YEAR_RE.search(s_core)
            if not m:
                return None
            yr_raw = m.group(1)
            yr = int(yr_raw) if len(yr_raw) == 4 else 2000 + int(yr_raw)
    if not (2015 <= yr <= 2040):
        return None

    if PROJ_SUFFIX_RE.search(suffix_src):
        return "projected", yr, f"FY{yr}E"
    if ACTUAL_SUFFIX_RE.search(suffix_src):
        return "historical_fy", yr, f"FY{yr}A"
    # Unlabeled integer/FY year: refined by adjacent A/E/LTM columns in _parse_statement_tab
    kind = "historical_fy" if yr <= eff_cutoff else "projected"
    return kind, yr, f"FY{yr}"


def _detect_currency_from_grid(grid: dict[int, dict[int, tuple[Any, str]]], fallback: str) -> str:
    """Scan top 8 banner rows and any Units column using strict word-boundary patterns."""
    banner_texts: list[str] = []
    for r in sorted(grid)[:10]:
        for c in sorted(grid[r]):
            val = grid[r][c][0]
            if isinstance(val, str) and val.strip():
                banner_texts.append(val.strip())
    joined = " | ".join(banner_texts)
    # Check explicit "in <CCY> Millions" or "(<CCY> M)" phrases first
    explicit_m = re.search(
        r"(?:\bin\s+|\()(?:\b(TWD|NOK|JPY|CAD|EUR|GBP|USD)\b|\b(NT\$|MNOK|C\$)|(€|£|¥))",
        joined,
        re.IGNORECASE,
    )
    if explicit_m:
        tok = (explicit_m.group(1) or explicit_m.group(2) or explicit_m.group(3) or "").upper()
        sym_map = {"NT$": "TWD", "MNOK": "NOK", "€": "EUR", "£": "GBP", "¥": "JPY", "C$": "CAD"}
        return sym_map.get(tok, tok)
    for pat, ccy in CURRENCY_UNIT_PATTERNS:
        if pat.search(joined):
            return ccy
    return fallback


def _match_statement_metric(
    label: str,
    rules: list[tuple[str, tuple[re.Pattern[str], ...], re.Pattern[str] | None]],
) -> str | None:
    clean = re.sub(r"\s+", " ", label.strip())
    if not clean or len(clean) > 120:
        return None
    if RATIO_OR_GROWTH_EXCLUDE_RE.search(clean):
        return None
    for metric_key, pos_pats, extra_excl in rules:
        if extra_excl and extra_excl.search(clean):
            continue
        for pat in pos_pats:
            if pat.search(clean):
                return metric_key
    return None


def _parse_statement_tab(
    sheet_name: str,
    grid: dict[int, dict[int, tuple[Any, str]]],
    rules: list[tuple[str, tuple[re.Pattern[str], ...], re.Pattern[str] | None]],
    *,
    stmt_key: str = "",
    cutoff_year: int | None = None,
) -> StatementTable:
    """Dynamically detect header row, label column, and canonical metrics from a statement grid."""
    table = StatementTable(sheet=sheet_name)

    # 1. Detect period header row FIRST (first row with >= 3 classified period tokens)
    header_row: int | None = None
    periods: list[PeriodColumn] = []
    for r in sorted(grid)[:25]:
        found: list[PeriodColumn] = []
        for c in sorted(grid[r]):
            val = grid[r][c][0]
            classified = _classify_period_header(val, cutoff_year=cutoff_year)
            if classified is not None:
                kind, fy_yr, norm_lbl = classified
                found.append(
                    PeriodColumn(
                        col_idx=c,
                        raw_header=str(val).strip(),
                        kind=kind,
                        fy_year=fy_yr,
                        norm_label=norm_lbl,
                    )
                )
        if len(found) >= 3:
            header_row = r
            periods = found
            break

    if header_row is None or not periods:
        return table

    # Refine unlabeled integer/FY columns from adjacent explicitly labeled A / E / LTM columns
    first_proj_or_ltm_col = min(
        (
            p.col_idx
            for p in periods
            if p.kind == "ltm_stub" or PROJ_SUFFIX_RE.search(p.raw_header)
        ),
        default=None,
    )
    last_actual_col = max(
        (p.col_idx for p in periods if ACTUAL_SUFFIX_RE.search(p.raw_header)),
        default=None,
    )
    for p in periods:
        if p.kind in ("historical_fy", "projected") and not (
            ACTUAL_SUFFIX_RE.search(p.raw_header) or PROJ_SUFFIX_RE.search(p.raw_header)
        ):
            if first_proj_or_ltm_col is not None:
                p.kind = "historical_fy" if p.col_idx < first_proj_or_ltm_col else "projected"
            elif last_actual_col is not None:
                p.kind = "historical_fy" if p.col_idx <= last_actual_col else "projected"

    # Check ONLY banner / section-title rows above the data table (never data rows!) for statement-level basis
    period_col_set = {p.col_idx for p in periods}
    for r in sorted(grid):
        if r > header_row + 2:
            break
        if r >= header_row:
            # Allow pure section-title rows immediately below header ONLY if they have zero numeric period values
            if any(_is_num(grid[r].get(pc, (None, ""))[0]) for pc in period_col_set):
                continue
        for c in sorted(grid[r]):
            val = grid[r][c][0]
            if not isinstance(val, str):
                continue
            if PRIMARY_ADJUSTED_BANNER_RE.search(val) and not STATUTORY_WITH_MEMO_BANNER_RE.search(val):
                table.sheet_adjusted_basis = True
                table.basis_notes.append(f"{sheet_name}!{grid[r][c][1]}: {val.strip()[:120]}")
            if CONTINUING_OPS_BANNER_RE.search(val):
                table.sheet_continuing_ops = True
                table.basis_notes.append(f"{sheet_name}!{grid[r][c][1]}: {val.strip()[:120]}")

    table.header_row = header_row
    table.periods = periods
    first_period_col = min(p.col_idx for p in periods)

    # 2. Detect label_col (leftmost col < first_period_col with most non-empty string labels below header)
    col_str_counts: dict[int, int] = {}
    units_col: int | None = None
    for c in range(1, first_period_col):
        hdr_val = grid.get(header_row, {}).get(c, (None, ""))[0]
        if isinstance(hdr_val, str) and re.search(r"\b(?:units?|basis|notes?|ccy)\b", hdr_val, re.IGNORECASE):
            units_col = c
            continue
        cnt = 0
        for r in sorted(grid):
            if r <= header_row:
                continue
            v = grid[r].get(c, (None, ""))[0]
            if isinstance(v, str) and len(v.strip()) >= 3:
                cnt += 1
        if cnt > 0:
            col_str_counts[c] = cnt

    if col_str_counts:
        # Prefer leftmost column that has at least 40% of max count (avoids picking Units col)
        max_cnt = max(col_str_counts.values())
        candidates = [c for c, cnt in sorted(col_str_counts.items()) if cnt >= max(3, int(0.4 * max_cnt))]
        table.label_col = candidates[0] if candidates else max(col_str_counts, key=col_str_counts.get)  # type: ignore[arg-type]
    else:
        table.label_col = 1
    table.units_col = units_col

    # 3. Extract rows
    for r in sorted(grid):
        if r <= header_row:
            continue
        row_cells = grid[r]
        lbl_cell = row_cells.get(table.label_col)
        if lbl_cell is None or not isinstance(lbl_cell[0], str):
            continue
        raw_label = lbl_cell[0].strip()
        if not raw_label:
            continue

        # Collect numeric values across period columns
        vals: dict[str, tuple[float, str]] = {}
        for p in periods:
            cell = row_cells.get(p.col_idx)
            if cell is not None and _is_num(cell[0]):
                vals[p.norm_label] = (float(cell[0]), f"{sheet_name}!{cell[1]}")
        if not vals:
            continue

        table.all_rows_by_label.append((r, raw_label, vals))
        metric = _match_statement_metric(raw_label, rules)
        if metric is None:
            continue

        is_adj_row = bool(ADJUSTED_BASIS_RE.search(raw_label))
        is_cont_row = bool(CONTINUING_OPS_RE.search(raw_label))
        candidate = StatementRow(
            metric=metric,
            row_idx=r,
            label=raw_label,
            sheet=sheet_name,
            is_adjusted=is_adj_row,
            is_continuing_ops=is_cont_row,
            values_by_period=vals,
        )
        table.all_metric_rows.setdefault(metric, []).append(candidate)

        # Always prefer unadjusted statutory GAAP/IFRS row over adjusted/Non-GAAP memo row
        existing = table.rows.get(metric)
        if existing is None:
            table.rows[metric] = candidate
        elif existing.is_adjusted and not candidate.is_adjusted:
            table.rows[metric] = candidate
        elif candidate.is_adjusted and not existing.is_adjusted:
            continue
        else:
            # Prefer "Total ..." for totals, COGS, & CapEx
            if (
                metric in ("revenue", "cost_of_revenue", "total_assets", "total_liabilities", "total_equity", "total_debt", "capex")
                and not existing.label.lower().startswith("total")
                and candidate.label.lower().startswith("total")
                and not candidate.is_adjusted
            ):
                table.rows[metric] = candidate
            elif (
                metric == "fcf"
                and not candidate.is_adjusted
                and ("unlevered" in existing.label.lower() or "management" in existing.label.lower())
                and "unlevered" not in candidate.label.lower()
            ):
                table.rows[metric] = candidate
            elif (
                metric == "net_income"
                and not candidate.is_adjusted
                and (
                    (
                        re.search(
                            r"group\s+share|attributable\s+to\s+(?:owners|parent|equity\s+holders|shareholders|stockholders|common)",
                            candidate.label,
                            re.IGNORECASE,
                        )
                        and not re.search(
                            r"group\s+share|attributable\s+to\s+(?:owners|parent|equity\s+holders|shareholders|stockholders|common)",
                            existing.label,
                            re.IGNORECASE,
                        )
                    )
                    or (
                        re.search(r"from\s+consolidated\s+operations", existing.label, re.IGNORECASE)
                        and re.search(r"attributable\s+to\s+(?!non[\s-]?controlling|minority)", candidate.label, re.IGNORECASE)
                    )
                )
            ):
                table.rows[metric] = candidate

    # Conditional fallback for "Cost of Services" / "Cost of Products" ONLY when no Total COGS and no sibling cost lines exist
    if stmt_key == "is" and "cost_of_revenue" not in table.rows:
        sibling_cost_re = re.compile(
            r"^cost\s+of\s+(?:cloud|software|products?|hardware|subscriptions?|licenses?|devices?|merchandise|goods)\b",
            re.IGNORECASE,
        )
        has_sibling_cost = any(
            sibling_cost_re.search(re.sub(r"\s+", " ", lbl.strip()))
            for _, lbl, _ in table.all_rows_by_label
        )
        if not has_sibling_cost:
            for r_idx, raw_label, vals in table.all_rows_by_label:
                clean = re.sub(r"\s+", " ", raw_label.strip())
                if (
                    not RATIO_OR_GROWTH_EXCLUDE_RE.search(clean)
                    and re.search(r"^cost\s+of\s+services\b", clean, re.IGNORECASE)
                    and not re.search(r"\b(?:excl|ex-)\b", clean, re.IGNORECASE)
                ):
                    table.rows["cost_of_revenue"] = StatementRow(
                        metric="cost_of_revenue",
                        row_idx=r_idx,
                        label=raw_label,
                        sheet=sheet_name,
                        is_adjusted=bool(ADJUSTED_BASIS_RE.search(raw_label)),
                        is_continuing_ops=bool(CONTINUING_OPS_RE.search(raw_label)),
                        values_by_period=vals,
                    )
                    break

    return table


def _row_kv_pairs(
    sheet_name: str,
    row_cells: dict[int, tuple[Any, str]],
) -> list[tuple[str, Any, str]]:
    """Extract (label_str, value, Sheet!Coord) pairs from a summary row, handling multi-column layouts."""
    cols = sorted(row_cells)
    pairs: list[tuple[str, Any, str]] = []
    i = 0
    while i < len(cols):
        c = cols[i]
        val, coord = row_cells[c]
        if isinstance(val, str) and len(val.strip()) >= 2:
            lbl = re.sub(r"\s+", " ", val.strip())
            # Look ahead up to 3 populated cells for the associated scalar value
            found_val = None
            found_coord = None
            for j in range(i + 1, min(len(cols), i + 4)):
                nc = cols[j]
                if nc - c > 5:
                    break
                nv, ncoord = row_cells[nc]
                if _is_num(nv):
                    found_val = float(nv)
                    found_coord = f"{sheet_name}!{ncoord}"
                    break
                if isinstance(nv, str):
                    n_stripped = nv.strip()
                    # Stop if we hit a rating string
                    if _normalize_rating(n_stripped) is not None and len(n_stripped) <= 30:
                        found_val = n_stripped
                        found_coord = f"{sheet_name}!{ncoord}"
                        break
                    # Skip unit tags like "$M", "EUR", "%", "€"
                    if len(n_stripped) <= 8:
                        continue
                    break
            if found_val is not None and found_coord is not None:
                pairs.append((lbl, found_val, found_coord))
        i += 1
    return pairs


def _extract_valuation_and_wacc(
    model: ModelExtraction,
    sheet_grids: dict[str, dict[int, dict[int, tuple[Any, str]]]],
    sheetnames: list[str],
    *,
    trading_currency: str | None = None,
    secondary_currency: str | None = None,
    secondary_symbol: str | None = None,
) -> None:
    """Populate headline valuation, WACC, EV bridge, and weight fields from Defined Names + summary tabs."""
    dn = model.defined_names
    sec_ccy_low = (secondary_currency or "").strip().lower()
    sec_sym_low = (secondary_symbol or "").strip().lower()
    prefer_foreign_secondary = bool(
        trading_currency
        and trading_currency.strip().upper() == "USD"
        and sec_ccy_low
        and sec_ccy_low != "usd"
    )

    # 1. Defined Names first (schema-locked contract)
    def _dn_num(*keys: str) -> tuple[float | None, str | None]:
        for k in keys:
            item = dn.get(k.lower())
            if item is not None and _is_num(item[0]):
                return float(item[0]), item[1]
        return None, None

    def _dn_str(*keys: str) -> tuple[str | None, str | None]:
        for k in keys:
            item = dn.get(k.lower())
            if item is not None and item[0] is not None:
                return str(item[0]).strip(), item[1]
        return None, None

    model.wacc, model.wacc_coord = _dn_num("dcf_wacc", "wacc", "wacc_rate")
    model.terminal_growth, model.tg_coord = _dn_num("terminalgrowth", "terminal_growth", "dcf_terminalgrowth")
    model.dcf_ev, _ = _dn_num("enterprisevalue", "dcf_ev")
    model.dcf_pv_tv, _ = _dn_num("pv_terminalvalue", "pv_tv")

    # Optional future Val_* schema-locked defined names
    val_cp, val_cp_c = _dn_num("val_currentprice")
    if val_cp is not None:
        model.current_price, model.current_price_coord = val_cp, val_cp_c
    val_tp_raw, val_tp_raw_c = _dn_num("val_targetprice_raw")
    if val_tp_raw is not None:
        model.target_price_raw = val_tp_raw
        model.target_price_coord = val_tp_raw_c
    val_tp_rnd, val_tp_rnd_c = _dn_num("val_targetprice_rounded")
    if val_tp_rnd is not None:
        model.target_price_rounded = val_tp_rnd
        model.target_price_coord = val_tp_rnd_c
    model.diluted_shares, _ = _dn_num("val_dilutedshares")
    model.market_cap, _ = _dn_num("val_marketcap")
    model.current_ev, _ = _dn_num("val_currentev")
    model.gross_debt, _ = _dn_num("val_grossdebt")
    model.cash_and_st_inv, _ = _dn_num("val_cashandstinv")
    model.nci, _ = _dn_num("val_nci")
    model.preferred, _ = _dn_num("val_preferred")
    model.implied_return, _ = _dn_num("val_impliedreturn")
    model.risk_free_rate, model.rf_coord = _dn_num("val_riskfreerate")
    model.fx_rate, model.fx_coord = _dn_num("val_fxrate")
    model.adr_ratio, _ = _dn_num("val_adr_ratio")
    as_of_s, _ = _dn_str("val_asofdate")
    if as_of_s:
        model.valuation_date = _parse_date_from_text(as_of_s) or as_of_s[:10]

    # 2. Scan Valuation Summary / WACC / DCF sheets in priority order
    val_sheet = _find_sheet(sheetnames, VAL_SUMMARY_ALIASES)
    wacc_sheet = _find_sheet(sheetnames, ("WACC",))
    dcf_sheet = _find_sheet(sheetnames, DCF_ALIASES)

    ordered_sheets = [s for s in (val_sheet, wacc_sheet, dcf_sheet) if s and s in sheet_grids]
    # Also scan Comparable Companies as last fallback for market cap / price / EV
    comp_sheet = _find_sheet(sheetnames, ("Comparable Companies", "Comps", "Comps & SOTP", "Comps & Sensitivity"))
    if comp_sheet and comp_sheet not in ordered_sheets and comp_sheet in sheet_grids:
        ordered_sheets.append(comp_sheet)

    # First extract football-field table on Valuation Summary so target_price_raw is populated cleanly
    if val_sheet and val_sheet in sheet_grids:
        _extract_valuation_summary_table(model, val_sheet, sheet_grids[val_sheet])

    for sname in ordered_sheets:
        grid = sheet_grids[sname]
        is_val_sheet = sname == val_sheet
        is_wacc_or_dcf = sname in (wacc_sheet, dcf_sheet)

        for r in sorted(grid):
            row_cells = grid[r]
            # Count numeric cells in row to recognize multi-column football-field / sensitivity rows
            num_count = sum(1 for v, _ in row_cells.values() if _is_num(v))

            for c in sorted(row_cells):
                v = row_cells[c][0]
                if model.valuation_date is None:
                    if isinstance(v, (datetime, date)):
                        model.valuation_date = v.strftime("%Y-%m-%d")
                    elif isinstance(v, str) and re.search(r"\b(?:close|as\s+of|date|price|nov|oct|dec|202\d)\b", v, re.IGNORECASE):
                        d_parsed = _parse_date_from_text(v)
                        if d_parsed:
                            model.valuation_date = d_parsed

            for lbl, val, coord in _row_kv_pairs(sname, row_cells):
                low = lbl.lower()

                # Rating (prefer Valuation Summary)
                if model.rating is None and isinstance(val, str):
                    if re.search(r"\b(?:rating|recommendation|stance|call)\b", low):
                        norm_r = _normalize_rating(val)
                        if norm_r:
                            model.rating = norm_r
                            model.raw_rating = val

                if not _is_num(val):
                    continue
                fval = float(val)

                # Current share price
                if (
                    model.current_price is None
                    and re.search(r"\bcurrent\s+(?:share\s+)?price\b|\bshare\s+price\b|\bspot\s+(?:share\s+)?price\b|\blast\s+close\b", low)
                    and not re.search(r"\b(?:target|implied|dcf|blended|bear|bull|52[\s-]?(?:week|w)|low|high|adr|ads|otc|brk-b|class\s+b)\b", low)
                    and fval > 0
                ):
                    model.current_price = fval
                    model.current_price_coord = coord

                # Secondary / ADR / Class B current price (direction-aware for US-primary vs foreign-primary)
                is_std_secondary = (
                    re.search(
                        r"\b(?:current|spot|market)\s+(?:share\s+)?price\b.*(?:adr|ads|otc|brk-b|class\s+b)\b"
                        r"|\b(?:adr|ads|otc)\s+(?:current\s+|spot\s+)?(?:share\s+)?price\b",
                        low,
                    )
                    is not None
                )
                has_sec_cue = (
                    (bool(sec_ccy_low) and re.search(rf"\b{re.escape(sec_ccy_low)}\b", low) is not None)
                    or (bool(sec_sym_low) and sec_sym_low in low)
                    or re.search(r"\b(?:hkex|tsx)\b", low) is not None
                )
                is_foreign_secondary = (
                    prefer_foreign_secondary
                    and has_sec_cue
                    and re.search(r"\bprice\b", low) is not None
                )
                if (
                    coord != model.current_price_coord
                    and (is_std_secondary or is_foreign_secondary)
                    and not re.search(
                        r"\b(?:target|implied|market\s+cap|shares|volume|ev|enterprise|value|total|52[\s-]?(?:week|w)|low|high|bear|bull|dcf|blended)\b",
                        low,
                    )
                    and 0 < fval < 100_000
                ):
                    if model.secondary_price is None:
                        model.secondary_price = fval
                        model.secondary_price_coord = coord
                        model.secondary_price_label = lbl
                    elif prefer_foreign_secondary and is_foreign_secondary:
                        prev_low = model.secondary_price_label.lower()
                        prev_has_sec = (
                            (bool(sec_ccy_low) and re.search(rf"\b{re.escape(sec_ccy_low)}\b", prev_low) is not None)
                            or (bool(sec_sym_low) and sec_sym_low in prev_low)
                            or re.search(r"\b(?:hkex|tsx)\b", prev_low) is not None
                        )
                        if not prev_has_sec:
                            model.secondary_price = fval
                            model.secondary_price_coord = coord
                            model.secondary_price_label = lbl

                # Rounded 12M Target Price (only on non-football-field KPI summary rows, i.e. <= 3 numeric cells!)
                if is_val_sheet and fval > 0 and num_count <= 3:
                    if (
                        model.target_price_rounded is None
                        and re.search(r"\b(?:12[\s-]m(?:onth)?\s+)?(?:price\s+target|target\s+price)\b", low)
                        and not re.search(r"\b(?:current\s+price|unrounded|blended|bear|bull|consensus|street|dcf\s+only|comps|adr|ads|otc|brk-b|class\s+b|upside|return|weight)\b", low)
                    ):
                        model.target_price_rounded = fval
                        model.target_price_coord = coord
                    if (
                        model.target_price_raw is None
                        and re.search(r"\bblended\s+(?:12[\s-]m(?:onth)?\s+)?(?:price\s+target|target\s+price|fair\s+value|implied\s+price)\b|\bunrounded\b", low)
                        and not re.search(r"\b(?:bear|bull|adr|ads|otc|brk-b|class\s+b)\b", low)
                    ):
                        model.target_price_raw = fval
                        if model.target_price_coord is None:
                            model.target_price_coord = coord

                # Implied Return
                if (
                    is_val_sheet
                    and -0.95 < fval < 5.0
                    and re.search(r"\bimplied\s+(?:12[\s-]m(?:onth)?\s+)?(?:price\s+)?(?:return|upside|downside)\b|\bexpected\s+12[\s-]m(?:onth)?\s+(?:price\s+)?return\b", low)
                    and not re.search(r"\b(?:total\s+return|bear|bull|dividend|consensus)\b", low)
                ):
                    if model.implied_return is None:
                        model.implied_return = fval
                if (
                    is_val_sheet
                    and -0.95 < fval < 5.0
                    and re.search(r"\b(?:implied|expected)\s+(?:12[\s-]m(?:onth)?\s+)?total\s+return\b", low)
                ):
                    if model.implied_total_return is None:
                        model.implied_total_return = fval

                # Risk-free rate (prefer WACC / DCF tab)
                if (
                    is_wacc_or_dcf
                    and model.risk_free_rate is None
                    and re.search(r"\brisk[\s-]free\s+rate\b|\b(?:10[\s-]?y(?:ear)?|20[\s-]?y(?:ear)?|30[\s-]?y(?:ear)?)\s+(?:treasury|bund|jgb|gov|goc|yield|rf)\b", low)
                    and not re.search(r"\b(?:premium|spread|erp|beta)\b", low)
                    and 0.0 < fval < 0.20
                ):
                    model.risk_free_rate = fval
                    model.rf_coord = coord
                    notes_on_row = [
                        str(row_cells[cc][0]).strip()
                        for cc in sorted(row_cells)
                        if isinstance(row_cells[cc][0], str)
                    ]
                    model.rf_note = " | ".join(notes_on_row)

                # FX rate (exclude yields, ratios, premiums, EPS/earnings, and WACC parameters)
                if (
                    model.fx_rate is None
                    and re.search(r"\b(?:fx\s+rate|exchange\s+rate|spot\s+fx|eur/usd|usd/twd|usd/jpy|usd/nok|usd/cad|gbp/usd|twd/usd|nok/usd|jpy/usd|cad/usd)\b", low)
                    and not re.search(r"\b(?:yield|treasury|rf|ratio|premium|wacc|beta|tax|adr\s+ratio|shares|target|price|eps|earnings|revenue|ebitda|income|margin)\b", low)
                    and 0.5 <= fval < 500.0
                ):
                    model.fx_rate = fval
                    model.fx_coord = coord

                # Extract any explicit Units cell adjacent to the label on this row
                row_unit_tokens = [
                    str(row_cells[cc][0]).strip()
                    for cc in sorted(row_cells)
                    if isinstance(row_cells[cc][0], str) and len(row_cells[cc][0].strip()) <= 16
                ]
                row_unit_ctx = " ".join(row_unit_tokens)
                val_mult = _detect_model_unit_mult(lbl, row_unit_ctx)

                # Market Cap, EV, Debt, Cash, Diluted Shares (prefer WACC / DCF / Valuation Summary)
                if (
                    model.market_cap is None
                    and (
                        re.search(
                            r"^(?:current\s+|equity\s+|fully\s+diluted\s+|diluted\s+|implied\s+(?:fully\s+diluted\s+)?)?(?:equity\s+)?market\s+cap(?:italization)?\b",
                            low,
                        )
                        or re.search(r"^market\s+value\s+of\s+equity\b|^equity\s+value\s*\(\s*(?:market|e)\s*\)", low)
                    )
                    and not re.search(r"\b(?:target|weight|%|share\s+price|per\s+share|implied\s+equity\s+value)\b", low)
                    and fval > 0
                ):
                    model.market_cap = fval * val_mult

                if (
                    model.current_ev is None
                    and (
                        (
                            sname != dcf_sheet
                            and re.search(
                                r"^(?:current\s+|market\s+|headline\s+|core\s+|pro\s+forma\s+)*enterprise\s+value\b|^current\s+(?:implied\s+)?ev\b",
                                low,
                            )
                            and not re.search(r"\b(?:implied|dcf|target|terminal|pv|multiple|ebitda|revenue|perpetuity|exit|comps)\b", low)
                        )
                        or (
                            sname == dcf_sheet
                            and re.search(
                                r"^(?:implied\s+)?current\s+(?:implied\s+|core\s+|operating\s+|pro\s+forma\s+)*enterprise\s+value\b|^current\s+(?:implied\s+)?ev\b|^market\s+enterprise\s+value\b",
                                low,
                            )
                            and not re.search(r"\b(?:target|terminal|pv|multiple|ebitda|revenue|perpetuity|exit)\b", low)
                        )
                    )
                    and fval > 0
                ):
                    model.current_ev = fval * val_mult

                if (
                    model.gross_debt is None
                    and re.search(
                        r"^(?:less:?\s*|\+\s*|-\s*)?(?:total\s+)?(?:gross\s+)?(?:(?:financial|short\s*(?:&|and)\s*long[\s-]term|st\s*\+\s*lt|carrying)\s+)?debt\b",
                        low,
                    )
                    and not re.search(
                        r"\b(?:net\s+debt|tranche|wd|kd|cost\s+of|weight|ebitda|equity|ratio|repayment|issuance|service|tax|spread|pre[\s-]?tax|after[\s-]?tax|yield|rate|interest|coupon|maturity|schedule|change)\b|%",
                        low,
                    )
                ):
                    model.gross_debt = abs(fval) * val_mult

                if (
                    model.cash_and_st_inv is None
                    and re.search(
                        r"^(?:plus:?\s*|less:?\s*|\+\s*|-\s*)?(?:official\s+)?(?:unrestricted\s+|corporate\s+|total\s+|gross\s+)?cash(?:\s*(?:,|&|and)\s*(?:cash\s+equivalents?|equivalents?|short[\s-]term\s+(?:investments?|marketable\s+securities)|marketable\s+(?:securities|investments)|treasury\s+securities|st\s+inv(?:estments?)?))+\b",
                        low,
                    )
                    and not re.search(r"\b(?:flow|per\s+share|%|yield|tax|taxes|change|beginning|ending|return|dividend|conversion)\b", low)
                ):
                    model.cash_and_st_inv = abs(fval) * val_mult

                # Explicit non-operating / strategic equity investments in the top DCF bridge input block (r <= 25)
                if sname == dcf_sheet and r <= 25:
                    if (
                        re.search(
                            r"^(?:plus:?\s*|less:?\s*)?(?:non[\s-]operating\s+(?:ai\s+)?equity\s+investments|non[\s-]marketable\s+equity\s+investments|strategic\s+equity\s*(?:&|and)\s*other\s+investments|long[\s-]term\s+fixed[\s-]income\s+investments)\b",
                            low,
                        )
                        and not re.search(r"\b(?:%|weight|yield|return|tax\s+rate)\b", low)
                    ):
                        model.non_operating_investments += abs(fval) * val_mult
                    elif re.search(r"deferred\s+tax\s+liability\s+on\s+(?:unrealized\s+)?equity\s+gains", low):
                        model.non_operating_investments -= abs(fval) * val_mult

                if (
                    model.diluted_shares is None
                    and re.search(
                        r"^(?:fully\s+diluted\s+shares|diluted\s+shares|shares\s+outstanding\s*\(diluted\))\b",
                        low,
                    )
                    and not re.search(r"\b(?:price|per\s+share|eps|market\s+cap|value|weight|%)\b", low)
                    and fval > 0
                ):
                    model.diluted_shares = _scale_shares_to_millions(fval, lbl, row_unit_ctx)

                if (
                    model.nci is None
                    and re.search(r"^(?:plus:?\s*|less:?\s*)?(?:non[\s-]?controlling|minority)\s+interests?\b", low)
                    and not re.search(r"\b(?:income|net\s+income|dividend|%|weight)\b", low)
                ):
                    model.nci = abs(fval) * val_mult

                if (
                    model.preferred is None
                    and re.search(r"^(?:plus:?\s*|less:?\s*)?(?:mandatory\s+convertible\s+)?preferred\s+(?:stock|equity|shares)\b", low)
                    and not re.search(r"\b(?:dividend|coupon|cost\s+of|kp|weight|%|yield|rate)\b", low)
                ):
                    model.preferred = abs(fval) * val_mult


def _detect_model_unit_mult(label: str, unit_ctx: str) -> float:
    """Detect whether a scalar summary row is stated in Billions, Trillions, Thousands, or Millions."""
    combined = f"{label} {unit_ctx}"
    if re.search(r"\b(?:millions?|mnok)\b|[\$€£¥]M\b|\(\s*(?:[\$€£¥]|NT\$|C\$|USD|EUR|GBP|JPY|TWD|NOK|CAD)?\s*M\s*\)", combined, re.IGNORECASE):
        return 1.0
    if re.search(r"\bbillions?\b|[\$€£¥]B\b|\(\s*(?:[\$€£¥]|NT\$|C\$|USD|EUR|GBP|JPY|TWD|NOK|CAD)?\s*B\s*\)", combined, re.IGNORECASE):
        return 1000.0
    if re.search(r"\btrillions?\b|[\$€£¥]T\b|\(\s*(?:[\$€£¥]|NT\$|C\$|USD|EUR|GBP|JPY|TWD|NOK|CAD)?\s*T\s*\)", combined, re.IGNORECASE):
        return 1_000_000.0
    if re.search(r"\bthousands?\b|[\$€£¥]K\b|\(\s*(?:[\$€£¥]|NT\$|C\$|USD|EUR|GBP|JPY|TWD|NOK|CAD)?\s*K\s*\)", combined, re.IGNORECASE):
        return 0.001
    return 1.0


def _scale_shares_to_millions(val: float, label: str, unit_ctx: str) -> float:
    """Normalize share count to millions strictly from explicit row label / Units column."""
    combined = f"{label} {unit_ctx}"
    if re.search(r"\b(?:millions?|mn)\b|\(\s*M\s*\)|\bM\s*(?:sh|shares)\b|\bM\b", combined):
        return val
    if re.search(r"\bthousands?\b|\(\s*K\s*\)|\b000s?\b|\bK\s*(?:sh|shares)\b", combined, re.IGNORECASE):
        return val / 1000.0
    if re.search(r"\bbillions?\b|\(\s*B\s*\)|\bB\s*(?:sh|shares)\b", combined, re.IGNORECASE):
        return val * 1000.0
    if re.search(r"\b(?:raw\s+shares|actual\s+shares|units:\s*shares)\b", combined, re.IGNORECASE):
        return val / 1_000_000.0
    return val


def _extract_comps_subject_ev(
    model: ModelExtraction,
    sheet_grids: dict[str, dict[int, dict[int, tuple[Any, str]]]],
    sheetnames: list[str],
    ticker: str,
) -> None:
    """Extract subject-company Market Cap, Gross Debt, Cash, and Current EV from Comparable Companies tab."""
    comp_sheet = _find_sheet(
        sheetnames,
        ("Comparable Companies", "Comps", "Comps & SOTP", "Comps & Sensitivity", "Peer Comps", "Trading Comps"),
    )
    if not comp_sheet or comp_sheet not in sheet_grids:
        return
    grid = sheet_grids[comp_sheet]
    hdr_r: int | None = None
    cols: dict[str, tuple[int, float]] = {}  # key -> (col_idx, unit_mult)
    ticker_col: int | None = None
    hdr_text_all = ""

    for r in sorted(grid)[:30]:
        found: dict[str, tuple[int, float]] = {}
        t_col: int | None = None
        row_strs: list[str] = []
        for c, (val, _) in grid[r].items():
            if not isinstance(val, str):
                continue
            s = val.strip()
            low = s.lower()
            row_strs.append(s)
            mult = _detect_model_unit_mult(s, "")
            if ("ticker" in low or low == "symbol") and t_col is None:
                t_col = c
            elif "mc" not in found and ("market cap" in low or "mkt cap" in low) and "/" not in low and "%" not in low:
                found["mc"] = (c, mult)
            elif "ev" not in found and ("enterprise value" in low or re.search(r"\bev\b", low)) and "/" not in low and "%" not in low and "multiple" not in low and "implied" not in low:
                found["ev"] = (c, mult)
            elif "debt" not in found and "debt" in low and "net" not in low and "/" not in low and "%" not in low and "ebitda" not in low:
                found["debt"] = (c, mult)
            elif "cash" not in found and "cash" in low and "/" not in low and "%" not in low and "flow" not in low:
                found["cash"] = (c, mult)
        if "mc" in found and "ev" in found:
            hdr_r = r
            cols = found
            ticker_col = t_col
            hdr_text_all = " | ".join(row_strs)
            break

    if hdr_r is None:
        return

    # Strictly require Comps table currency to match model.currency (never mix USD Comps into EUR/TWD/JPY model!)
    comps_ccy = _detect_currency_from_grid(grid, model.currency)
    hdr_ccy_grid = {1: {1: (hdr_text_all, "A1")}}
    comps_ccy = _detect_currency_from_grid(hdr_ccy_grid, comps_ccy)
    if comps_ccy.upper() != model.currency.upper():
        return

    tk_upper = ticker.upper()
    tk_base = tk_upper.split(".")[0]
    candidate_rows = [r for r in sorted(grid) if r > hdr_r]

    def _matches_ticker(row_cells: dict[int, tuple[Any, str]]) -> bool:
        if ticker_col is None:
            return False
        tk_cell = row_cells.get(ticker_col, (None, ""))[0]
        if not isinstance(tk_cell, str):
            return False
        tc = tk_cell.strip().upper()
        return tc in (tk_upper, tk_base) or tc.split(".")[0] == tk_base

    def _matches_subject_marker(row_cells: dict[int, tuple[Any, str]]) -> bool:
        # Check leftmost name column ONLY for explicit "(Target" / "(Subject" / "— Target" / "— Subject"
        first_str = next((str(v).strip().lower() for _, (v, _) in sorted(row_cells.items()) if isinstance(v, str) and v.strip()), "")
        if "target corp" in first_str:
            return False
        return bool(re.search(r"(?:\(\s*|[—–-]\s*)(?:target|subject)\b", first_str))

    # Two-pass search: Pass 1 = exact Ticker column match; Pass 2 = explicit Subject/Target marker
    matched_row_cells: dict[int, tuple[Any, str]] | None = None
    for matcher in (_matches_ticker, _matches_subject_marker):
        for r in candidate_rows:
            row_cells = grid[r]
            if not matcher(row_cells):
                continue
            mc_c, _ = cols["mc"]
            ev_c, _ = cols["ev"]
            if _is_num(row_cells.get(mc_c, (None, ""))[0]) and _is_num(row_cells.get(ev_c, (None, ""))[0]):
                matched_row_cells = row_cells
                break
        if matched_row_cells is not None:
            break

    if matched_row_cells is None:
        return

    mc_c, mc_m = cols["mc"]
    ev_c, ev_m = cols["ev"]
    mc_val = float(matched_row_cells[mc_c][0]) * mc_m
    ev_val = float(matched_row_cells[ev_c][0]) * ev_m
    if mc_val <= 0 or ev_val <= 0:
        return

    if model.market_cap is None:
        model.market_cap = mc_val
    if model.current_ev is None:
        model.current_ev = ev_val
    if model.gross_debt is None and "debt" in cols:
        dc, dm = cols["debt"]
        dv = matched_row_cells.get(dc, (None, ""))[0]
        if _is_num(dv):
            model.gross_debt = abs(float(dv)) * dm
    if model.cash_and_st_inv is None and "cash" in cols:
        cc, cm = cols["cash"]
        cv = matched_row_cells.get(cc, (None, ""))[0]
        if _is_num(cv):
            model.cash_and_st_inv = abs(float(cv)) * cm


def _fallback_ev_components_from_bs(model: ModelExtraction) -> None:
    """Fall back to latest actual Balance Sheet column for gross_debt, cash_and_st_inv, or nci when missing."""
    bs = model.statements.get("bs")
    if not bs or not bs.periods:
        return
    # Prefer latest LTM/quarterly actual stub if present, else latest historical FY
    ltm_periods = [p for p in bs.periods if p.kind == "ltm_stub"]
    hist_periods = [p for p in bs.periods if p.kind == "historical_fy" and p.fy_year is not None]
    target_period: PeriodColumn | None = None
    if ltm_periods:
        target_period = ltm_periods[-1]
    elif hist_periods:
        target_period = max(hist_periods, key=lambda p: p.fy_year or 0)
    if target_period is None:
        return
    plbl = target_period.norm_label

    if model.gross_debt is None and "total_debt" in bs.rows and plbl in bs.rows["total_debt"].values_by_period:
        model.gross_debt = abs(bs.rows["total_debt"].values_by_period[plbl][0])
    if model.cash_and_st_inv is None and "cash" in bs.rows and plbl in bs.rows["cash"].values_by_period:
        cash_row = bs.rows["cash"]
        c_val = abs(cash_row.values_by_period[plbl][0])
        if (
            "st_investments" in bs.rows
            and plbl in bs.rows["st_investments"].values_by_period
            and not re.search(r"short[\s-]term|marketable", cash_row.label, re.IGNORECASE)
        ):
            c_val += abs(bs.rows["st_investments"].values_by_period[plbl][0])
        model.cash_and_st_inv = c_val
    if model.nci is None and "nci" in bs.rows and plbl in bs.rows["nci"].values_by_period:
        model.nci = abs(bs.rows["nci"].values_by_period[plbl][0])


def _extract_valuation_summary_table(
    model: ModelExtraction,
    sheet_name: str,
    grid: dict[int, dict[int, tuple[Any, str]]],
) -> None:
    """Parse football-field / methodology table for active weights, blended base target, and 52W range."""
    weight_col: int | None = None
    base_col: int | None = None
    low_col: int | None = None
    high_col: int | None = None
    header_r: int | None = None
    label_c: int = 1
    hdr_currency: str | None = None

    for r in sorted(grid)[:40]:
        row_cells = grid[r]
        found_w = None
        found_b = None
        found_l = None
        found_h = None
        for c in sorted(row_cells):
            val, _ = row_cells[c]
            if not isinstance(val, str):
                continue
            low = val.strip().lower()
            if found_w is None and re.search(r"^weights?(?:\s*\(%\))?$|^weighting$", low):
                found_w = c
            elif found_b is None and re.search(r"^base\b|^mid\b", low) and "weighted" not in low:
                found_b = c
            elif found_l is None and re.search(r"^low\b|^bear\b", low) and "52" not in low:
                found_l = c
            elif found_h is None and re.search(r"^high\b|^bull\b", low) and "52" not in low:
                found_h = c
        if found_w is not None:
            header_r = r
            weight_col = found_w
            base_col = found_b
            low_col = found_l
            high_col = found_h
            str_cols = [c for c in sorted(row_cells) if isinstance(row_cells[c][0], str) and c < found_w]
            if str_cols:
                label_c = str_cols[0]
            # Infer currency from Low/Base/High column headers (e.g., "Low ($)", "Base (€)", "Low (¥)")
            hdr_joined = " ".join(str(row_cells[cc][0]) for cc in (low_col, base_col, high_col) if cc and cc in row_cells)
            hdr_ccy = _detect_currency_from_grid({1: {1: (hdr_joined, "A1")}}, "")
            if hdr_ccy:
                hdr_currency = hdr_ccy
            break

    if header_r is None or weight_col is None:
        return

    weights: list[tuple[str, float, str]] = []
    seen_blended = False
    for r in sorted(grid):
        if r <= header_r:
            continue
        row_cells = grid[r]
        lbl_cell = row_cells.get(label_c)
        if lbl_cell is None or not isinstance(lbl_cell[0], str):
            if weights and not row_cells:
                break
            continue
        lbl = re.sub(r"\s+", " ", lbl_cell[0].strip())
        low = lbl.lower()

        if "52-week" in low or "52w" in low:
            if low_col and low_col in row_cells and _is_num(row_cells[low_col][0]):
                model.week52_low = float(row_cells[low_col][0])
            if high_col and high_col in row_cells and _is_num(row_cells[high_col][0]):
                model.week52_high = float(row_cells[high_col][0])
            row_all_txt = " ".join(str(v) for v, _ in row_cells.values() if isinstance(v, str))
            row_ccy = _detect_currency_from_grid({1: {1: (row_all_txt, "A1")}}, "")
            if row_ccy:
                model.week52_currency = row_ccy
            elif hdr_currency:
                model.week52_currency = hdr_currency
            continue

        if re.search(r"\b(?:blended|total|weighted\s+average|composite)\b", low) and not seen_blended:
            if base_col and base_col in row_cells and _is_num(row_cells[base_col][0]):
                val_b = float(row_cells[base_col][0])
                if val_b > 0:
                    model.target_price_raw = val_b
                    if model.target_price_coord is None:
                        model.target_price_coord = f"{sheet_name}!{row_cells[base_col][1]}"
            seen_blended = True
            continue

        # Capture rounded 12M target row immediately beneath the blended row using base_col (e.g., AMZN R23)
        if seen_blended:
            if (
                model.target_price_rounded is None
                and re.search(r"\b(?:12[\s-]m(?:onth)?\s+)?(?:price\s+target|target\s+price)\b", low)
                and base_col
                and base_col in row_cells
                and _is_num(row_cells[base_col][0])
            ):
                val_r = float(row_cells[base_col][0])
                if val_r > 0:
                    model.target_price_rounded = val_r
                    model.target_price_coord = f"{sheet_name}!{row_cells[base_col][1]}"
            break

        w_cell = row_cells.get(weight_col)
        if w_cell is not None and _is_num(w_cell[0]):
            w_val = float(w_cell[0])
            if 0.0 <= w_val <= 1.001 and "memo" not in low and "reference" not in low:
                if w_val > 0:
                    weights.append((lbl, w_val, f"{sheet_name}!{w_cell[1]}"))

    if weights:
        model.methodology_weights = weights


def _check_dcf_sbc_addback(xlsx_path: Path, dcf_sheet_name: str | None) -> list[str]:
    """Read-only scan of DCF sheet formulas to flag silent SBC add-backs inside UFCF rows."""
    if not dcf_sheet_name:
        return []
    try:
        import openpyxl
    except ImportError:
        return []

    suspects: list[str] = []
    wb = None
    try:
        wb = openpyxl.load_workbook(xlsx_path, data_only=False, read_only=True)
        if dcf_sheet_name not in wb.sheetnames:
            return []
        ws = wb[dcf_sheet_name]
        ws.reset_dimensions()

        sbc_rows: set[int] = set()
        ufcf_rows: list[tuple[int, str, list[tuple[str, str]]]] = []

        for r_idx, row in enumerate(ws.iter_rows(), start=1):
            label_text = ""
            formulas_in_row: list[tuple[str, str]] = []
            for c_idx, cell in enumerate(row, start=1):
                val = cell.value
                if c_idx <= 3 and isinstance(val, str) and not label_text:
                    label_text = val.strip()
                ftext = extract_formula_text(val, data_type=getattr(cell, "data_type", None))
                if ftext:
                    coord = getattr(cell, "coordinate", f"R{r_idx}C{c_idx}")
                    formulas_in_row.append((coord, ftext))
            low = label_text.lower()
            if re.search(r"\b(?:stock|share)[\s-]based\s+comp|\bsbc\b", low):
                if not re.search(
                    r"\b(?:less|deduct|subtract|as\s+real|depreciation|d&a)\b|\b(?:excl\.?|excluding|ex[\s-]?)\s*sbc\b",
                    low,
                ):
                    sbc_rows.add(r_idx)
            if re.search(r"\b(?:unlevered\s+free\s+cash\s+flow|ufcf)\b", low) and not re.search(
                r"\b(?:pv|present\s+value|discount|margin|growth|yield|terminal)\b", low
            ):
                ufcf_rows.append((r_idx, label_text, formulas_in_row))

        if sbc_rows and ufcf_rows:
            for r_idx, lbl, formulas in ufcf_rows:
                for coord, ftext in formulas:
                    # Check if formula explicitly adds (+<Col><sbc_row>)
                    for sbc_r in sbc_rows:
                        if re.search(rf"\+\s*\$?[A-Z]{{1,3}}\$?{sbc_r}\b", ftext, re.IGNORECASE):
                            suspects.append(
                                f"{dcf_sheet_name}!{coord} ({lbl}): formula '{ftext}' adds SBC row {sbc_r}"
                            )
                            break
    except Exception:
        return []
    finally:
        if wb is not None:
            wb.close()
    return suspects[:5]


def extract_model(
    xlsx_path: Path,
    default_currency: str = "USD",
    *,
    ticker: str | None = None,
    trading_currency: str | None = None,
    secondary_currency: str | None = None,
    secondary_symbol: str | None = None,
) -> ModelExtraction:
    """Perform a single-pass read-only extraction of an Excel financial model via xlsx_scan.py.

    Direction-aware secondary-price extraction uses `trading_currency`, `secondary_currency`, and
    `secondary_symbol` (automatically resolved from `get_issuer_info(ticker)` when `ticker` is
    provided and any of those arguments are omitted).
    """
    if ticker and (trading_currency is None or secondary_currency is None or secondary_symbol is None):
        from .registry import get_issuer_info

        reg_info = get_issuer_info(ticker)
        if trading_currency is None:
            trading_currency = reg_info.trading_currency
        if secondary_currency is None:
            secondary_currency = reg_info.secondary_currency
        if secondary_symbol is None:
            secondary_symbol = reg_info.yf_secondary

    # Pre-inspect OOXML XML (never mutates file)
    xml_info = inspect_workbook_xml(xlsx_path)
    scan = scan_workbook_formulas(
        xlsx_path,
        capture_sheet_grids=True,
        capture_defined_names=True,
    )

    model = ModelExtraction(
        path=xlsx_path,
        sheetnames=scan.get("sheetnames", []),
        total_formulas=int(scan["total_formulas"]),
        uncached_formulas=max(
            int(scan["uncached_formulas"]),
            int(xml_info["uncached_formulas"] or 0),
        ),
        data_table_formulas=max(
            int(scan["data_table_formulas"]),
            len(xml_info.get("data_tables", [])),
        ),
        total_errors=int(scan["total_errors"]),
        error_summary=scan.get("error_summary", {}),
    )

    sheet_grids: dict[str, dict[int, dict[int, tuple[Any, str]]]] = scan.get("sheet_grids", {})

    # Resolve defined names to their cached values
    for dn_name, (sn, r_idx, c_idx) in scan.get("defined_names", {}).items():
        cell = sheet_grids.get(sn, {}).get(r_idx, {}).get(c_idx)
        if cell is not None:
            model.defined_names[dn_name.lower()] = (cell[0], f"{sn}!{cell[1]}")

    # Extract valuation & WACC first so valuation_date is available for unlabeled integer period cutoff
    _extract_valuation_and_wacc(
        model,
        sheet_grids,
        model.sheetnames,
        trading_currency=trading_currency,
        secondary_currency=secondary_currency,
        secondary_symbol=secondary_symbol,
    )
    val_cutoff_year: int | None = None
    if model.valuation_date and len(model.valuation_date) >= 4 and model.valuation_date[:4].isdigit():
        val_cutoff_year = int(model.valuation_date[:4]) - 1
    else:
        m_fn_yr = re.search(r"(202\d)-\d{2}-\d{2}", xlsx_path.name)
        if m_fn_yr:
            val_cutoff_year = int(m_fn_yr.group(1)) - 1

    # Locate & parse statements (strictly per-statement basis — NEVER propagate across statements!)
    is_sheet = _find_sheet(model.sheetnames, IS_ALIASES)
    bs_sheet = _find_sheet(model.sheetnames, BS_ALIASES)
    cf_sheet = _find_sheet(model.sheetnames, CF_ALIASES)

    if is_sheet and is_sheet in sheet_grids:
        model.currency = _detect_currency_from_grid(sheet_grids[is_sheet], default_currency)
        # Detect statement-level Billions scale (e.g., "Units: JPY Billions", "Line Item (JPY Billions)")
        is_banner_parts: list[str] = []
        for r_idx in sorted(sheet_grids[is_sheet])[:6]:
            for _c_idx, (c_val, _coord) in sheet_grids[is_sheet][r_idx].items():
                if isinstance(c_val, str) and c_val.strip():
                    is_banner_parts.append(c_val.strip())
        is_banner_txt = " | ".join(is_banner_parts)
        if (
            re.search(r"\b(?:units?:\s*(?:[\$€£¥]|USD|EUR|GBP|JPY|CHF|CAD|TWD|NOK|SEK)?\s*billions?|\(\s*(?:[\$€£¥]|USD|EUR|GBP|JPY|CHF|CAD|TWD|NOK|SEK)\s*billions?\s*\)|in\s+billions?)\b", is_banner_txt, re.IGNORECASE)
            and not re.search(r"\bmillions?\b", is_banner_txt, re.IGNORECASE)
        ):
            model.unit_scale = 1_000_000_000.0
        st_is = _parse_statement_tab(
            is_sheet, sheet_grids[is_sheet], IS_METRIC_RULES, stmt_key="is", cutoff_year=val_cutoff_year
        )
        model.statements["is"] = st_is
        model.basis_notes.extend(st_is.basis_notes)
    else:
        model.currency = default_currency

    if bs_sheet and bs_sheet in sheet_grids:
        st_bs = _parse_statement_tab(
            bs_sheet, sheet_grids[bs_sheet], BS_METRIC_RULES, stmt_key="bs", cutoff_year=val_cutoff_year
        )
        model.statements["bs"] = st_bs
        model.basis_notes.extend(st_bs.basis_notes)

    if cf_sheet and cf_sheet in sheet_grids:
        st_cf = _parse_statement_tab(
            cf_sheet, sheet_grids[cf_sheet], CF_METRIC_RULES, stmt_key="cf", cutoff_year=val_cutoff_year
        )
        model.statements["cf"] = st_cf
        model.basis_notes.extend(st_cf.basis_notes)

    # Supplement EV bridge fields from Comparable Companies subject row & latest actual Balance Sheet
    inferred_ticker = ticker or xlsx_path.stem.split("_")[0]
    _extract_comps_subject_ev(model, sheet_grids, model.sheetnames, inferred_ticker)
    _fallback_ev_components_from_bs(model)

    dcf_sheet = _find_sheet(model.sheetnames, DCF_ALIASES)
    model.sbc_ufcf_addback_suspects = _check_dcf_sbc_addback(xlsx_path, dcf_sheet)

    return model
