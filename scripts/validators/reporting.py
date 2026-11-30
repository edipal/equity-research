"""Terminal, JSON, and Markdown reporting utilities for verify_coverage."""

from __future__ import annotations

import json
from pathlib import Path

from .models import CompanyReport, RunReport, Severity


def format_terminal_summary(report: RunReport) -> str:
    """Format a concise human-readable terminal summary table."""
    report.finalize()
    lines: list[str] = []
    mode = report.mode
    lines.append(
        f"Deterministic Coverage Validation | Status: {report.status} | "
        f"Companies: {report.summary['companies']} | "
        f"Pillars: {','.join(mode.get('pillars', []))} | "
        f"Offline: {mode.get('offline', False)} | "
        f"VerifySecLive: {mode.get('verify_sec_live', False)} | "
        f"UseDiskCache: {mode.get('use_disk_cache', False)} | "
        f"CacheUsed: {mode.get('cache_used', False)}"
    )
    lines.append("-" * 92)
    lines.append(
        f"{'Ticker':<10} {'Status':<20} {'Pass':>5} {'Warn':>5} {'Fail':>5} {'Skip':>5}  Key Findings"
    )
    lines.append("-" * 92)

    for comp in report.companies:
        c = comp.counts
        if comp.error_message:
            note = f"ERROR: {comp.error_message[:48]}"
        else:
            fails = [chk.id for chk in comp.checks if chk.severity == Severity.FAIL]
            warns = [chk.id for chk in comp.checks if chk.severity == Severity.WARN]
            if fails:
                note = "FAIL: " + ", ".join(fails[:3]) + (f" (+{len(fails) - 3})" if len(fails) > 3 else "")
            elif comp.status == "UNVERIFIED":
                reasons = comp.unverified_reasons or comp.metadata.get("unverified_reasons") or ["missing ground truth"]
                note = "UNVERIFIED: " + "; ".join(reasons)[:52]
            elif warns:
                note = "WARN: " + ", ".join(warns[:3]) + (f" (+{len(warns) - 3})" if len(warns) > 3 else "")
            else:
                note = "All checks passed"
        lines.append(
            f"{comp.ticker:<10} {comp.status:<20} {c['pass']:>5} {c['warn']:>5} {c['fail']:>5} {c['skip']:>5}  {note}"
        )

    lines.append("-" * 92)
    cs = report.summary.get("company_statuses", {})
    lines.append(
        f"Totals: PASS={report.summary['pass']} WARN={report.summary['warn']} "
        f"FAIL={report.summary['fail']} SKIP={report.summary['skip']} | "
        f"Companies: PASS={cs.get('PASS', 0)}, WARN={cs.get('PASS_WITH_WARNINGS', 0)}, "
        f"FAIL={cs.get('FAIL', 0)}, UNVERIFIED={cs.get('UNVERIFIED', 0)}, ERROR={cs.get('ERROR', 0)}"
    )

    # For single-company runs, also print detailed FAIL/WARN/SKIP lines immediately
    if len(report.companies) == 1:
        comp = report.companies[0]
        flagged = [chk for chk in comp.checks if chk.severity in (Severity.FAIL, Severity.WARN)]
        if flagged:
            lines.append("")
            lines.append("Detailed FAIL / WARN Items:")
            for chk in flagged:
                lines.append(f"  [{chk.severity.value}] {chk.id} ({chk.metric}): {chk.message}")
        if comp.status == "UNVERIFIED" and comp.unverified_reasons:
            lines.append("")
            lines.append("UNVERIFIED Reasons:")
            for reason in comp.unverified_reasons:
                lines.append(f"  - {reason}")
    return "\n".join(lines)


def write_json_report(report: RunReport, out_path: Path) -> None:
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(json.dumps(report.to_dict(), indent=2), encoding="utf-8")


def render_markdown_report(report: RunReport) -> str:
    """Render a structured Markdown accuracy audit report."""
    report.finalize()
    cs = report.summary.get("company_statuses", {})

    # Per-pillar statistics
    pillar_stats: dict[str, dict[str, int]] = {
        "historical": {"pass": 0, "warn": 0, "fail": 0, "skip": 0},
        "market": {"pass": 0, "warn": 0, "fail": 0, "skip": 0},
        "consistency": {"pass": 0, "warn": 0, "fail": 0, "skip": 0},
    }
    for comp in report.companies:
        for chk in comp.checks:
            p = pillar_stats.setdefault(chk.pillar, {"pass": 0, "warn": 0, "fail": 0, "skip": 0})
            sev_key = chk.severity.value.lower()
            p[sev_key] = p.get(sev_key, 0) + 1

    lines: list[str] = [
        "# Deterministic Equity Research Accuracy Audit Report",
        "",
        f"- **Generated At (UTC):** `{report.generated_at}`",
        f"- **Overall Status:** `{report.status}`",
        f"- **Mode:** `offline={report.mode.get('offline')}`, "
        f"`verify_sec_live={report.mode.get('verify_sec_live', False)}`, "
        f"`use_disk_cache={report.mode.get('use_disk_cache', False)}`, "
        f"`cache_used={report.mode.get('cache_used', False)}`, "
        f"`pillars={','.join(report.mode.get('pillars', []))}`, "
        f"`tolerance={report.mode.get('tolerance_pct', 0.01) * 100:.1f}%`",
        f"- **Companies Audited:** **{report.summary['companies']}**",
        "",
        "## 1. Universe Scoreboard",
        "",
        "| Company Status | Count |",
        "|---|---:|",
        f"| `PASS` | {cs.get('PASS', 0)} |",
        f"| `PASS_WITH_WARNINGS` | {cs.get('PASS_WITH_WARNINGS', 0)} |",
        f"| `FAIL` | {cs.get('FAIL', 0)} |",
        f"| `UNVERIFIED` | {cs.get('UNVERIFIED', 0)} |",
        f"| `ERROR` | {cs.get('ERROR', 0)} |",
        "",
        "### Per-Pillar Check Breakdown",
        "",
        "| Pillar | PASS | WARN | FAIL | SKIP | Total |",
        "|---|---:|---:|---:|---:|---:|",
    ]
    for pname in ("historical", "market", "consistency"):
        ps = pillar_stats[pname]
        tot = ps["pass"] + ps["warn"] + ps["fail"] + ps["skip"]
        lines.append(
            f"| `{pname}` | {ps['pass']} | {ps['warn']} | {ps['fail']} | {ps['skip']} | {tot} |"
        )

    # Section 2: All FAIL Findings
    fail_rows: list[tuple[str, str, str, str, str]] = []
    for comp in report.companies:
        if comp.error_message:
            fail_rows.append((comp.ticker, "ENGINE", "ERROR", "Engine Error", comp.error_message))
        for chk in comp.checks:
            if chk.severity == Severity.FAIL:
                fail_rows.append((comp.ticker, chk.pillar, chk.id, chk.metric, chk.message))

    lines.extend(["", "## 2. Hard Failures (`FAIL`) Requiring Remediation", ""])
    if not fail_rows:
        lines.append("_Zero hard failures detected across all audited companies._")
    else:
        lines.append(f"Total `FAIL` checks: **{len(fail_rows)}**")
        lines.append("")
        lines.append("| Ticker | Pillar | Check ID | Metric | Details |")
        lines.append("|---|---|---|---|---|")
        for t, pil, cid, met, msg in fail_rows:
            safe_msg = msg.replace("|", "\\|").replace("\n", " ")
            lines.append(f"| `{t}` | `{pil}` | `{cid}` | {met} | {safe_msg} |")

    # Section 3: Warnings Summary
    warn_rows: list[tuple[str, str, str, str, str]] = []
    for comp in report.companies:
        for chk in comp.checks:
            if chk.severity == Severity.WARN:
                warn_rows.append((comp.ticker, chk.pillar, chk.id, chk.metric, chk.message))

    lines.extend(["", "## 3. Warnings (`WARN`) for Human Review", ""])
    if not warn_rows:
        lines.append("_Zero warnings emitted._")
    else:
        lines.append(f"Total `WARN` checks: **{len(warn_rows)}**")
        lines.append("")
        lines.append("| Ticker | Pillar | Check ID | Metric | Details |")
        lines.append("|---|---|---|---|---|")
        for t, pil, cid, met, msg in warn_rows:
            safe_msg = msg.replace("|", "\\|").replace("\n", " ")
            lines.append(f"| `{t}` | `{pil}` | `{cid}` | {met} | {safe_msg} |")

    # Section 4: Per-Company Matrix
    lines.extend(
        [
            "",
            "## 4. Per-Company Audit Matrix",
            "",
            "| Ticker | Status | Currency | Taxonomy | Valuation Date | PASS | WARN | FAIL | SKIP |",
            "|---|---|---|---|---|---:|---:|---:|---:|",
        ]
    )
    for comp in report.companies:
        m = comp.metadata
        c = comp.counts
        lines.append(
            f"| `{comp.ticker}` | `{comp.status}` | `{m.get('currency', '?')}` | "
            f"`{m.get('taxonomy', '?')}` | `{m.get('valuation_date', '?')}` | "
            f"{c['pass']} | {c['warn']} | {c['fail']} | {c['skip']} |"
        )

    lines.append("")
    return "\n".join(lines)


def write_markdown_report(report: RunReport, out_path: Path) -> None:
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(render_markdown_report(report), encoding="utf-8")
