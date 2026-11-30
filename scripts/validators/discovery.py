"""Canonical artifact discovery under research/companies/<TICKER>/."""

from __future__ import annotations

import json
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

DATE_RE = re.compile(r"(\d{4}-\d{2}-\d{2})")


@dataclass
class CompanyArtifacts:
    """Resolved paths to all canonical coverage artifacts for a single company."""

    ticker: str
    company_dir: Path
    model: Path | None = None
    valuation_md: Path | None = None
    research_md: Path | None = None
    thesis_md: Path | None = None
    docx: Path | None = None
    companyfacts: Path | None = None
    submissions: Path | None = None
    companyfacts_all: list[Path] = field(default_factory=list)
    submissions_all: list[Path] = field(default_factory=list)
    audited_financials: Path | None = None
    manifest_path: Path | None = None
    manifest: dict[str, Any] | None = None

    def to_rel_dict(self, repo_root: Path | None = None) -> dict[str, str | None]:
        def _fmt(p: Path | None) -> str | None:
            if p is None:
                return None
            if repo_root is not None:
                try:
                    return str(p.resolve().relative_to(repo_root.resolve()))
                except ValueError:
                    pass
            return str(p)

        return {
            "model": _fmt(self.model),
            "valuation_md": _fmt(self.valuation_md),
            "research_md": _fmt(self.research_md),
            "thesis_md": _fmt(self.thesis_md),
            "docx": _fmt(self.docx),
            "companyfacts": _fmt(self.companyfacts),
            "submissions": _fmt(self.submissions),
            "manifest": _fmt(self.manifest_path),
        }


def select_preferred_sec_file(paths: list[Path], preferred_cik: str | None) -> Path | None:
    """Pick the local SEC JSON file matching preferred_cik (filename or JSON 'cik'), falling back to paths[0]."""
    valid = [p for p in paths if p.is_file()]
    if not valid:
        return None
    if preferred_cik:
        norm_cik = str(preferred_cik).strip().zfill(10)
        unpadded = norm_cik.lstrip("0") or "0"
        for p in valid:
            if norm_cik in p.name or (len(unpadded) >= 5 and unpadded in p.name):
                return p
        for p in valid:
            try:
                data = json.loads(p.read_text(encoding="utf-8"))
                raw_cik = data.get("cik") if isinstance(data, dict) else None
                if raw_cik is not None and str(raw_cik).strip().zfill(10) == norm_cik:
                    return p
            except (OSError, json.JSONDecodeError):
                continue
    return valid[0]


def _pick_latest(paths: list[Path]) -> Path | None:
    """Pick the most recent artifact by ISO date in filename, falling back to mtime and name."""
    candidates = [p for p in paths if p.is_file() and not p.name.startswith("~$")]
    if not candidates:
        return None

    def _sort_key(p: Path) -> tuple[str, float, str]:
        matches = DATE_RE.findall(p.name)
        iso = matches[-1] if matches else ""
        try:
            mtime = p.stat().st_mtime
        except OSError:
            mtime = 0.0
        return (iso, mtime, p.name)

    return sorted(candidates, key=_sort_key)[-1]


def discover_company_artifacts(ticker: str, company_dir: Path) -> CompanyArtifacts:
    """Discover canonical model, reports, thesis, SEC caches, and optional manifest."""
    artifacts = CompanyArtifacts(ticker=ticker, company_dir=company_dir)
    if not company_dir.exists() or not company_dir.is_dir():
        return artifacts

    models_dir = company_dir / "models"
    if models_dir.is_dir():
        model = _pick_latest(list(models_dir.glob("*Financial_Model*.xlsx")))
        if model is None:
            model = _pick_latest(list(models_dir.glob("*Model*.xlsx")))
        if model is None:
            model = _pick_latest(list(models_dir.glob("*.xlsx")))
        artifacts.model = model

    reports_dir = company_dir / "reports"
    if reports_dir.is_dir():
        artifacts.valuation_md = _pick_latest(list(reports_dir.glob("*Valuation_Analysis*.md")))
        artifacts.research_md = _pick_latest(list(reports_dir.glob("*Research_Document*.md")))
        artifacts.docx = _pick_latest(list(reports_dir.glob("*Initiation_Report*.docx")))

    thesis = company_dir / "thesis.md"
    if thesis.is_file():
        artifacts.thesis_md = thesis

    data_dir = company_dir / "data"
    if data_dir.is_dir():
        cf_candidates = sorted(
            p for p in data_dir.rglob("*companyfacts*.json") if p.is_file()
        )
        if cf_candidates:
            # Prefer top-level canonical filenames over extra/nested companyfacts files
            cf_candidates.sort(
                key=lambda p: (
                    len(p.parts),
                    0 if p.name in ("companyfacts.json", "sec_companyfacts.json") else 1,
                    p.name,
                )
            )
            artifacts.companyfacts_all = list(cf_candidates)
            artifacts.companyfacts = cf_candidates[0]

        sub_candidates = sorted(
            p for p in data_dir.rglob("*submissions*.json") if p.is_file()
        )
        if sub_candidates:
            sub_candidates.sort(
                key=lambda p: (
                    len(p.parts),
                    0 if p.name in ("submissions.json", "sec_submissions.json") else 1,
                    p.name,
                )
            )
            artifacts.submissions_all = list(sub_candidates)
            artifacts.submissions = sub_candidates[0]

        audited = data_dir / "audited_financials.json"
        if audited.is_file():
            artifacts.audited_financials = audited

        manifest_p = data_dir / "coverage_manifest.json"
        if manifest_p.is_file():
            artifacts.manifest_path = manifest_p
            try:
                parsed = json.loads(manifest_p.read_text(encoding="utf-8"))
                if isinstance(parsed, dict):
                    artifacts.manifest = parsed
            except (OSError, json.JSONDecodeError):
                artifacts.manifest = None

    return artifacts


def discover_all_tickers(companies_root: Path) -> list[str]:
    """Return sorted list of covered ticker folder names under research/companies/."""
    if not companies_root.is_dir():
        return []
    tickers: list[str] = []
    for entry in sorted(companies_root.iterdir(), key=lambda p: p.name):
        if entry.is_dir() and not entry.name.startswith(".") and not entry.name.startswith("_"):
            tickers.append(entry.name)
    return tickers
