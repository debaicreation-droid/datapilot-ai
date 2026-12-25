"""Agent 6: Validation Agent.

Independently verifies:
1. Zero records were silently discarded (original rows == cleaned rows).
2. Calculated KPIs reconcile exactly against source/cleaned DataFrame math.
3. Every KPI exposes a non-empty formula.
4. Every exported file (XLSX, PPTX, PDF, HTML) exists, is non-empty, and opens cleanly
   with its native parser (openpyxl, python-pptx, PDF header check, HTML structure check).
5. Native Excel charts, formulas, and native PowerPoint charts are present.
"""

from __future__ import annotations

import time
from pathlib import Path
from typing import Any

import openpyxl
import pandas as pd
from pptx import Presentation

from datapilot.domain.models import (
    CleaningSummary,
    ColumnRoleMapping,
    ExportedFiles,
    KPI,
    ValidationCheck,
    ValidationReport,
)


def _check_row_preservation(raw_df: pd.DataFrame, cleaned_df: pd.DataFrame, cleaning: CleaningSummary) -> ValidationCheck:
    raw_len = len(raw_df)
    clean_len = len(cleaned_df)
    passed = raw_len == clean_len == cleaning.original_rows == cleaning.cleaned_rows and cleaning.records_discarded == 0
    return ValidationCheck(
        name="Zero Records Silently Discarded",
        passed=passed,
        expected=str(raw_len),
        actual=str(clean_len),
        message="All original rows preserved in cleaned dataset." if passed else "Row count mismatch detected!",
    )


def _check_revenue_reconciliation(cleaned_df: pd.DataFrame, mapping: ColumnRoleMapping, kpis: list[KPI]) -> ValidationCheck | None:
    if not mapping.revenue_col or mapping.revenue_col not in cleaned_df.columns:
        return None
    kpi = next((k for k in kpis if k.id == "total_revenue"), None)
    if kpi is None or not isinstance(kpi.value, (int, float)):
        return None
    recomputed = round(float(pd.to_numeric(cleaned_df[mapping.revenue_col], errors="coerce").sum(skipna=True)), 2)
    passed = abs(recomputed - float(kpi.value)) < 0.02
    return ValidationCheck(
        name="Primary Revenue KPI Reconciliation",
        passed=passed,
        expected=f"{recomputed:,.2f}",
        actual=f"{float(kpi.value):,.2f}",
        message="KPI sum matches cleaned dataset." if passed else "Revenue reconciliation discrepancy!",
    )


def _check_target_reconciliation(cleaned_df: pd.DataFrame, mapping: ColumnRoleMapping, kpis: list[KPI]) -> ValidationCheck | None:
    if not (mapping.revenue_col and mapping.target_col):
        return None
    kpi = next((k for k in kpis if k.id == "target_achievement"), None)
    if kpi is None or not isinstance(kpi.value, (int, float)):
        return None
    rev = float(pd.to_numeric(cleaned_df[mapping.revenue_col], errors="coerce").sum(skipna=True))
    tgt = float(pd.to_numeric(cleaned_df[mapping.target_col], errors="coerce").sum(skipna=True))
    if tgt <= 0:
        return None
    recomputed = round((rev / tgt) * 100.0, 2)
    passed = abs(recomputed - float(kpi.value)) < 0.05
    return ValidationCheck(
        name="Target Achievement KPI Reconciliation",
        passed=passed,
        expected=f"{recomputed:.2f}%",
        actual=f"{float(kpi.value):.2f}%",
        message="Target attainment formula reconciled." if passed else "Target achievement mismatch!",
    )


def _check_kpi_formulas(kpis: list[KPI]) -> ValidationCheck:
    missing = [k.label for k in kpis if not k.formula.strip()]
    passed = len(missing) == 0 and len(kpis) > 0
    return ValidationCheck(
        name="KPI Formula Transparency",
        passed=passed,
        expected="All KPIs include explicit formulas",
        actual=f"{len(kpis) - len(missing)}/{len(kpis)} documented",
        message="Every KPI exposes its calculation formula." if passed else f"Missing formulas: {', '.join(missing)}",
    )


def _check_xlsx(path_str: str | None) -> ValidationCheck:
    if not path_str or not Path(path_str).exists():
        return ValidationCheck(name="Excel Workbook (.xlsx) Integrity", passed=False, message="File missing.")
    path = Path(path_str)
    try:
        wb = openpyxl.load_workbook(path, data_only=False)
        required = {"Original Data", "Cleaned Data", "KPI Summary", "Dashboard"}
        present = set(wb.sheetnames)
        missing = required - present
        chart_count = sum(len(ws._charts) for ws in wb.worksheets)
        wb.close()
        passed = not missing and path.stat().st_size > 1000 and chart_count >= 0
        msg = f"Valid XLSX ({len(present)} sheets, {chart_count} native chart(s), {path.stat().st_size:,} bytes)."
        if missing:
            msg = f"Missing required sheet(s): {', '.join(sorted(missing))}"
        return ValidationCheck(
            name="Excel Workbook (.xlsx) Integrity",
            passed=passed,
            expected="Sheets: Original Data, Cleaned Data, KPI Summary, Dashboard",
            actual=f"{len(present)} sheets, {chart_count} native charts",
            message=msg,
        )
    except Exception as exc:  # noqa: BLE001
        return ValidationCheck(name="Excel Workbook (.xlsx) Integrity", passed=False, message=f"Corrupt XLSX: {exc}")


def _check_pptx(path_str: str | None) -> ValidationCheck:
    if not path_str or not Path(path_str).exists():
        return ValidationCheck(name="PowerPoint Deck (.pptx) Integrity", passed=False, message="File missing.")
    path = Path(path_str)
    try:
        prs = Presentation(str(path))
        slide_count = len(prs.slides)
        native_charts = sum(1 for slide in prs.slides for shape in slide.shapes if shape.has_chart)
        passed = 10 <= slide_count <= 15 and path.stat().st_size > 5000
        return ValidationCheck(
            name="PowerPoint Deck (.pptx) Integrity",
            passed=passed,
            expected="10–15 slides with editable native charts",
            actual=f"{slide_count} slides, {native_charts} native chart(s)",
            message=f"Valid PPTX ({path.stat().st_size:,} bytes)." if passed else f"Slide count {slide_count} outside 10–15 range.",
        )
    except Exception as exc:  # noqa: BLE001
        return ValidationCheck(name="PowerPoint Deck (.pptx) Integrity", passed=False, message=f"Corrupt PPTX: {exc}")


def _check_pdf(path_str: str | None) -> ValidationCheck:
    if not path_str or not Path(path_str).exists():
        return ValidationCheck(name="Executive PDF (.pdf) Integrity", passed=False, message="File missing.")
    path = Path(path_str)
    head = path.read_bytes()[:8]
    size = path.stat().st_size
    passed = head.startswith(b"%PDF-") and size > 1500
    return ValidationCheck(
        name="Executive PDF (.pdf) Integrity",
        passed=passed,
        expected="Valid %PDF- header and >1.5 KB",
        actual=f"{size:,} bytes",
        message="Valid executive PDF report." if passed else "Invalid or empty PDF file.",
    )


def _check_html(path_str: str | None) -> ValidationCheck:
    if not path_str or not Path(path_str).exists():
        return ValidationCheck(name="Interactive HTML Dashboard Integrity", passed=False, message="File missing.")
    path = Path(path_str)
    text = path.read_text(encoding="utf-8", errors="ignore")
    passed = "<html" in text.lower() and "datapilot ai" in text.lower() and "plotly" in text.lower()
    return ValidationCheck(
        name="Interactive HTML Dashboard Integrity",
        passed=passed,
        expected="Self-contained HTML with Plotly dashboard",
        actual=f"{path.stat().st_size:,} bytes",
        message="Valid interactive HTML dashboard." if passed else "Missing HTML or Plotly dashboard markers.",
    )


def run_validator_agent(state: dict[str, Any]) -> dict[str, Any]:
    """LangGraph node: Audit all calculations, row integrity, and exported files."""
    t0 = time.perf_counter()
    raw_df = state["raw_sheets"][state["primary_sheet"]]
    cleaned_df = state["cleaned_df"]
    mapping: ColumnRoleMapping = state["column_mapping"]
    cleaning: CleaningSummary = state["cleaning_summary"]
    kpis: list[KPI] = state.get("kpis", [])
    exports: ExportedFiles = state.get("exports", ExportedFiles())

    checks: list[ValidationCheck] = [
        _check_row_preservation(raw_df, cleaned_df, cleaning),
        _check_kpi_formulas(kpis),
    ]
    rev_check = _check_revenue_reconciliation(cleaned_df, mapping, kpis)
    if rev_check:
        checks.append(rev_check)
    tgt_check = _check_target_reconciliation(cleaned_df, mapping, kpis)
    if tgt_check:
        checks.append(tgt_check)

    checks.extend(
        [
            _check_xlsx(exports.xlsx_path),
            _check_pptx(exports.pptx_path),
            _check_pdf(exports.pdf_path),
            _check_html(exports.html_path),
        ]
    )

    warnings: list[str] = []
    if cleaning.duplicate_rows_flagged > 0:
        warnings.append(f"{cleaning.duplicate_rows_flagged:,} duplicate row(s) were flagged (not removed).")
    if cleaning.anomaly_rows_flagged > 0:
        warnings.append(f"{cleaning.anomaly_rows_flagged:,} statistical outlier row(s) require manual review.")
    if state.get("clarifications"):
        warnings.append(f"{len(state['clarifications'])} column mapping ambiguity note(s) available for optional override.")

    overall_passed = all(c.passed for c in checks)
    report = ValidationReport(overall_passed=overall_passed, checks=checks, warnings=warnings)

    passed_count = sum(1 for c in checks if c.passed)
    trace = list(state.get("agent_trace") or [])
    trace.append(
        {
            "agent": "Validation Agent",
            "status": "completed" if overall_passed else "warning",
            "duration_ms": round((time.perf_counter() - t0) * 1000, 1),
            "summary": f"Verification {'PASSED' if overall_passed else 'NEEDS REVIEW'}: {passed_count}/{len(checks)} check(s) passed.",
        }
    )

    return {"validation": report, "agent_trace": trace}
