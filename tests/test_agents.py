"""Tests for the 6-agent LangGraph pipeline and strict KPI truthfulness."""

from __future__ import annotations

from pathlib import Path

import openpyxl
import pandas as pd
from pptx import Presentation

from datapilot.agents.cleaning_agent import clean_dataframe
from datapilot.agents.reader_agent import infer_column_mapping, read_all_sheets
from datapilot.agents.workflow import execute_pipeline
from datapilot.core.security import sha256_file


def test_reader_detects_all_sheets_and_clarification(demo_xlsx: Path):
    sheets, hdrs = read_all_sheets(demo_xlsx)
    assert "Sales Data" in sheets
    assert "Regional Targets" in sheets
    assert hdrs["Sales Data"] == 0
    mapping, clarifications = infer_column_mapping(sheets["Sales Data"])
    assert mapping.date_col == "Order_Date"
    assert mapping.revenue_col == "Revenue"
    assert mapping.target_col == "Target"
    assert mapping.region_col == "Region"
    assert mapping.employee_col == "Sales_Rep"
    assert isinstance(clarifications, list)


def test_cleaning_preserves_all_records_and_flags_issues(demo_xlsx: Path):
    sheets, _ = read_all_sheets(demo_xlsx)
    raw = sheets["Sales Data"]
    mapping, _ = infer_column_mapping(raw)
    cleaned, summary = clean_dataframe(raw, mapping)

    assert len(cleaned) == len(raw)
    assert summary.records_discarded == 0
    assert summary.duplicate_rows_flagged >= 2
    assert summary.missing_cells_before >= 3
    assert summary.anomaly_rows_flagged >= 1
    assert "_is_duplicate" in cleaned.columns
    assert "_is_anomaly" in cleaned.columns


def test_full_pipeline_generates_and_validates_all_exports(demo_xlsx: Path, tmp_path: Path):
    out_dir = tmp_path / "artifacts"
    result = execute_pipeline(
        run_id="testrun123456",
        file_path=demo_xlsx,
        source_filename="demo_sales.xlsx",
        source_sha256=sha256_file(demo_xlsx),
        output_dir=out_dir,
    )

    assert result.validation is not None
    assert result.validation.overall_passed is True, f"Failed checks: {[c for c in result.validation.checks if not c.passed]}"
    assert len(result.agent_trace) == 6
    assert all(k.formula.strip() for k in result.kpis)
    lowest_kpi = next((k for k in result.kpis if k.id == "lowest_performer"), None)
    assert lowest_kpi is not None and lowest_kpi.value != "Unspecified"

    # Verify XLSX contents & native charts
    xlsx_path = Path(result.exports.xlsx_path)
    assert xlsx_path.exists()
    wb = openpyxl.load_workbook(xlsx_path, data_only=False)
    for req_sheet in ("Dashboard", "KPI Summary", "Pivot-style Analysis", "Cleaned Data", "Original Data", "Data Quality Audit"):
        assert req_sheet in wb.sheetnames
    dash = wb["Dashboard"]
    assert len(dash._charts) >= 3
    wb.close()

    # Verify PPTX slide count & native editable charts
    pptx_path = Path(result.exports.pptx_path)
    assert pptx_path.exists()
    prs = Presentation(str(pptx_path))
    assert 10 <= len(prs.slides) <= 15
    native_chart_count = sum(1 for s in prs.slides for sh in s.shapes if sh.has_chart)
    assert native_chart_count >= 4

    # Verify PDF & HTML
    pdf_path = Path(result.exports.pdf_path)
    assert pdf_path.exists() and pdf_path.read_bytes().startswith(b"%PDF-")
    html_path = Path(result.exports.html_path)
    assert html_path.exists() and "plotly" in html_path.read_text(encoding="utf-8").lower()


def test_minimal_csv_does_not_invent_unsupported_kpis(minimal_csv: Path, tmp_path: Path):
    result = execute_pipeline(
        run_id="mincsv123456",
        file_path=minimal_csv,
        source_filename="minimal.csv",
        source_sha256=sha256_file(minimal_csv),
        output_dir=tmp_path / "min_out",
    )
    kpi_ids = {k.id for k in result.kpis}
    assert "total_records" in kpi_ids
    assert "target_achievement" not in kpi_ids
    assert "period_growth" not in kpi_ids
    assert "best_performer" not in kpi_ids
    assert result.validation is not None and result.validation.overall_passed is True
    assert any(c.field == "revenue_col" for c in result.clarifications)


def test_header_row_detection_with_banner_rows(tmp_path: Path):
    path = tmp_path / "banner.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Report"
    ws.append(["ACME Corp Quarterly Sales Export"])
    ws.append(["Generated automatically"])
    ws.append([])
    ws.append(["Date", "Region", "Sales", "Target"])
    ws.append(["2026-01-15", "West", 12000, 10000])
    ws.append(["2026-02-15", "East", 15000, 14000])
    wb.save(path)

    sheets, hdrs = read_all_sheets(path)
    assert hdrs["Report"] == 3
    assert list(sheets["Report"].columns) == ["Date", "Region", "Sales", "Target"]
    assert len(sheets["Report"]) == 2
