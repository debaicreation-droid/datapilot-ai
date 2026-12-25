"""Deep exporter verification tests: formulas, conditional formatting, native charts, and safety."""

from __future__ import annotations

from pathlib import Path

import openpyxl
import pandas as pd
from pptx import Presentation

from datapilot.agents.workflow import execute_pipeline
from datapilot.core.security import sha256_file


def test_excel_contains_live_formulas_conditional_formatting_and_no_injection(tmp_path: Path):
    src = tmp_path / "injection_test.csv"
    df = pd.DataFrame(
        {
            "Order_Date": pd.date_range("2026-01-01", periods=12, freq="MS"),
            "Region": ["North", "South", "=CMD|' /C calc'!A0"] * 4,
            "Category": ["SaaS", "Support"] * 6,
            "Sales_Rep": ["Alice", "Bob", "Carol"] * 4,
            "Revenue": [10000, 12000, 15000, 11000, 13000, 14000, 16000, 18000, 17000, 20000, 22000, 25000],
            "Target": [10000] * 12,
            "Cost": [5000] * 12,
        }
    )
    df.to_csv(src, index=False)

    result = execute_pipeline(
        run_id="injtest123456",
        file_path=src,
        source_filename="injection_test.csv",
        source_sha256=sha256_file(src),
        output_dir=tmp_path / "out",
    )

    wb = openpyxl.load_workbook(result.exports.xlsx_path, data_only=False)

    # 1. KPI Summary uses live formulas referencing Cleaned Data
    kpi_ws = wb["KPI Summary"]
    formulas = [
        kpi_ws.cell(row=r, column=2).value
        for r in range(5, kpi_ws.max_row + 1)
        if isinstance(kpi_ws.cell(row=r, column=2).value, str) and kpi_ws.cell(row=r, column=2).value.startswith("=")
    ]
    assert len(formulas) >= 4, f"Expected live formulas in KPI Summary, got: {formulas}"

    # 2. Pivot-style Analysis contains conditional formatting & formulas
    pivot_ws = wb["Pivot-style Analysis"]
    assert len(pivot_ws.conditional_formatting) >= 1

    # 3. Original Data neutralized formula injection strings
    orig_ws = wb["Original Data"]
    region_col = [orig_ws.cell(row=1, column=c).value for c in range(1, orig_ws.max_column + 1)].index("Region") + 1
    values = [orig_ws.cell(row=r, column=region_col).value for r in range(2, orig_ws.max_row + 1)]
    assert all(not (isinstance(v, str) and v.startswith("=CMD")) for v in values)
    assert any(isinstance(v, str) and v.startswith("'=CMD") for v in values)

    # 4. Dashboard has live linked KPIs + native charts
    dash_ws = wb["Dashboard"]
    assert len(dash_ws._charts) >= 3
    wb.close()

    # 5. PPTX has 12 slides, native editable charts, and zero raw PNG-only slide decks
    prs = Presentation(result.exports.pptx_path)
    assert len(prs.slides) == 12
    charts = [sh.chart for sl in prs.slides for sh in sl.shapes if sh.has_chart]
    assert len(charts) >= 4
    assert all(len(ch.series) >= 1 for ch in charts)
