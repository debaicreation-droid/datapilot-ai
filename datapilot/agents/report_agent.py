"""Agent 5: Presentation and Report Agent.

Generates the full executive BI deliverable package:
- Editable PowerPoint (.pptx) with native editable charts & shapes (10–15 slides)
- Editable Excel workbook (.xlsx) with Original Data, Cleaned Data, KPI Summary,
  Pivot-style Analysis, Dashboard, native Excel charts, live formulas & conditional formatting
- Executive PDF report (.pdf) via ReportLab
- Standalone interactive HTML dashboard (.html) with Plotly charts and dynamic filters
"""

from __future__ import annotations

import time
from pathlib import Path
from typing import Any

from datapilot.domain.models import AnalysisResult, ExportedFiles
from datapilot.exporters.excel_exporter import export_excel_workbook
from datapilot.exporters.html_exporter import export_html_dashboard
from datapilot.exporters.pdf_exporter import export_pdf_report
from datapilot.exporters.pptx_exporter import export_pptx_presentation


def run_report_agent(state: dict[str, Any]) -> dict[str, Any]:
    """LangGraph node: Generate all 4 deliverables (XLSX, PPTX, PDF, HTML)."""
    t0 = time.perf_counter()
    output_dir = Path(state["output_dir"])
    output_dir.mkdir(parents=True, exist_ok=True)
    run_id = state["run_id"]

    # Construct snapshot AnalysisResult for exporters
    result = AnalysisResult(
        run_id=run_id,
        source_filename=state["source_filename"],
        source_sha256=state["source_sha256"],
        primary_sheet=state["primary_sheet"],
        llm_provider_used=state.get("llm_provider_used", "Deterministic Engine (No LLM Key)"),
        sheets=state.get("sheet_profiles", []),
        column_mapping=state["column_mapping"],
        clarifications=state.get("clarifications", []),
        cleaning=state["cleaning_summary"],
        kpis=state.get("kpis", []),
        executive_summary=state.get("executive_summary", ""),
        insights=state.get("insights", []),
        opportunities=state.get("opportunities", []),
        performance_gaps=state.get("performance_gaps", []),
        recommendations=state.get("recommendations", []),
        action_plan=state.get("action_plan", []),
        monthly_trends=state.get("monthly_trends", []),
        category_breakdown=state.get("category_breakdown", []),
        region_breakdown=state.get("region_breakdown", []),
        employee_breakdown=state.get("employee_breakdown", []),
        top_10_ranking=state.get("top_10_ranking", []),
        top_10_label=state.get("top_10_label", "Top 10"),
        charts=state.get("charts", []),
        agent_trace=list(state.get("agent_trace") or []),
    )

    raw_df = state["raw_sheets"][state["primary_sheet"]]
    cleaned_df = state["cleaned_df"]
    stem = Path(state["source_filename"]).stem[:40] or "report"

    xlsx_path = output_dir / f"DataPilot_{stem}_{run_id[:6]}.xlsx"
    pptx_path = output_dir / f"DataPilot_{stem}_{run_id[:6]}.pptx"
    pdf_path = output_dir / f"DataPilot_{stem}_{run_id[:6]}.pdf"
    html_path = output_dir / f"DataPilot_{stem}_{run_id[:6]}.html"

    export_excel_workbook(result, raw_df, cleaned_df, state["raw_sheets"], xlsx_path)
    export_pptx_presentation(result, pptx_path)
    export_pdf_report(result, pdf_path)
    export_html_dashboard(result, cleaned_df, html_path)

    exports = ExportedFiles(
        xlsx_path=str(xlsx_path),
        pptx_path=str(pptx_path),
        pdf_path=str(pdf_path),
        html_path=str(html_path),
    )

    trace = list(state.get("agent_trace") or [])
    trace.append(
        {
            "agent": "Presentation & Report Agent",
            "status": "completed",
            "duration_ms": round((time.perf_counter() - t0) * 1000, 1),
            "summary": "Generated editable XLSX, native-chart PPTX, executive PDF, and interactive HTML dashboard.",
        }
    )

    return {"exports": exports, "agent_trace": trace}
