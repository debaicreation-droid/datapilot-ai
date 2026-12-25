"""Agent 4: Visualization Agent.

Automatically selects chart types tailored to the available dimensions and metrics,
returning provider-agnostic ChartSpec objects usable by Plotly (Streamlit & HTML),
native PowerPoint charts (python-pptx), native Excel charts (XlsxWriter/OpenPyXL),
and ReportLab PDF charts.
"""

from __future__ import annotations

import time
from typing import Any

from datapilot.domain.models import ChartSpec, ColumnRoleMapping, RankedItem


def build_chart_specs(
    mapping: ColumnRoleMapping,
    monthly_trends: list[dict[str, Any]],
    category_breakdown: list[RankedItem],
    region_breakdown: list[RankedItem],
    employee_breakdown: list[RankedItem],
    top_10_ranking: list[RankedItem],
    top_10_label: str,
    primary_sheet: str,
) -> list[ChartSpec]:
    charts: list[ChartSpec] = []
    y_label = mapping.revenue_col or "Record Count"

    if monthly_trends:
        periods = [m["period"] for m in monthly_trends]
        series: dict[str, list[float]] = {y_label: [float(m["value"]) for m in monthly_trends]}
        has_target = all("target" in m and m["target"] is not None for m in monthly_trends)
        if has_target and mapping.target_col:
            series[mapping.target_col] = [float(m["target"]) for m in monthly_trends]
        charts.append(
            ChartSpec(
                id="monthly_trend",
                title=f"Monthly {y_label} Trend" + (" vs Target" if has_target else ""),
                subtitle="Time-series progression across active reporting periods",
                chart_type="line",
                x_label="Month",
                y_label=y_label,
                categories=periods,
                series=series,
                source_sheet=primary_sheet,
            )
        )

    if category_breakdown:
        top_cats = category_breakdown[:10]
        charts.append(
            ChartSpec(
                id="category_performance",
                title=f"{y_label} by {mapping.category_col or 'Category'}",
                subtitle="Category contribution comparison",
                chart_type="bar" if len(top_cats) <= 6 else "horizontal_bar",
                x_label=mapping.category_col or "Category",
                y_label=y_label,
                categories=[c.name for c in top_cats],
                series={y_label: [c.value for c in top_cats]},
                source_sheet=primary_sheet,
            )
        )
        if 2 <= len(top_cats) <= 6:
            charts.append(
                ChartSpec(
                    id="category_share",
                    title=f"{mapping.category_col or 'Category'} Share Mix",
                    subtitle="Percentage contribution of total",
                    chart_type="pie",
                    categories=[c.name for c in top_cats],
                    series={"Share %": [c.share_pct for c in top_cats]},
                    source_sheet=primary_sheet,
                )
            )

    if region_breakdown:
        top_regs = region_breakdown[:10]
        series_reg: dict[str, list[float]] = {y_label: [r.value for r in top_regs]}
        has_reg_target = all(r.target is not None for r in top_regs)
        if has_reg_target and mapping.target_col:
            series_reg[mapping.target_col] = [float(r.target or 0.0) for r in top_regs]
        charts.append(
            ChartSpec(
                id="regional_performance",
                title=f"Regional {y_label}" + (" vs Target" if has_reg_target else ""),
                subtitle="Geographic performance comparison",
                chart_type="grouped_bar" if has_reg_target else "bar",
                x_label=mapping.region_col or "Region",
                y_label=y_label,
                categories=[r.name for r in top_regs],
                series=series_reg,
                source_sheet=primary_sheet,
            )
        )

    if employee_breakdown:
        top_emp = employee_breakdown[:12]
        series_emp: dict[str, list[float]] = {y_label: [e.value for e in top_emp]}
        has_emp_target = all(e.target is not None for e in top_emp)
        if has_emp_target and mapping.target_col:
            series_emp[mapping.target_col] = [float(e.target or 0.0) for e in top_emp]
        charts.append(
            ChartSpec(
                id="employee_performance",
                title=f"{mapping.employee_col or mapping.team_col or 'Team'} Performance",
                subtitle="Ranked contributor comparison",
                chart_type="grouped_bar" if has_emp_target else "horizontal_bar",
                x_label=mapping.employee_col or mapping.team_col or "Contributor",
                y_label=y_label,
                categories=[e.name for e in top_emp],
                series=series_emp,
                source_sheet=primary_sheet,
            )
        )

    if top_10_ranking:
        charts.append(
            ChartSpec(
                id="top_10",
                title=top_10_label,
                subtitle=f"Highest contributing items by {y_label}",
                chart_type="horizontal_bar",
                x_label="Item",
                y_label=y_label,
                categories=[t.name for t in top_10_ranking],
                series={y_label: [t.value for t in top_10_ranking]},
                source_sheet=primary_sheet,
            )
        )

    return charts


def run_viz_agent(state: dict[str, Any]) -> dict[str, Any]:
    """LangGraph node: Auto-select charts tailored to computed BI datasets."""
    t0 = time.perf_counter()
    charts = build_chart_specs(
        mapping=state["column_mapping"],
        monthly_trends=state.get("monthly_trends", []),
        category_breakdown=state.get("category_breakdown", []),
        region_breakdown=state.get("region_breakdown", []),
        employee_breakdown=state.get("employee_breakdown", []),
        top_10_ranking=state.get("top_10_ranking", []),
        top_10_label=state.get("top_10_label", "Top 10"),
        primary_sheet=state["primary_sheet"],
    )
    trace = list(state.get("agent_trace") or [])
    trace.append(
        {
            "agent": "Visualization Agent",
            "status": "completed",
            "duration_ms": round((time.perf_counter() - t0) * 1000, 1),
            "summary": f"Selected {len(charts)} executive chart specification(s) matching dataset dimensions.",
        }
    )
    return {"charts": charts, "agent_trace": trace}
