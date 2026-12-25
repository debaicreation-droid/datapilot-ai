"""LangGraph multi-agent workflow orchestrating all 6 specialist DataPilot AI agents."""

from __future__ import annotations

from pathlib import Path
from typing import Any

from langgraph.graph import END, StateGraph

from datapilot.agents.bi_agent import run_bi_agent
from datapilot.agents.cleaning_agent import run_cleaning_agent
from datapilot.agents.reader_agent import run_reader_agent
from datapilot.agents.report_agent import run_report_agent
from datapilot.agents.state import AgentState
from datapilot.agents.validator_agent import run_validator_agent
from datapilot.agents.viz_agent import run_viz_agent
from datapilot.domain.models import AnalysisResult


def build_datapilot_graph():
    """Compile the 6-agent LangGraph StateGraph."""
    graph = StateGraph(AgentState)
    graph.add_node("reader", run_reader_agent)
    graph.add_node("cleaner", run_cleaning_agent)
    graph.add_node("bi", run_bi_agent)
    graph.add_node("viz", run_viz_agent)
    graph.add_node("report", run_report_agent)
    graph.add_node("validator", run_validator_agent)

    graph.set_entry_point("reader")
    graph.add_edge("reader", "cleaner")
    graph.add_edge("cleaner", "bi")
    graph.add_edge("bi", "viz")
    graph.add_edge("viz", "report")
    graph.add_edge("report", "validator")
    graph.add_edge("validator", END)
    return graph.compile()


def execute_pipeline(
    *,
    run_id: str,
    file_path: str | Path,
    source_filename: str,
    source_sha256: str,
    output_dir: str | Path,
    user_overrides: dict[str, Any] | None = None,
) -> AnalysisResult:
    """Execute the full autonomous BI pipeline and return a validated AnalysisResult."""
    app = build_datapilot_graph()
    initial_state: AgentState = {
        "run_id": run_id,
        "file_path": str(file_path),
        "source_filename": source_filename,
        "source_sha256": source_sha256,
        "output_dir": str(output_dir),
        "user_overrides": user_overrides or {},
        "agent_trace": [],
    }
    final_state = app.invoke(initial_state)

    return AnalysisResult(
        run_id=run_id,
        source_filename=source_filename,
        source_sha256=source_sha256,
        primary_sheet=final_state["primary_sheet"],
        llm_provider_used=final_state.get("llm_provider_used", "Deterministic Engine (No LLM Key)"),
        sheets=final_state.get("sheet_profiles", []),
        column_mapping=final_state["column_mapping"],
        clarifications=final_state.get("clarifications", []),
        cleaning=final_state["cleaning_summary"],
        kpis=final_state.get("kpis", []),
        executive_summary=final_state.get("executive_summary", ""),
        insights=final_state.get("insights", []),
        opportunities=final_state.get("opportunities", []),
        performance_gaps=final_state.get("performance_gaps", []),
        recommendations=final_state.get("recommendations", []),
        action_plan=final_state.get("action_plan", []),
        monthly_trends=final_state.get("monthly_trends", []),
        category_breakdown=final_state.get("category_breakdown", []),
        region_breakdown=final_state.get("region_breakdown", []),
        employee_breakdown=final_state.get("employee_breakdown", []),
        top_10_ranking=final_state.get("top_10_ranking", []),
        top_10_label=final_state.get("top_10_label", "Top 10"),
        charts=final_state.get("charts", []),
        exports=final_state["exports"],
        validation=final_state["validation"],
        agent_trace=final_state.get("agent_trace", []),
    )
