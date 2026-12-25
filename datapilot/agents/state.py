"""Shared LangGraph state definition for the DataPilot AI multi-agent workflow."""

from __future__ import annotations

from typing import Any, TypedDict

import pandas as pd

from datapilot.domain.models import (
    ActionItem,
    ChartSpec,
    ClarificationQuestion,
    CleaningSummary,
    ColumnRoleMapping,
    ExportedFiles,
    Insight,
    KPI,
    RankedItem,
    SheetProfile,
    ValidationReport,
)


class AgentState(TypedDict, total=False):
    run_id: str
    file_path: str
    source_filename: str
    source_sha256: str
    output_dir: str
    user_overrides: dict[str, Any]
    llm_provider_used: str

    # Reader agent outputs
    raw_sheets: dict[str, pd.DataFrame]
    sheet_profiles: list[SheetProfile]
    primary_sheet: str
    column_mapping: ColumnRoleMapping
    clarifications: list[ClarificationQuestion]

    # Cleaning agent outputs
    cleaned_df: pd.DataFrame
    cleaned_sheets: dict[str, pd.DataFrame]
    cleaning_summary: CleaningSummary

    # BI agent outputs
    kpis: list[KPI]
    executive_summary: str
    insights: list[Insight]
    opportunities: list[str]
    performance_gaps: list[str]
    recommendations: list[str]
    action_plan: list[ActionItem]
    monthly_trends: list[dict[str, Any]]
    category_breakdown: list[RankedItem]
    region_breakdown: list[RankedItem]
    employee_breakdown: list[RankedItem]
    top_10_ranking: list[RankedItem]
    top_10_label: str

    # Visualization agent outputs
    charts: list[ChartSpec]

    # Report agent outputs
    exports: ExportedFiles

    # Validation agent outputs
    validation: ValidationReport

    # Trace log
    agent_trace: list[dict[str, Any]]
