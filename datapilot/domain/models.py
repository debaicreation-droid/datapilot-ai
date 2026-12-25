"""Typed domain models for DataPilot AI analysis pipeline."""

from __future__ import annotations

from datetime import datetime, timezone
from typing import Any, Literal

from pydantic import BaseModel, Field


class ColumnProfile(BaseModel):
    name: str
    normalized_name: str
    dtype: str
    semantic_role: str = "attribute"
    null_count: int = 0
    null_pct: float = 0.0
    unique_count: int = 0
    sample_values: list[str] = Field(default_factory=list)
    is_date: bool = False
    is_numeric: bool = False
    min_value: float | None = None
    max_value: float | None = None
    mean_value: float | None = None


class SheetProfile(BaseModel):
    sheet_name: str
    row_count: int
    column_count: int
    detected_header_row: int = 0
    duplicate_row_count: int = 0
    missing_cell_count: int = 0
    columns: list[ColumnProfile] = Field(default_factory=list)
    is_primary: bool = False


class ClarificationQuestion(BaseModel):
    id: str
    field: str
    question: str
    options: list[str]
    suggested_value: str | None = None
    reason: str


class ColumnRoleMapping(BaseModel):
    date_col: str | None = None
    revenue_col: str | None = None
    target_col: str | None = None
    cost_col: str | None = None
    profit_col: str | None = None
    quantity_col: str | None = None
    unit_price_col: str | None = None
    category_col: str | None = None
    region_col: str | None = None
    employee_col: str | None = None
    team_col: str | None = None
    product_col: str | None = None
    customer_col: str | None = None
    status_col: str | None = None
    id_col: str | None = None


class DataQualityIssue(BaseModel):
    severity: Literal["info", "warning", "critical"]
    category: Literal["missing_values", "duplicates", "anomalies", "type_coercion", "header_detection", "schema"]
    column: str | None = None
    affected_rows: int = 0
    description: str
    action_taken: str


class CleaningSummary(BaseModel):
    original_rows: int
    cleaned_rows: int
    records_discarded: int = 0
    duplicate_rows_flagged: int = 0
    missing_cells_before: int = 0
    missing_cells_after: int = 0
    anomaly_rows_flagged: int = 0
    transformations: list[str] = Field(default_factory=list)
    issues: list[DataQualityIssue] = Field(default_factory=list)


class KPI(BaseModel):
    id: str
    label: str
    value: float | str
    formatted_value: str
    unit: str = ""
    formula: str
    excel_formula: str = ""
    source_columns: list[str] = Field(default_factory=list)
    category: Literal["volume", "financial", "target", "growth", "performance", "quality"] = "financial"
    status: Literal["good", "warning", "critical", "neutral"] = "neutral"
    detail: str = ""


class RankedItem(BaseModel):
    name: str
    value: float
    share_pct: float = 0.0
    target: float | None = None
    achievement_pct: float | None = None
    records: int = 0


class Insight(BaseModel):
    title: str
    category: Literal["summary", "trend", "performance", "opportunity", "gap", "risk", "recommendation"]
    impact: Literal["high", "medium", "low"] = "medium"
    evidence: str
    narrative: str


class ActionItem(BaseModel):
    priority: Literal["P1", "P2", "P3"]
    initiative: str
    owner: str
    timeline: str
    expected_impact: str
    kpi_to_track: str


class ChartSpec(BaseModel):
    id: str
    title: str
    subtitle: str = ""
    chart_type: Literal["bar", "horizontal_bar", "line", "area", "pie", "grouped_bar", "scatter"]
    x_label: str = ""
    y_label: str = ""
    categories: list[str] = Field(default_factory=list)
    series: dict[str, list[float]] = Field(default_factory=dict)
    source_sheet: str = ""
    notes: str = ""


class ValidationCheck(BaseModel):
    name: str
    passed: bool
    expected: str = ""
    actual: str = ""
    message: str = ""


class ValidationReport(BaseModel):
    overall_passed: bool
    checks: list[ValidationCheck] = Field(default_factory=list)
    warnings: list[str] = Field(default_factory=list)
    validated_at: datetime = Field(default_factory=lambda: datetime.now(timezone.utc))


class ExportedFiles(BaseModel):
    pptx_path: str | None = None
    xlsx_path: str | None = None
    pdf_path: str | None = None
    html_path: str | None = None


class AnalysisResult(BaseModel):
    run_id: str
    source_filename: str
    source_sha256: str
    primary_sheet: str
    llm_provider_used: str = "Deterministic Engine (No LLM Key)"
    generated_at: datetime = Field(default_factory=lambda: datetime.now(timezone.utc))
    sheets: list[SheetProfile] = Field(default_factory=list)
    column_mapping: ColumnRoleMapping = Field(default_factory=ColumnRoleMapping)
    clarifications: list[ClarificationQuestion] = Field(default_factory=list)
    cleaning: CleaningSummary
    kpis: list[KPI] = Field(default_factory=list)
    executive_summary: str = ""
    insights: list[Insight] = Field(default_factory=list)
    opportunities: list[str] = Field(default_factory=list)
    performance_gaps: list[str] = Field(default_factory=list)
    recommendations: list[str] = Field(default_factory=list)
    action_plan: list[ActionItem] = Field(default_factory=list)
    monthly_trends: list[dict[str, Any]] = Field(default_factory=list)
    category_breakdown: list[RankedItem] = Field(default_factory=list)
    region_breakdown: list[RankedItem] = Field(default_factory=list)
    employee_breakdown: list[RankedItem] = Field(default_factory=list)
    top_10_ranking: list[RankedItem] = Field(default_factory=list)
    top_10_label: str = "Top 10"
    charts: list[ChartSpec] = Field(default_factory=list)
    exports: ExportedFiles = Field(default_factory=ExportedFiles)
    validation: ValidationReport | None = None
    agent_trace: list[dict[str, Any]] = Field(default_factory=list)
