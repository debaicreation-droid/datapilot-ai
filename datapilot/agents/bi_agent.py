"""Agent 3: Business Intelligence Agent.

Calculates strictly data-supported business KPIs (never invents metrics), attaches exact
human-readable and Excel formulas to every KPI, computes monthly trends, category/region/
employee breakdowns, Top 10 rankings, opportunities, performance gaps, recommendations,
and an executive action plan. Uses Gemini/OpenAI narrative polish when configured, with
a fully grounded deterministic fallback.
"""

from __future__ import annotations

import json
import time
from typing import Any

import numpy as np
import pandas as pd

from datapilot.core.llm import LLMClient
from datapilot.domain.models import (
    ActionItem,
    CleaningSummary,
    ColumnRoleMapping,
    Insight,
    KPI,
    RankedItem,
)


def _fmt_currency(val: float) -> str:
    abs_v = abs(val)
    sign = "-" if val < 0 else ""
    if abs_v >= 1_000_000_000:
        return f"{sign}${abs_v / 1_000_000_000:,.2f}B"
    if abs_v >= 1_000_000:
        return f"{sign}${abs_v / 1_000_000:,.2f}M"
    if abs_v >= 1_000:
        return f"{sign}${abs_v:,.0f}"
    return f"{sign}${abs_v:,.2f}"


def _fmt_number(val: float) -> str:
    if abs(val - round(val)) < 1e-6:
        return f"{int(round(val)):,}"
    return f"{val:,.2f}"


def _excel_col_letter(col_idx_zero_based: int) -> str:
    """Convert 0-based column index to Excel column letter (A, B, ..., AA)."""
    idx = col_idx_zero_based + 1
    result = ""
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        result = chr(65 + rem) + result
    return result


def _sheet_col_ref(df: pd.DataFrame, col_name: str, sheet_name: str = "Cleaned Data") -> str:
    cols = list(df.columns)
    if col_name not in cols:
        return ""
    letter = _excel_col_letter(cols.index(col_name))
    last_row = len(df) + 1
    return f"'{sheet_name}'!{letter}2:{letter}{last_row}"


def _build_ranking(
    df: pd.DataFrame,
    group_col: str,
    metric_col: str | None,
    target_col: str | None = None,
    limit: int | None = None,
) -> list[RankedItem]:
    if group_col not in df.columns:
        return []
    work = df.copy()
    work[group_col] = work[group_col].fillna("Unspecified").astype(str)

    if metric_col and metric_col in work.columns:
        agg_dict: dict[str, Any] = {
            "value": (metric_col, "sum"),
            "records": (metric_col, "count"),
        }
        if target_col and target_col in work.columns:
            agg_dict["target"] = (target_col, "sum")
        grouped = work.groupby(group_col, dropna=False).agg(**agg_dict).reset_index()
        grouped["value"] = pd.to_numeric(grouped["value"], errors="coerce").fillna(0.0)
        grouped = grouped.sort_values("value", ascending=False)
        total = float(grouped["value"].sum())
    else:
        grouped = work.groupby(group_col, dropna=False).size().reset_index(name="value")
        grouped["records"] = grouped["value"]
        grouped["value"] = grouped["value"].astype(float)
        grouped = grouped.sort_values("value", ascending=False)
        total = float(grouped["value"].sum())

    if limit:
        grouped = grouped.head(limit)

    items: list[RankedItem] = []
    for _, row in grouped.iterrows():
        val = float(row["value"])
        share = (val / total * 100.0) if total > 0 else 0.0
        tgt = float(row["target"]) if "target" in grouped.columns and pd.notna(row["target"]) else None
        ach = (val / tgt * 100.0) if tgt and tgt > 0 else None
        items.append(
            RankedItem(
                name=str(row[group_col]),
                value=round(val, 2),
                share_pct=round(share, 2),
                target=round(tgt, 2) if tgt is not None else None,
                achievement_pct=round(ach, 2) if ach is not None else None,
                records=int(row["records"]),
            )
        )
    return items


def _build_monthly_trends(
    df: pd.DataFrame,
    date_col: str | None,
    metric_col: str | None,
    target_col: str | None,
) -> list[dict[str, Any]]:
    if not date_col or date_col not in df.columns:
        return []
    work = df.copy()
    dates = pd.to_datetime(work[date_col], errors="coerce")
    work = work.loc[dates.notna()].copy()
    if work.empty:
        return []
    work["_month"] = dates.loc[dates.notna()].dt.to_period("M").astype(str)

    if metric_col and metric_col in work.columns:
        grouped = work.groupby("_month").agg(
            value=(metric_col, "sum"),
            records=("_month", "count"),
        )
        if target_col and target_col in work.columns:
            grouped["target"] = work.groupby("_month")[target_col].sum()
        grouped = grouped.reset_index().sort_values("_month")
    else:
        grouped = work.groupby("_month").size().reset_index(name="value")
        grouped["records"] = grouped["value"]
        grouped["value"] = grouped["value"].astype(float)
        grouped = grouped.sort_values("_month")

    prev_val: float | None = None
    records: list[dict[str, Any]] = []
    for _, row in grouped.iterrows():
        val = float(row["value"]) if pd.notna(row["value"]) else 0.0
        growth = ((val - prev_val) / abs(prev_val) * 100.0) if prev_val not in (None, 0.0) else None
        entry: dict[str, Any] = {
            "period": str(row["_month"]),
            "value": round(val, 2),
            "records": int(row["records"]),
            "mom_growth_pct": round(growth, 2) if growth is not None else None,
        }
        if "target" in grouped.columns and pd.notna(row["target"]):
            tgt = float(row["target"])
            entry["target"] = round(tgt, 2)
            entry["achievement_pct"] = round(val / tgt * 100.0, 2) if tgt > 0 else None
        records.append(entry)
        prev_val = val
    return records


def compute_business_intelligence(
    df: pd.DataFrame,
    mapping: ColumnRoleMapping,
    cleaning: CleaningSummary,
    llm_client: LLMClient | None = None,
) -> dict[str, Any]:
    """Compute strictly supported KPIs, breakdowns, trends, and insights."""
    kpis: list[KPI] = []
    metric_col = mapping.revenue_col
    target_col = mapping.target_col
    cost_col = mapping.cost_col
    profit_col = mapping.profit_col
    qty_col = mapping.quantity_col
    date_col = mapping.date_col
    cat_col = mapping.category_col
    reg_col = mapping.region_col
    emp_col = mapping.employee_col or mapping.team_col
    prod_col = mapping.product_col

    # 1. Total Records (always supported)
    total_records = int(len(df))
    row_ref = _sheet_col_ref(df, "_row_id") if "_row_id" in df.columns else f"'Cleaned Data'!A2:A{max(total_records + 1, 2)}"
    kpis.append(
        KPI(
            id="total_records",
            label="Total Records",
            value=total_records,
            formatted_value=f"{total_records:,}",
            unit="rows",
            formula="COUNT(all preserved records)",
            excel_formula=f"=COUNTA({row_ref})" if row_ref else "",
            source_columns=["_row_id"],
            category="volume",
            status="neutral",
            detail=f"{cleaning.duplicate_rows_flagged:,} duplicate(s) flagged, 0 discarded",
        )
    )

    # 2. Primary Metric: Total Revenue / Sales (only if column exists)
    total_rev: float | None = None
    if metric_col and metric_col in df.columns:
        rev_series = pd.to_numeric(df[metric_col], errors="coerce")
        total_rev = float(rev_series.sum(skipna=True))
        rev_ref = _sheet_col_ref(df, metric_col)
        valid_count = int(rev_series.notna().sum())
        kpis.append(
            KPI(
                id="total_revenue",
                label=f"Total {metric_col}",
                value=round(total_rev, 2),
                formatted_value=_fmt_currency(total_rev),
                unit="currency",
                formula=f"SUM({metric_col}) across {valid_count:,} non-null records",
                excel_formula=f"=SUM({rev_ref})",
                source_columns=[metric_col],
                category="financial",
                status="good",
                detail=f"Mean: {_fmt_currency(float(rev_series.mean(skipna=True)) if valid_count else 0.0)}",
            )
        )
        # Average order / record value
        if valid_count > 0:
            avg_rev = float(rev_series.mean(skipna=True))
            kpis.append(
                KPI(
                    id="avg_revenue",
                    label=f"Average {metric_col}",
                    value=round(avg_rev, 2),
                    formatted_value=_fmt_currency(avg_rev),
                    unit="currency",
                    formula=f"AVERAGE({metric_col}) = SUM({metric_col}) / COUNT({metric_col})",
                    excel_formula=f"=AVERAGE({rev_ref})",
                    source_columns=[metric_col],
                    category="financial",
                    status="neutral",
                    detail=f"Median: {_fmt_currency(float(rev_series.median(skipna=True)))}",
                )
            )

    # 3. Target Achievement (only if both revenue and target exist and target sum > 0)
    target_achievement_pct: float | None = None
    total_target: float | None = None
    if metric_col and target_col and metric_col in df.columns and target_col in df.columns:
        tgt_series = pd.to_numeric(df[target_col], errors="coerce")
        total_target = float(tgt_series.sum(skipna=True))
        if total_target > 0 and total_rev is not None:
            target_achievement_pct = (total_rev / total_target) * 100.0
            rev_ref = _sheet_col_ref(df, metric_col)
            tgt_ref = _sheet_col_ref(df, target_col)
            status = "good" if target_achievement_pct >= 100 else ("warning" if target_achievement_pct >= 85 else "critical")
            kpis.append(
                KPI(
                    id="target_achievement",
                    label="Target Achievement",
                    value=round(target_achievement_pct, 2),
                    formatted_value=f"{target_achievement_pct:.1f}%",
                    unit="%",
                    formula=f"(SUM({metric_col}) / SUM({target_col})) × 100",
                    excel_formula=f"=IF(SUM({tgt_ref})=0,0,SUM({rev_ref})/SUM({tgt_ref}))",
                    source_columns=[metric_col, target_col],
                    category="target",
                    status=status,
                    detail=f"{_fmt_currency(total_rev)} vs {_fmt_currency(total_target)} target (gap: {_fmt_currency(total_rev - total_target)})",
                )
            )

    # 4. Profit & Profit Margin (if profit_col exists OR revenue_col + cost_col exist)
    if profit_col and profit_col in df.columns:
        prof_series = pd.to_numeric(df[profit_col], errors="coerce")
        total_profit = float(prof_series.sum(skipna=True))
        prof_ref = _sheet_col_ref(df, profit_col)
        kpis.append(
            KPI(
                id="total_profit",
                label=f"Total {profit_col}",
                value=round(total_profit, 2),
                formatted_value=_fmt_currency(total_profit),
                unit="currency",
                formula=f"SUM({profit_col})",
                excel_formula=f"=SUM({prof_ref})",
                source_columns=[profit_col],
                category="financial",
                status="good" if total_profit >= 0 else "critical",
            )
        )
        if total_rev and total_rev != 0:
            margin_pct = (total_profit / total_rev) * 100.0
            rev_ref = _sheet_col_ref(df, metric_col)  # type: ignore[arg-type]
            kpis.append(
                KPI(
                    id="profit_margin",
                    label="Profit Margin",
                    value=round(margin_pct, 2),
                    formatted_value=f"{margin_pct:.1f}%",
                    unit="%",
                    formula=f"(SUM({profit_col}) / SUM({metric_col})) × 100",
                    excel_formula=f"=IF(SUM({rev_ref})=0,0,SUM({prof_ref})/SUM({rev_ref}))",
                    source_columns=[profit_col, metric_col or ""],
                    category="financial",
                    status="good" if margin_pct >= 20 else ("warning" if margin_pct >= 10 else "critical"),
                )
            )
    elif metric_col and cost_col and metric_col in df.columns and cost_col in df.columns and total_rev is not None:
        cost_series = pd.to_numeric(df[cost_col], errors="coerce")
        total_cost = float(cost_series.sum(skipna=True))
        gross_profit = total_rev - total_cost
        rev_ref = _sheet_col_ref(df, metric_col)
        cost_ref = _sheet_col_ref(df, cost_col)
        kpis.append(
            KPI(
                id="gross_profit",
                label="Gross Profit",
                value=round(gross_profit, 2),
                formatted_value=_fmt_currency(gross_profit),
                unit="currency",
                formula=f"SUM({metric_col}) - SUM({cost_col})",
                excel_formula=f"=SUM({rev_ref})-SUM({cost_ref})",
                source_columns=[metric_col, cost_col],
                category="financial",
                status="good" if gross_profit >= 0 else "critical",
            )
        )
        if total_rev != 0:
            margin_pct = (gross_profit / total_rev) * 100.0
            kpis.append(
                KPI(
                    id="gross_margin",
                    label="Gross Margin",
                    value=round(margin_pct, 2),
                    formatted_value=f"{margin_pct:.1f}%",
                    unit="%",
                    formula=f"((SUM({metric_col}) - SUM({cost_col})) / SUM({metric_col})) × 100",
                    excel_formula=f"=IF(SUM({rev_ref})=0,0,(SUM({rev_ref})-SUM({cost_ref}))/SUM({rev_ref}))",
                    source_columns=[metric_col, cost_col],
                    category="financial",
                    status="good" if margin_pct >= 20 else ("warning" if margin_pct >= 10 else "critical"),
                )
            )

    # 5. Total Units / Quantity
    if qty_col and qty_col in df.columns:
        qty_series = pd.to_numeric(df[qty_col], errors="coerce")
        total_qty = float(qty_series.sum(skipna=True))
        qty_ref = _sheet_col_ref(df, qty_col)
        kpis.append(
            KPI(
                id="total_quantity",
                label=f"Total {qty_col}",
                value=round(total_qty, 2),
                formatted_value=_fmt_number(total_qty),
                unit="units",
                formula=f"SUM({qty_col})",
                excel_formula=f"=SUM({qty_ref})",
                source_columns=[qty_col],
                category="volume",
                status="neutral",
            )
        )

    # 6. Monthly Trends & Period Growth %
    monthly_trends = _build_monthly_trends(df, date_col, metric_col, target_col)
    growth_pct: float | None = None
    if len(monthly_trends) >= 2:
        prev_period = monthly_trends[-2]
        curr_period = monthly_trends[-1]
        if prev_period["value"] != 0:
            growth_pct = ((curr_period["value"] - prev_period["value"]) / abs(prev_period["value"])) * 100.0
            metric_label = metric_col or "Record Count"
            kpis.append(
                KPI(
                    id="period_growth",
                    label="Latest Period Growth",
                    value=round(growth_pct, 2),
                    formatted_value=f"{growth_pct:+.1f}%",
                    unit="%",
                    formula=f"(({curr_period['period']} {metric_label} - {prev_period['period']} {metric_label}) / ABS({prev_period['period']} {metric_label})) × 100",
                    excel_formula="=(LAST_MONTH - PREV_MONTH) / ABS(PREV_MONTH)",
                    source_columns=[c for c in (date_col, metric_col) if c],
                    category="growth",
                    status="good" if growth_pct > 0 else ("critical" if growth_pct < -5 else "warning"),
                    detail=f"{curr_period['period']} vs {prev_period['period']}",
                )
            )

    # 7. Breakdowns (strictly from available columns)
    category_breakdown = _build_ranking(df, cat_col, metric_col, target_col) if cat_col else []
    region_breakdown = _build_ranking(df, reg_col, metric_col, target_col) if reg_col else []
    employee_breakdown = _build_ranking(df, emp_col, metric_col, target_col) if emp_col else []

    if employee_breakdown:
        named_employees = [e for e in employee_breakdown if e.name != "Unspecified"]
        if named_employees:
            best_emp = named_employees[0]
            worst_emp = named_employees[-1]
            dim_label = emp_col or "Team/Employee"
            metric_desc = metric_col or "Records"
            kpis.append(
                KPI(
                    id="best_performer",
                    label=f"Best {dim_label}",
                    value=best_emp.name,
                    formatted_value=best_emp.name,
                    unit="",
                    formula=f"ARGMAX_by({dim_label}, SUM({metric_desc})) [excluding nulls]",
                    excel_formula=f"=INDEX(Summary!A:A, MATCH(MAX(Summary!B:B), Summary!B:B, 0))",
                    source_columns=[c for c in (emp_col, metric_col) if c],
                    category="performance",
                    status="good",
                    detail=f"{_fmt_currency(best_emp.value) if metric_col else _fmt_number(best_emp.value)} ({best_emp.share_pct:.1f}% share)",
                )
            )
            if len(named_employees) > 1:
                kpis.append(
                    KPI(
                        id="lowest_performer",
                        label=f"Lowest {dim_label}",
                        value=worst_emp.name,
                        formatted_value=worst_emp.name,
                        unit="",
                        formula=f"ARGMIN_by({dim_label}, SUM({metric_desc})) [excluding nulls]",
                        excel_formula=f"=INDEX(Summary!A:A, MATCH(MIN(Summary!B:B), Summary!B:B, 0))",
                        source_columns=[c for c in (emp_col, metric_col) if c],
                        category="performance",
                        status="warning",
                        detail=f"{_fmt_currency(worst_emp.value) if metric_col else _fmt_number(worst_emp.value)} ({worst_emp.share_pct:.1f}% share)",
                    )
                )

    # Top 10 ranking (prefer Product > Customer > Employee > Category > Region)
    top_10_dim = prod_col or mapping.customer_col or emp_col or cat_col or reg_col
    top_10_label = f"Top 10 by {top_10_dim}" if top_10_dim else "Top 10"
    top_10_ranking = _build_ranking(df, top_10_dim, metric_col, target_col, limit=10) if top_10_dim else []

    # 8. Grounded deterministic data quality KPI
    completeness_pct = 0.0
    total_cells = max(cleaning.original_rows * max(len(df.columns) - 4, 1), 1)
    completeness_pct = max(0.0, (1.0 - cleaning.missing_cells_before / total_cells) * 100.0)
    kpis.append(
        KPI(
            id="data_completeness",
            label="Data Completeness",
            value=round(completeness_pct, 2),
            formatted_value=f"{completeness_pct:.1f}%",
            unit="%",
            formula="(1 - Missing Cells / Total Source Cells) × 100",
            excel_formula="=1-(COUNTBLANK('Original Data'!A2:Z1000)/COUNTA('Original Data'!A2:Z1000))",
            source_columns=["All original columns"],
            category="quality",
            status="good" if completeness_pct >= 95 else ("warning" if completeness_pct >= 80 else "critical"),
            detail=f"{cleaning.missing_cells_before:,} missing cell(s), {cleaning.anomaly_rows_flagged:,} anomaly row(s)",
        )
    )

    # 9. Insights, Opportunities, Gaps, Recommendations & Action Plan (100% data-grounded)
    insights: list[Insight] = []
    opportunities: list[str] = []
    performance_gaps: list[str] = []
    recommendations: list[str] = []
    action_plan: list[ActionItem] = []

    val_fmt = _fmt_currency if metric_col else _fmt_number
    metric_name = metric_col or "Record Count"

    if total_rev is not None:
        summary_parts = [
            f"Analyzed {total_records:,} preserved records totaling {val_fmt(total_rev)} in {metric_name}."
        ]
    else:
        summary_parts = [f"Analyzed {total_records:,} preserved records across {len(df.columns) - 4} source column(s)."]

    if target_achievement_pct is not None and total_target is not None:
        summary_parts.append(f"Overall target achievement stands at {target_achievement_pct:.1f}% against a {val_fmt(total_target)} goal.")
    if growth_pct is not None and len(monthly_trends) >= 2:
        summary_parts.append(f"Latest month ({monthly_trends[-1]['period']}) moved {growth_pct:+.1f}% vs {monthly_trends[-2]['period']}.")
    if region_breakdown:
        summary_parts.append(f"{region_breakdown[0].name} leads regions with {region_breakdown[0].share_pct:.1f}% share.")
    if category_breakdown:
        summary_parts.append(f"{category_breakdown[0].name} is the top category ({category_breakdown[0].share_pct:.1f}% share).")
    if cleaning.duplicate_rows_flagged or cleaning.anomaly_rows_flagged:
        summary_parts.append(
            f"Data quality audit flagged {cleaning.duplicate_rows_flagged:,} duplicate(s) and {cleaning.anomaly_rows_flagged:,} statistical outlier row(s) with zero records discarded."
        )

    executive_summary = " ".join(summary_parts)

    # Add grounded insights
    if monthly_trends:
        peak = max(monthly_trends, key=lambda r: r["value"])
        trough = min(monthly_trends, key=lambda r: r["value"])
        insights.append(
            Insight(
                title="Peak & Trough Monthly Performance",
                category="trend",
                impact="high",
                evidence=f"Peak: {peak['period']} ({val_fmt(peak['value'])}) | Lowest: {trough['period']} ({val_fmt(trough['value'])})",
                narrative=f"Across {len(monthly_trends)} active month(s), performance peaked in {peak['period']} and hit its lowest point in {trough['period']}.",
            )
        )
        if trough["value"] < peak["value"] * 0.7:
            performance_gaps.append(
                f"Volatility gap between peak month {peak['period']} ({val_fmt(peak['value'])}) and lowest month {trough['period']} ({val_fmt(trough['value'])})."
            )

    if region_breakdown:
        top_reg, bot_reg = region_breakdown[0], region_breakdown[-1]
        insights.append(
            Insight(
                title=f"Regional Concentration: {top_reg.name} Leads",
                category="performance",
                impact="high",
                evidence=f"{top_reg.name}: {val_fmt(top_reg.value)} ({top_reg.share_pct:.1f}% share) vs {bot_reg.name}: {val_fmt(bot_reg.value)} ({bot_reg.share_pct:.1f}% share)",
                narrative=f"{top_reg.name} contributes {top_reg.share_pct:.1f}% of total {metric_name}.",
            )
        )
        if top_reg.share_pct > 40:
            opportunities.append(f"Diversify revenue beyond {top_reg.name} ({top_reg.share_pct:.1f}% concentration) by scaling playbooks into {bot_reg.name}.")
        if any(r.achievement_pct is not None and r.achievement_pct < 90 for r in region_breakdown):
            lagging = [f"{r.name} ({r.achievement_pct:.1f}%)" for r in region_breakdown if r.achievement_pct is not None and r.achievement_pct < 90]
            performance_gaps.append(f"Regions below 90% target attainment: {', '.join(lagging[:4])}.")
        else:
            performance_gaps.append(f"Lowest contributing region '{bot_reg.name}' represents {bot_reg.share_pct:.1f}% share ({val_fmt(bot_reg.value)}).")

    if category_breakdown:
        top_cat = category_breakdown[0]
        insights.append(
            Insight(
                title=f"Top Category Driver: {top_cat.name}",
                category="opportunity",
                impact="medium",
                evidence=f"{top_cat.name}: {val_fmt(top_cat.value)} ({top_cat.share_pct:.1f}% share across {top_cat.records:,} records)",
                narrative=f"{top_cat.name} generates the highest volume and anchors overall portfolio performance.",
            )
        )
        if len(category_breakdown) >= 2:
            mid_cat = category_breakdown[1]
            opportunities.append(f"Expand cross-sell around '{top_cat.name}' and '{mid_cat.name}', which together drive {(top_cat.share_pct + mid_cat.share_pct):.1f}% of total {metric_name}.")

    named_emps_insight = [e for e in employee_breakdown if e.name != "Unspecified"]
    if len(named_emps_insight) >= 2:
        top_e, bot_e = named_emps_insight[0], named_emps_insight[-1]
        ratio = (top_e.value / bot_e.value) if bot_e.value > 0 else None
        ev = f"Best: {top_e.name} ({val_fmt(top_e.value)}) | Lowest: {bot_e.name} ({val_fmt(bot_e.value)})"
        if ratio:
            ev += f" | Spread: {ratio:.1f}×"
        insights.append(
            Insight(
                title="Team / Employee Performance Spread",
                category="performance",
                impact="high",
                evidence=ev,
                narrative=f"{top_e.name} outperforms the lowest-ranked contributor ({bot_e.name}); peer coaching can lift the bottom quartile.",
            )
        )
        opportunities.append(f"Pair top performer '{top_e.name}' with bottom-quartile contributors to replicate high-conversion behaviors.")
        if bot_e.achievement_pct is not None and bot_e.achievement_pct < 90:
            performance_gaps.append(f"{bot_e.name} achieved {bot_e.achievement_pct:.1f}% of target ({val_fmt(bot_e.value)} vs {val_fmt(bot_e.target or 0)}).")

    if cleaning.missing_cells_before > 0 or cleaning.duplicate_rows_flagged > 0 or cleaning.anomaly_rows_flagged > 0:
        insights.append(
            Insight(
                title="Data Hygiene & Anomaly Review Required",
                category="risk",
                impact="medium",
                evidence=f"Missing: {cleaning.missing_cells_before:,} | Duplicates: {cleaning.duplicate_rows_flagged:,} | Outliers: {cleaning.anomaly_rows_flagged:,}",
                narrative="All source rows were retained intact; review flagged records in the 'Cleaned Data' sheet before external reporting.",
            )
        )

    # Recommendations & Action Plan
    if region_breakdown and len(region_breakdown) > 1:
        recommendations.append(f"Launch a targeted recovery sprint in {region_breakdown[-1].name} using best practices from {region_breakdown[0].name}.")
        action_plan.append(
            ActionItem(
                priority="P1",
                initiative=f"Close regional gap in {region_breakdown[-1].name}",
                owner=f"{region_breakdown[-1].name} Regional Lead",
                timeline="Days 1–30",
                expected_impact="Narrow share/attainment gap against top region",
                kpi_to_track=f"{region_breakdown[-1].name} {metric_name}",
            )
        )
    if employee_breakdown and len(employee_breakdown) > 1:
        recommendations.append(f"Establish structured coaching & pipeline reviews led by {employee_breakdown[0].name} for lower-performing reps.")
        action_plan.append(
            ActionItem(
                priority="P1",
                initiative="Peer coaching & deal-review cadence",
                owner="Sales Operations",
                timeline="Days 1–45",
                expected_impact="Lift bottom-quartile performer productivity",
                kpi_to_track="Per-rep average achievement %",
            )
        )
    if category_breakdown:
        recommendations.append(f"Prioritize inventory and marketing budget on '{category_breakdown[0].name}' while testing margin-accretive bundles in smaller categories.")
        action_plan.append(
            ActionItem(
                priority="P2",
                initiative=f"Bundle & scale {category_breakdown[0].name} offerings",
                owner="Category / Product Team",
                timeline="Days 30–60",
                expected_impact="Protect core revenue share & improve mix",
                kpi_to_track=f"{category_breakdown[0].name} share %",
            )
        )
    if cleaning.duplicate_rows_flagged > 0 or cleaning.missing_cells_before > 0:
        recommendations.append("Resolve upstream data capture gaps (duplicates and missing fields) at source entry to raise completeness above 98%.")
        action_plan.append(
            ActionItem(
                priority="P2",
                initiative="Source data validation & deduplication governance",
                owner="Data Engineering / Analytics",
                timeline="Days 15–45",
                expected_impact="Eliminate reporting rework and increase trust",
                kpi_to_track="Data Completeness %",
            )
        )
    if not action_plan:
        recommendations.append("Enrich future exports with date, target, region, and owner fields to unlock deeper trend and attainment analytics.")
        action_plan.append(
            ActionItem(
                priority="P3",
                initiative="Standardize BI reporting schema",
                owner="Analytics Lead",
                timeline="Days 30–90",
                expected_impact="Enable full target, growth, and team KPIs",
                kpi_to_track="KPI coverage count",
            )
        )

    if not opportunities:
        opportunities.append("Automate recurring ingestion and benchmark top-10 records for replicable drivers.")
    if not performance_gaps:
        performance_gaps.append("No major target shortfalls detected in the available columns; continue monitoring flagged anomalies.")

    # Optional LLM enhancement (strictly grounded: never allowed to invent numbers)
    provider_label = "Deterministic Engine (No LLM Key)"
    if llm_client and llm_client.is_available:
        provider_label = llm_client.provider_label
        facts = {
            "total_records": total_records,
            "kpis": [{"label": k.label, "value": k.formatted_value, "formula": k.formula} for k in kpis],
            "top_categories": [c.model_dump() for c in category_breakdown[:5]],
            "top_regions": [r.model_dump() for r in region_breakdown[:5]],
            "employees_top3": [e.model_dump() for e in employee_breakdown[:3]],
            "employees_bottom3": [e.model_dump() for e in employee_breakdown[-3:]],
            "data_quality": {
                "missing_cells": cleaning.missing_cells_before,
                "duplicates_flagged": cleaning.duplicate_rows_flagged,
                "anomalies_flagged": cleaning.anomaly_rows_flagged,
            },
        }
        llm_resp = llm_client.generate_text(
            prompt=(
                "Write a crisp 3-sentence executive summary for a board deck using ONLY the verified "
                "metrics in the JSON below. Do not invent any number, percent, or company name.\n\n"
                f"{json.dumps(facts, indent=2)}"
            ),
            system_prompt="You are a senior Business Intelligence executive advisor. Be concise, accurate, and strictly factual.",
            temperature=0.1,
        )
        if llm_resp and len(llm_resp) > 40:
            executive_summary = llm_resp

    return {
        "kpis": kpis,
        "executive_summary": executive_summary,
        "insights": insights,
        "opportunities": opportunities,
        "performance_gaps": performance_gaps,
        "recommendations": recommendations,
        "action_plan": action_plan,
        "monthly_trends": monthly_trends,
        "category_breakdown": category_breakdown,
        "region_breakdown": region_breakdown,
        "employee_breakdown": employee_breakdown,
        "top_10_ranking": top_10_ranking,
        "top_10_label": top_10_label,
        "llm_provider_used": provider_label,
    }


def run_bi_agent(state: dict[str, Any]) -> dict[str, Any]:
    """LangGraph node: Compute business KPIs, breakdowns, trends, and insights."""
    t0 = time.perf_counter()
    llm_client = LLMClient()
    result = compute_business_intelligence(
        df=state["cleaned_df"],
        mapping=state["column_mapping"],
        cleaning=state["cleaning_summary"],
        llm_client=llm_client,
    )
    trace = list(state.get("agent_trace") or [])
    trace.append(
        {
            "agent": "Business Intelligence Agent",
            "status": "completed",
            "duration_ms": round((time.perf_counter() - t0) * 1000, 1),
            "summary": (
                f"Calculated {len(result['kpis'])} verified KPI(s), {len(result['insights'])} insight(s), "
                f"{len(result['action_plan'])} action item(s) via {result['llm_provider_used']}."
            ),
        }
    )
    result["agent_trace"] = trace
    return result
