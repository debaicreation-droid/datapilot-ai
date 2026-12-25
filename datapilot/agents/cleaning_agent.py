"""Agent 2: Data Cleaning Agent.

Performs non-destructive data cleaning while strictly preserving the original dataset:
- Never silently discards records or duplicates.
- Flags duplicates (_is_duplicate) and statistical outliers (_is_anomaly, _anomaly_columns).
- Trims whitespace, standardizes currency/numeric strings and date columns.
- Preserves nulls in numeric KPI columns (never fabricates zero values that distort averages).
- Logs every transformation and data quality issue in an auditable CleaningSummary.
"""

from __future__ import annotations

import re
import time
from typing import Any

import numpy as np
import pandas as pd

from datapilot.agents.reader_agent import _is_likely_date_series, _is_likely_numeric_series
from datapilot.domain.models import CleaningSummary, ColumnRoleMapping, DataQualityIssue

_CURRENCY_CLEAN_RE = re.compile(r"[\$,£€₹¥,\s]+")


def _clean_numeric_series(series: pd.Series) -> tuple[pd.Series, int]:
    """Convert formatted currency/percent strings to numeric while preserving true NaNs."""
    if pd.api.types.is_numeric_dtype(series) and not pd.api.types.is_bool_dtype(series):
        return series.astype(float), 0
    was_null = series.isna()
    as_str = series.astype(str).str.strip()
    is_pct = as_str.str.endswith("%", na=False)
    cleaned = as_str.str.replace(_CURRENCY_CLEAN_RE, "", regex=True).str.replace("%", "", regex=False)
    # Handle parenthesized negative numbers like (123.45)
    paren_neg = cleaned.str.match(r"^\(\d+(\.\d+)?\)$", na=False)
    cleaned = cleaned.where(~paren_neg, "-" + cleaned.str.strip("()"))
    numeric = pd.to_numeric(cleaned, errors="coerce")
    numeric = numeric.where(~is_pct, numeric / 100.0)
    numeric = numeric.where(~was_null, np.nan)
    coercion_losses = int((~was_null & numeric.isna()).sum())
    return numeric, coercion_losses


def _detect_outliers_iqr(series: pd.Series) -> pd.Series:
    """Return boolean mask of IQR outliers for a numeric series."""
    valid = series.dropna()
    if len(valid) < 8:
        return pd.Series(False, index=series.index)
    q1 = float(valid.quantile(0.25))
    q3 = float(valid.quantile(0.75))
    iqr = q3 - q1
    if iqr <= 0:
        return pd.Series(False, index=series.index)
    lower = q1 - 1.5 * iqr
    upper = q3 + 1.5 * iqr
    return (series < lower) | (series > upper)


def clean_dataframe(
    df: pd.DataFrame,
    mapping: ColumnRoleMapping | None = None,
) -> tuple[pd.DataFrame, CleaningSummary]:
    """Clean a DataFrame non-destructively and produce an audit summary."""
    original_rows = len(df)
    missing_before = int(df.isna().sum().sum()) if not df.empty else 0
    cleaned = df.copy(deep=True)
    issues: list[DataQualityIssue] = []
    transformations: list[str] = []

    if cleaned.empty:
        return cleaned, CleaningSummary(
            original_rows=0,
            cleaned_rows=0,
            records_discarded=0,
            issues=[
                DataQualityIssue(
                    severity="critical",
                    category="schema",
                    description="Primary worksheet contains 0 data rows.",
                    action_taken="Preserved empty structure; no KPIs computed.",
                )
            ],
        )

    # 1. Trim whitespace in text columns without changing missing values
    trimmed_cols = 0
    for col in cleaned.columns:
        if pd.api.types.is_object_dtype(cleaned[col]) or pd.api.types.is_string_dtype(cleaned[col]):
            mask = cleaned[col].notna()
            # Only trim string values, keep other objects intact
            new_col = cleaned[col].where(
                ~mask,
                cleaned[col].map(lambda x: x.strip() if isinstance(x, str) else x),
            )
            if not new_col.equals(cleaned[col]):
                cleaned[col] = new_col
                trimmed_cols += 1
    if trimmed_cols:
        transformations.append(f"Trimmed leading/trailing whitespace in {trimmed_cols} text column(s).")

    # 2. Identify & flag duplicate rows (DO NOT silently delete)
    dup_mask = cleaned.duplicated(keep="first")
    dup_count = int(dup_mask.sum())
    if dup_count > 0:
        issues.append(
            DataQualityIssue(
                severity="warning",
                category="duplicates",
                affected_rows=dup_count,
                description=f"Found {dup_count:,} exact duplicate row(s) ({dup_count / max(original_rows, 1) * 100:.1f}% of dataset).",
                action_taken="Preserved all records; flagged duplicates in '_is_duplicate' column.",
            )
        )
        transformations.append(f"Flagged {dup_count:,} duplicate row(s) in '_is_duplicate' without discarding any records.")

    # 3. Parse date columns and numeric columns
    date_candidates = set()
    if mapping and mapping.date_col and mapping.date_col in cleaned.columns:
        date_candidates.add(mapping.date_col)
    for col in cleaned.columns:
        if _is_likely_date_series(col, cleaned[col]):
            date_candidates.add(col)

    for col in sorted(date_candidates):
        was_null = cleaned[col].isna()
        parsed = pd.to_datetime(cleaned[col], errors="coerce", format="mixed")
        coercion_loss = int((~was_null & parsed.isna()).sum())
        cleaned[col] = parsed
        transformations.append(f"Parsed '{col}' as datetime.")
        if coercion_loss > 0:
            issues.append(
                DataQualityIssue(
                    severity="warning",
                    category="type_coercion",
                    column=col,
                    affected_rows=coercion_loss,
                    description=f"{coercion_loss:,} unparseable date value(s) in '{col}'.",
                    action_taken="Coerced invalid entries to NaT; original values remain in 'Original Data' sheet.",
                )
            )

    numeric_cols: list[str] = []
    for col in cleaned.columns:
        if col in date_candidates:
            continue
        if _is_likely_numeric_series(cleaned[col]):
            cleaned[col], loss = _clean_numeric_series(cleaned[col])
            numeric_cols.append(col)
            if loss > 0:
                issues.append(
                    DataQualityIssue(
                        severity="warning",
                        category="type_coercion",
                        column=col,
                        affected_rows=loss,
                        description=f"{loss:,} non-numeric value(s) in numeric column '{col}'.",
                        action_taken="Coerced invalid entries to NaN; preserved original text in 'Original Data' sheet.",
                    )
                )
    if numeric_cols:
        transformations.append(f"Standardized {len(numeric_cols)} numeric column(s) while preserving nulls.")

    # 4. Report missing values clearly (preserve NaN in numeric columns; do not fabricate zeros)
    for col in df.columns:
        miss = int(cleaned[col].isna().sum())
        if miss > 0:
            pct = miss / max(original_rows, 1) * 100
            sev = "critical" if pct >= 30 else ("warning" if pct >= 5 else "info")
            issues.append(
                DataQualityIssue(
                    severity=sev,
                    category="missing_values",
                    column=col,
                    affected_rows=miss,
                    description=f"Column '{col}' has {miss:,} missing value(s) ({pct:.1f}%).",
                    action_taken="Preserved as null (not zero-imputed) to prevent distorting KPIs and averages.",
                )
            )

    # 5. Detect anomalies using IQR on key numeric columns
    anomaly_mask = pd.Series(False, index=cleaned.index)
    anomaly_reasons: list[list[str]] = [[] for _ in range(len(cleaned))]
    target_metric_cols = numeric_cols[:8]
    if mapping and mapping.revenue_col and mapping.revenue_col in cleaned.columns and mapping.revenue_col not in target_metric_cols:
        target_metric_cols.insert(0, mapping.revenue_col)

    for col in target_metric_cols:
        # Skip ID columns
        if str(col).lower().endswith("_id") or str(col).lower() == "id":
            continue
        col_outliers = _detect_outliers_iqr(cleaned[col])
        outlier_count = int(col_outliers.sum())
        if outlier_count > 0:
            anomaly_mask = anomaly_mask | col_outliers
            for idx in cleaned.index[col_outliers]:
                anomaly_reasons[idx].append(col)
            issues.append(
                DataQualityIssue(
                    severity="info",
                    category="anomalies",
                    column=col,
                    affected_rows=outlier_count,
                    description=f"Detected {outlier_count:,} statistical outlier(s) in '{col}' using 1.5×IQR rule.",
                    action_taken="Flagged in '_is_anomaly' and '_anomaly_columns'; kept intact for executive review.",
                )
            )

    anomaly_count = int(anomaly_mask.sum())
    if anomaly_count > 0:
        transformations.append(f"Flagged {anomaly_count:,} row(s) containing statistical outliers.")

    # 6. Append non-destructive audit metadata columns
    cleaned.insert(0, "_row_id", range(1, len(cleaned) + 1))
    cleaned["_is_duplicate"] = dup_mask.values
    cleaned["_is_anomaly"] = anomaly_mask.values
    cleaned["_anomaly_columns"] = [", ".join(r) for r in anomaly_reasons]

    missing_after = int(cleaned[df.columns].isna().sum().sum())
    summary = CleaningSummary(
        original_rows=original_rows,
        cleaned_rows=len(cleaned),
        records_discarded=original_rows - len(cleaned),
        duplicate_rows_flagged=dup_count,
        missing_cells_before=missing_before,
        missing_cells_after=missing_after,
        anomaly_rows_flagged=anomaly_count,
        transformations=transformations,
        issues=issues,
    )
    return cleaned, summary


def run_cleaning_agent(state: dict[str, Any]) -> dict[str, Any]:
    """LangGraph node: Clean primary worksheet non-destructively with full audit trail."""
    t0 = time.perf_counter()
    raw_sheets: dict[str, pd.DataFrame] = state["raw_sheets"]
    primary_sheet: str = state["primary_sheet"]
    mapping: ColumnRoleMapping = state["column_mapping"]

    cleaned_df, summary = clean_dataframe(raw_sheets[primary_sheet], mapping)
    cleaned_sheets = {name: df.copy() for name, df in raw_sheets.items()}
    cleaned_sheets[primary_sheet] = cleaned_df

    trace = list(state.get("agent_trace") or [])
    trace.append(
        {
            "agent": "Data Cleaning Agent",
            "status": "completed",
            "duration_ms": round((time.perf_counter() - t0) * 1000, 1),
            "summary": (
                f"Preserved {summary.cleaned_rows:,}/{summary.original_rows:,} rows "
                f"(0 discarded), flagged {summary.duplicate_rows_flagged:,} duplicate(s), "
                f"{summary.anomaly_rows_flagged:,} anomaly row(s), {summary.missing_cells_before:,} missing cell(s)."
            ),
        }
    )

    return {
        "cleaned_df": cleaned_df,
        "cleaned_sheets": cleaned_sheets,
        "cleaning_summary": summary,
        "agent_trace": trace,
    }
