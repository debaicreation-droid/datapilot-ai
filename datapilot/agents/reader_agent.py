"""Agent 1: Excel Reader Agent.

Reads all worksheets from .xlsx/.xls or CSV files (using chunked loading for large CSVs),
detects header rows, infers column types and date columns, profiles every sheet,
maps semantic business roles, and flags ambiguous column meanings for user clarification.
"""

from __future__ import annotations

import re
import time
from pathlib import Path
from typing import Any

import numpy as np
import pandas as pd

from datapilot.core.config import get_settings
from datapilot.domain.models import (
    ClarificationQuestion,
    ColumnProfile,
    ColumnRoleMapping,
    SheetProfile,
)

# Role keyword dictionaries (ordered by specificity)
ROLE_KEYWORDS: dict[str, list[str]] = {
    "date_col": ["order_date", "sale_date", "transaction_date", "invoice_date", "date", "period", "month", "timestamp", "created_at", "closed_date"],
    "revenue_col": ["revenue", "total_sales", "sales_amount", "net_sales", "gross_sales", "sales", "amount", "turnover", "gmv", "billing", "total_amount", "value"],
    "target_col": ["target", "quota", "budget", "goal", "forecast", "planned", "plan_sales"],
    "cost_col": ["cost", "cogs", "expense", "spend", "total_cost", "unit_cost"],
    "profit_col": ["profit", "margin", "net_income", "ebitda", "gross_profit", "earnings"],
    "quantity_col": ["quantity", "qty", "units_sold", "units", "volume", "count", "items"],
    "unit_price_col": ["unit_price", "price", "rate", "asp", "selling_price"],
    "category_col": ["category", "product_line", "segment", "department", "vertical", "group", "type", "class"],
    "region_col": ["region", "territory", "zone", "country", "state", "city", "area", "branch", "location", "market"],
    "employee_col": ["employee", "sales_rep", "rep", "agent", "associate", "owner", "person", "staff", "manager", "seller", "executive", "account_exec"],
    "team_col": ["team", "squad", "pod", "division", "unit"],
    "product_col": ["product", "sku", "item_name", "item", "service", "offering"],
    "customer_col": ["customer", "client", "account", "buyer", "company", "organization"],
    "status_col": ["status", "stage", "deal_stage", "order_status", "state_status", "outcome"],
    "id_col": ["order_id", "transaction_id", "invoice_id", "deal_id", "record_id", "id"],
}

_CURRENCY_CLEAN_RE = re.compile(r"[\$,£€₹¥,\s]+")


def normalize_col_name(name: Any) -> str:
    s = str(name).strip().lower()
    s = re.sub(r"[^\w]+", "_", s)
    s = re.sub(r"_+", "_", s).strip("_")
    return s or "column"


def _detect_header_row(preview_df: pd.DataFrame) -> int:
    """Heuristically find the header row in the first 10 rows of a sheet."""
    if preview_df.empty:
        return 0
    best_row = 0
    best_score = -1.0
    max_scan = min(len(preview_df), 10)
    for idx in range(max_scan):
        row = preview_df.iloc[idx]
        non_null = row.dropna()
        if len(non_null) == 0:
            continue
        str_count = sum(1 for v in non_null if isinstance(v, str) and not v.strip().replace(".", "", 1).isdigit())
        unique_ratio = len(set(str(v).strip() for v in non_null)) / max(len(non_null), 1)
        density = len(non_null) / max(len(row), 1)
        # Prefer dense, mostly-string, unique rows
        score = density * 2.0 + (str_count / len(non_null)) * 2.5 + unique_ratio * 1.5 - idx * 0.05
        if score > best_score:
            best_score = score
            best_row = idx
    return best_row


def _is_likely_numeric_series(series: pd.Series) -> bool:
    if pd.api.types.is_numeric_dtype(series) and not pd.api.types.is_bool_dtype(series):
        return True
    non_null = series.dropna()
    if len(non_null) == 0:
        return False
    sample = non_null.head(200).astype(str).str.strip()
    cleaned = sample.str.replace(_CURRENCY_CLEAN_RE, "", regex=True).str.replace("%", "", regex=False)
    parsed = pd.to_numeric(cleaned, errors="coerce")
    return float(parsed.notna().mean()) >= 0.85


def _is_likely_date_series(col_name: str, series: pd.Series) -> bool:
    if pd.api.types.is_datetime64_any_dtype(series):
        return True
    if pd.api.types.is_numeric_dtype(series):
        return False
    norm = normalize_col_name(col_name)
    name_hint = any(k in norm for k in ("date", "month", "period", "time", "created", "closed", "invoice", "quarter"))
    non_null = series.dropna()
    if len(non_null) == 0:
        return False
    sample = non_null.head(200).astype(str).str.strip()
    # Skip pure short codes or plain integers
    if sample.str.match(r"^\d{1,6}$").mean() > 0.8:
        return False
    parsed = pd.to_datetime(sample, errors="coerce", format="mixed")
    ratio = float(parsed.notna().mean())
    if name_hint and ratio >= 0.65:
        return True
    return ratio >= 0.85


def _read_csv_efficiently(path: Path, chunk_size: int) -> pd.DataFrame:
    """Read CSV safely with encoding fallback and chunking for large files."""
    file_mb = path.stat().st_size / (1024 * 1024)
    encodings = ("utf-8-sig", "utf-8", "latin-1")
    last_err: Exception | None = None
    for enc in encodings:
        try:
            if file_mb > 15:
                chunks = pd.read_csv(path, encoding=enc, chunksize=chunk_size, low_memory=False)
                return pd.concat(chunks, ignore_index=True)
            return pd.read_csv(path, encoding=enc, low_memory=False)
        except UnicodeDecodeError as exc:
            last_err = exc
    raise ValueError(f"Could not decode CSV file: {last_err}")


def read_all_sheets(file_path: str | Path) -> tuple[dict[str, pd.DataFrame], dict[str, int]]:
    """Load all worksheets from Excel or CSV, detecting header row per sheet."""
    path = Path(file_path)
    ext = path.suffix.lower()
    settings = get_settings()
    sheets: dict[str, pd.DataFrame] = {}
    header_rows: dict[str, int] = {}

    if ext == ".csv":
        df = _read_csv_efficiently(path, settings.csv_chunk_size)
        df.columns = [str(c).strip() if str(c).strip() else f"Column_{i+1}" for i, c in enumerate(df.columns)]
        sheets["Data"] = df
        header_rows["Data"] = 0
        return sheets, header_rows

    if ext in {".xlsx", ".xls"}:
        engine = "openpyxl" if ext == ".xlsx" else "xlrd"
        excel_file = pd.ExcelFile(path, engine=engine)
        for sheet_name in excel_file.sheet_names:
            preview = pd.read_excel(excel_file, sheet_name=sheet_name, header=None, nrows=12)
            if preview.dropna(how="all").empty:
                continue
            hdr_row = _detect_header_row(preview)
            df = pd.read_excel(excel_file, sheet_name=sheet_name, header=hdr_row)
            # Clean empty column names while preserving original column order and text
            clean_cols: list[str] = []
            seen: dict[str, int] = {}
            for i, col in enumerate(df.columns):
                base = str(col).strip()
                if not base or base.startswith("Unnamed:"):
                    base = f"Column_{i+1}"
                if base in seen:
                    seen[base] += 1
                    base = f"{base}_{seen[base]}"
                else:
                    seen[base] = 0
                clean_cols.append(base)
            df.columns = clean_cols
            # Drop only completely blank rows (not records with data)
            df = df.dropna(how="all").reset_index(drop=True)
            sheets[str(sheet_name)] = df
            header_rows[str(sheet_name)] = hdr_row
        return sheets, header_rows

    raise ValueError(f"Unsupported file format: {ext}")


def _candidate_columns_for_role(df: pd.DataFrame, role: str) -> list[str]:
    keywords = ROLE_KEYWORDS[role]
    scored: list[tuple[int, str]] = []
    for col in df.columns:
        norm = normalize_col_name(col)
        score = 0
        for idx, kw in enumerate(keywords):
            if norm == kw:
                score = 100 - idx
                break
            if kw in norm:
                score = max(score, 60 - idx)
        if score == 0:
            continue
        # Type suitability filter
        if role in {"revenue_col", "target_col", "cost_col", "profit_col", "quantity_col", "unit_price_col"}:
            if not _is_likely_numeric_series(df[col]):
                continue
        if role == "date_col" and not _is_likely_date_series(col, df[col]):
            continue
        if role in {"category_col", "region_col", "employee_col", "team_col", "product_col", "customer_col", "status_col"}:
            if _is_likely_numeric_series(df[col]) or _is_likely_date_series(col, df[col]):
                continue
        scored.append((score, col))
    scored.sort(key=lambda item: item[0], reverse=True)
    return [col for _, col in scored]


def infer_column_mapping(
    df: pd.DataFrame,
    overrides: dict[str, Any] | None = None,
) -> tuple[ColumnRoleMapping, list[ClarificationQuestion]]:
    """Infer semantic business roles for columns and raise clarification questions when ambiguous."""
    overrides = overrides or {}
    mapping_data: dict[str, str | None] = {}
    clarifications: list[ClarificationQuestion] = []
    used_cols: set[str] = set()

    # Apply explicit user overrides first
    for role in ROLE_KEYWORDS:
        override_val = overrides.get(role)
        if override_val == "__NONE__":
            mapping_data[role] = None
        elif override_val and override_val in df.columns:
            mapping_data[role] = str(override_val)
            used_cols.add(str(override_val))

    for role in ROLE_KEYWORDS:
        if role in mapping_data:
            continue
        candidates = [c for c in _candidate_columns_for_role(df, role) if c not in used_cols]
        if candidates:
            mapping_data[role] = candidates[0]
            # Flag ambiguity for high-impact roles when multiple strong candidates exist
            if (
                role in {"revenue_col", "target_col", "date_col", "employee_col", "region_col"}
                and len(candidates) > 1
            ):
                clarifications.append(
                    ClarificationQuestion(
                        id=f"clarify_{role}",
                        field=role,
                        question=f"Multiple columns could represent '{role.replace('_col', '').replace('_', ' ').title()}'. Which one should DataPilot AI use?",
                        options=candidates[:5] + ["__NONE__"],
                        suggested_value=candidates[0],
                        reason=f"Detected ambiguous candidates: {', '.join(candidates[:5])}.",
                    )
                )
            # Only reserve strictly exclusive metric/date roles
            if role in {"date_col", "revenue_col", "target_col", "cost_col", "profit_col"}:
                used_cols.add(candidates[0])
        else:
            mapping_data[role] = None

    # Special case: if no revenue_col found, ask user if numeric columns exist
    if not mapping_data.get("revenue_col"):
        numeric_cols = [
            c for c in df.columns
            if _is_likely_numeric_series(df[c]) and not normalize_col_name(c).endswith("_id") and normalize_col_name(c) != "id"
        ]
        if numeric_cols:
            clarifications.append(
                ClarificationQuestion(
                    id="clarify_revenue_col",
                    field="revenue_col",
                    question="No clear Revenue / Sales column was auto-detected. Which numeric column is your primary business metric (or choose None)?",
                    options=numeric_cols[:6] + ["__NONE__"],
                    suggested_value=None,
                    reason="Prevents inventing KPIs or picking the wrong metric column.",
                )
            )

    return ColumnRoleMapping(**mapping_data), clarifications


def profile_sheet(
    sheet_name: str,
    df: pd.DataFrame,
    header_row: int,
    mapping: ColumnRoleMapping | None = None,
    is_primary: bool = False,
) -> SheetProfile:
    role_lookup: dict[str, str] = {}
    if mapping:
        for role, col in mapping.model_dump().items():
            if col:
                role_lookup[col] = role.replace("_col", "")

    col_profiles: list[ColumnProfile] = []
    for col in df.columns:
        series = df[col]
        null_count = int(series.isna().sum())
        null_pct = round((null_count / max(len(df), 1)) * 100, 2)
        unique_count = int(series.nunique(dropna=True))
        is_date = _is_likely_date_series(col, series)
        is_num = (not is_date) and _is_likely_numeric_series(series)
        min_val = max_val = mean_val = None
        if is_num:
            cleaned = (
                series.dropna().astype(str).str.replace(_CURRENCY_CLEAN_RE, "", regex=True).str.replace("%", "", regex=False)
                if not pd.api.types.is_numeric_dtype(series)
                else series.dropna()
            )
            nums = pd.to_numeric(cleaned, errors="coerce").dropna()
            if not nums.empty and np.isfinite(nums).any():
                min_val = round(float(nums.min()), 2)
                max_val = round(float(nums.max()), 2)
                mean_val = round(float(nums.mean()), 2)

        samples = [str(v)[:60] for v in series.dropna().head(3).tolist()]
        col_profiles.append(
            ColumnProfile(
                name=str(col),
                normalized_name=normalize_col_name(col),
                dtype=str(series.dtype),
                semantic_role=role_lookup.get(col, "attribute"),
                null_count=null_count,
                null_pct=null_pct,
                unique_count=unique_count,
                sample_values=samples,
                is_date=is_date,
                is_numeric=is_num,
                min_value=min_val,
                max_value=max_val,
                mean_value=mean_val,
            )
        )

    return SheetProfile(
        sheet_name=sheet_name,
        row_count=int(len(df)),
        column_count=int(len(df.columns)),
        detected_header_row=header_row,
        duplicate_row_count=int(df.duplicated().sum()) if not df.empty else 0,
        missing_cell_count=int(df.isna().sum().sum()) if not df.empty else 0,
        columns=col_profiles,
        is_primary=is_primary,
    )


def select_primary_sheet(
    sheets: dict[str, pd.DataFrame],
    override_sheet: str | None = None,
) -> str:
    if not sheets:
        raise ValueError("No readable worksheets with data were found in the uploaded file.")
    if override_sheet and override_sheet in sheets:
        return override_sheet
    # Prefer the largest sheet with at least one numeric column
    scored: list[tuple[float, str]] = []
    for name, df in sheets.items():
        if df.empty:
            continue
        num_cols = sum(1 for c in df.columns if _is_likely_numeric_series(df[c]))
        lower = name.lower()
        name_bonus = 1.3 if any(k in lower for k in ("sales", "data", "raw", "transaction", "orders", "revenue")) else 1.0
        scored.append((len(df) * max(len(df.columns), 1) * (1.5 if num_cols else 0.4) * name_bonus, name))
    scored.sort(key=lambda item: item[0], reverse=True)
    if not scored:
        return next(iter(sheets.keys()))
    return scored[0][1]


def run_reader_agent(state: dict[str, Any]) -> dict[str, Any]:
    """LangGraph node: Read all worksheets, profile schema, detect roles & ambiguities."""
    t0 = time.perf_counter()
    file_path = state["file_path"]
    overrides = state.get("user_overrides") or {}

    raw_sheets, header_rows = read_all_sheets(file_path)
    primary_sheet = select_primary_sheet(raw_sheets, overrides.get("primary_sheet"))
    primary_df = raw_sheets[primary_sheet]

    mapping, clarifications = infer_column_mapping(primary_df, overrides)
    if len(raw_sheets) > 1 and not overrides.get("primary_sheet"):
        clarifications.insert(
            0,
            ClarificationQuestion(
                id="clarify_primary_sheet",
                field="primary_sheet",
                question="Your workbook contains multiple worksheets. Confirm which sheet should be the primary analytics table.",
                options=list(raw_sheets.keys()),
                suggested_value=primary_sheet,
                reason=f"Detected {len(raw_sheets)} sheets; auto-selected '{primary_sheet}' based on row count and numeric richness.",
            ),
        )

    profiles = [
        profile_sheet(
            name,
            df,
            header_rows.get(name, 0),
            mapping=mapping if name == primary_sheet else None,
            is_primary=(name == primary_sheet),
        )
        for name, df in raw_sheets.items()
    ]

    trace = list(state.get("agent_trace") or [])
    trace.append(
        {
            "agent": "Excel Reader Agent",
            "status": "completed",
            "duration_ms": round((time.perf_counter() - t0) * 1000, 1),
            "summary": f"Loaded {len(raw_sheets)} sheet(s), primary='{primary_sheet}' ({len(primary_df):,} rows × {len(primary_df.columns)} cols), {len(clarifications)} clarification(s).",
        }
    )

    return {
        "raw_sheets": raw_sheets,
        "sheet_profiles": profiles,
        "primary_sheet": primary_sheet,
        "column_mapping": mapping,
        "clarifications": clarifications,
        "agent_trace": trace,
    }
