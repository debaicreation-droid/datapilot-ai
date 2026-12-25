"""Editable Excel Workbook Exporter (.xlsx) using XlsxWriter.

Creates a board-ready, formula-driven workbook containing:
- Dashboard (executive KPI cards, native Excel charts, conditional formatting)
- KPI Summary (every KPI with live Excel formula, exact plain-English formula, source columns)
- Pivot-style Analysis (Monthly Trend, Category, Region, Employee, Top 10 tables with Excel formulas)
- Cleaned Data (standardized dataset with _row_id, _is_duplicate, _is_anomaly + conditional formatting)
- Original Data (verbatim preserved source records, formula-injection protected)
- Data Quality Audit (issues, transformations, validation checks)
"""

from __future__ import annotations

from datetime import datetime
from pathlib import Path
from typing import Any

import numpy as np
import pandas as pd
import xlsxwriter

from datapilot.core.security import sanitize_excel_value
from datapilot.domain.models import AnalysisResult, RankedItem
from datapilot.exporters.common import (
    AMBER,
    BG_LIGHT,
    BORDER,
    GREEN,
    NAVY,
    NAVY_MID,
    ORANGE,
    RED,
    TEXT_DARK,
    TEXT_MUTED,
    WHITE,
)


def _safe_cell_value(val: Any) -> Any:
    if val is None or (isinstance(val, float) and (np.isnan(val) or np.isinf(val))):
        return None
    if pd.isna(val):
        return None
    if isinstance(val, (pd.Timestamp, datetime)):
        return val.to_pydatetime().replace(tzinfo=None) if hasattr(val, "to_pydatetime") else val.replace(tzinfo=None)
    if isinstance(val, (np.integer,)):
        return int(val)
    if isinstance(val, (np.floating,)):
        return float(val)
    if isinstance(val, (np.bool_, bool)):
        return bool(val)
    return sanitize_excel_value(val)


def _write_dataframe_sheet(
    ws: xlsxwriter.worksheet.Worksheet,
    df: pd.DataFrame,
    header_fmt: Any,
    text_fmt: Any,
    num_fmt: Any,
    date_fmt: Any,
    bool_fmt: Any,
    highlight_dupe_fmt: Any | None = None,
    highlight_anom_fmt: Any | None = None,
    max_rows: int = 100_000,
) -> int:
    write_df = df.head(max_rows)
    cols = list(write_df.columns)
    for c_idx, col in enumerate(cols):
        ws.write(0, c_idx, sanitize_excel_value(str(col)), header_fmt)
        width = min(max(len(str(col)) + 4, 14), 34)
        ws.set_column(c_idx, c_idx, width)

    for r_idx, row in enumerate(write_df.itertuples(index=False, name=None), start=1):
        for c_idx, raw_val in enumerate(row):
            val = _safe_cell_value(raw_val)
            if val is None:
                ws.write_blank(r_idx, c_idx, None, text_fmt)
            elif isinstance(val, datetime):
                ws.write_datetime(r_idx, c_idx, val, date_fmt)
            elif isinstance(val, bool):
                ws.write_boolean(r_idx, c_idx, val, bool_fmt)
            elif isinstance(val, (int, float)):
                ws.write_number(r_idx, c_idx, val, num_fmt)
            else:
                ws.write_string(r_idx, c_idx, str(val), text_fmt)

    last_row = max(len(write_df), 1)
    if cols:
        ws.autofilter(0, 0, last_row, len(cols) - 1)
    ws.freeze_panes(1, 0)

    # Conditional formatting for flagged duplicates / anomalies
    if highlight_dupe_fmt and "_is_duplicate" in cols:
        d_col = cols.index("_is_duplicate")
        ws.conditional_format(
            1, d_col, last_row, d_col,
            {"type": "cell", "criteria": "==", "value": "TRUE", "format": highlight_dupe_fmt},
        )
    if highlight_anom_fmt and "_is_anomaly" in cols:
        a_col = cols.index("_is_anomaly")
        ws.conditional_format(
            1, a_col, last_row, a_col,
            {"type": "cell", "criteria": "==", "value": "TRUE", "format": highlight_anom_fmt},
        )
    return last_row


def _excel_col(idx: int) -> str:
    idx += 1
    out = ""
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        out = chr(65 + rem) + out
    return out


def export_excel_workbook(
    result: AnalysisResult,
    raw_df: pd.DataFrame,
    cleaned_df: pd.DataFrame,
    all_raw_sheets: dict[str, pd.DataFrame],
    output_path: str | Path,
) -> Path:
    path = Path(output_path)
    path.parent.mkdir(parents=True, exist_ok=True)

    wb = xlsxwriter.Workbook(str(path), {"nan_inf_to_errors": True})

    # Formats
    title_fmt = wb.add_format({"bold": True, "font_size": 20, "font_color": WHITE, "bg_color": NAVY, "valign": "vcenter", "indent": 1})
    subtitle_fmt = wb.add_format({"font_size": 10, "font_color": "#DCE3EE", "bg_color": NAVY, "valign": "vcenter", "indent": 1})
    accent_bar_fmt = wb.add_format({"bg_color": ORANGE})
    section_fmt = wb.add_format({"bold": True, "font_size": 12, "font_color": NAVY, "bottom": 2, "bottom_color": ORANGE, "valign": "vcenter"})
    tbl_hdr_fmt = wb.add_format({"bold": True, "font_size": 10, "font_color": WHITE, "bg_color": NAVY_MID, "border": 1, "border_color": NAVY, "align": "center", "valign": "vcenter", "text_wrap": True})
    text_fmt = wb.add_format({"font_size": 10, "font_color": TEXT_DARK, "border": 1, "border_color": BORDER, "valign": "vcenter"})
    wrap_fmt = wb.add_format({"font_size": 10, "font_color": TEXT_DARK, "border": 1, "border_color": BORDER, "valign": "vcenter", "text_wrap": True})
    num_fmt = wb.add_format({"font_size": 10, "font_color": TEXT_DARK, "border": 1, "border_color": BORDER, "num_format": "#,##0.00"})
    curr_fmt = wb.add_format({"font_size": 10, "font_color": TEXT_DARK, "border": 1, "border_color": BORDER, "num_format": "$#,##0.00"})
    pct_fmt = wb.add_format({"font_size": 10, "font_color": TEXT_DARK, "border": 1, "border_color": BORDER, "num_format": "0.0%"})
    date_fmt = wb.add_format({"font_size": 10, "font_color": TEXT_DARK, "border": 1, "border_color": BORDER, "num_format": "yyyy-mm-dd"})
    bool_fmt = wb.add_format({"font_size": 10, "font_color": TEXT_DARK, "border": 1, "border_color": BORDER, "align": "center"})
    dupe_fmt = wb.add_format({"bg_color": "#FEF3C7", "font_color": "#92400E", "bold": True})
    anom_fmt = wb.add_format({"bg_color": "#FEE2E2", "font_color": "#991B1B", "bold": True})
    good_fmt = wb.add_format({"bg_color": "#DCFCE7", "font_color": "#166534", "bold": True})
    warn_fmt = wb.add_format({"bg_color": "#FEF3C7", "font_color": "#92400E", "bold": True})
    crit_fmt = wb.add_format({"bg_color": "#FEE2E2", "font_color": "#991B1B", "bold": True})
    card_lbl_fmt = wb.add_format({"bold": True, "font_size": 9, "font_color": TEXT_MUTED, "bg_color": WHITE, "top": 2, "top_color": ORANGE, "left": 1, "right": 1, "left_color": BORDER, "right_color": BORDER, "align": "center", "valign": "vcenter"})
    card_val_fmt = wb.add_format({"bold": True, "font_size": 16, "font_color": NAVY, "bg_color": WHITE, "left": 1, "right": 1, "left_color": BORDER, "right_color": BORDER, "align": "center", "valign": "vcenter"})
    card_sub_fmt = wb.add_format({"font_size": 8, "font_color": TEXT_MUTED, "bg_color": BG_LIGHT, "bottom": 1, "left": 1, "right": 1, "bottom_color": BORDER, "left_color": BORDER, "right_color": BORDER, "align": "center", "valign": "vcenter", "text_wrap": True})

    # Worksheets in executive order
    ws_dash = wb.add_worksheet("Dashboard")
    ws_kpi = wb.add_worksheet("KPI Summary")
    ws_pivot = wb.add_worksheet("Pivot-style Analysis")
    ws_clean = wb.add_worksheet("Cleaned Data")
    ws_orig = wb.add_worksheet("Original Data")
    ws_audit = wb.add_worksheet("Data Quality Audit")

    # Tab colors
    ws_dash.set_tab_color(ORANGE)
    ws_kpi.set_tab_color(NAVY)
    ws_pivot.set_tab_color(NAVY_MID)
    ws_clean.set_tab_color(GREEN)
    ws_orig.set_tab_color(TEXT_MUTED)
    ws_audit.set_tab_color(AMBER)

    # ── 1. Original Data (preserved verbatim) ─────────────────────────────────
    _write_dataframe_sheet(ws_orig, raw_df, tbl_hdr_fmt, text_fmt, num_fmt, date_fmt, bool_fmt)

    # Preserve additional secondary worksheets if present
    used_names = {"Dashboard", "KPI Summary", "Pivot-style Analysis", "Cleaned Data", "Original Data", "Data Quality Audit"}
    for s_name, s_df in all_raw_sheets.items():
        if s_name == result.primary_sheet:
            continue
        safe_tab = f"Src_{s_name}"[:31]
        if safe_tab in used_names:
            continue
        used_names.add(safe_tab)
        ws_extra = wb.add_worksheet(safe_tab)
        ws_extra.set_tab_color(TEXT_MUTED)
        _write_dataframe_sheet(ws_extra, s_df, tbl_hdr_fmt, text_fmt, num_fmt, date_fmt, bool_fmt)

    # ── 2. Cleaned Data (non-destructive + conditional formatting) ──────────────
    _write_dataframe_sheet(
        ws_clean,
        cleaned_df,
        tbl_hdr_fmt,
        text_fmt,
        num_fmt,
        date_fmt,
        bool_fmt,
        highlight_dupe_fmt=dupe_fmt,
        highlight_anom_fmt=anom_fmt,
    )

    # ── 3. Pivot-style Analysis (tracks table ranges for native Excel charts) ─
    ws_pivot.hide_gridlines(2)
    ws_pivot.set_column(0, 0, 26)
    ws_pivot.set_column(1, 5, 16)
    ws_pivot.merge_range(0, 0, 0, 5, "DATAPILOT AI  |  PIVOT-STYLE ANALYSIS", title_fmt)
    ws_pivot.set_row(0, 34)
    ws_pivot.merge_range(1, 0, 1, 5, f"Primary sheet: {result.primary_sheet}   •   Source: {result.source_filename}", subtitle_fmt)
    ws_pivot.set_row(1, 18)

    cursor = 3
    chart_ranges: dict[str, dict[str, Any]] = {}
    metric_label = result.column_mapping.revenue_col or "Record Count"
    has_curr = bool(result.column_mapping.revenue_col)
    val_style = curr_fmt if has_curr else num_fmt

    def write_ranked_section(key: str, heading: str, items: list[RankedItem], dim_label: str) -> None:
        nonlocal cursor
        if not items:
            return
        ws_pivot.merge_range(cursor, 0, cursor, 5, heading, section_fmt)
        ws_pivot.set_row(cursor, 22)
        cursor += 1
        headers = [dim_label, metric_label, "Share %", "Records", "Target", "Achievement %"]
        for c_i, h in enumerate(headers):
            ws_pivot.write(cursor, c_i, h, tbl_hdr_fmt)
        header_r = cursor
        cursor += 1
        data_start = cursor
        for it in items:
            ws_pivot.write_string(cursor, 0, str(sanitize_excel_value(it.name)), text_fmt)
            ws_pivot.write_number(cursor, 1, it.value, val_style)
            # Live Excel formula for Share %
            cursor += 1
        data_end = cursor - 1
        # Total row with SUM formula
        total_row = cursor
        ws_pivot.write_string(total_row, 0, "TOTAL", tbl_hdr_fmt)
        ws_pivot.write_formula(total_row, 1, f"=SUM(B{data_start+1}:B{data_end+1})", val_style)
        ws_pivot.write_formula(total_row, 2, f"=SUM(C{data_start+1}:C{data_end+1})", pct_fmt)
        ws_pivot.write_formula(total_row, 3, f"=SUM(D{data_start+1}:D{data_end+1})", num_fmt)
        has_tgt = any(it.target is not None for it in items)
        if has_tgt:
            ws_pivot.write_formula(total_row, 4, f"=SUM(E{data_start+1}:E{data_end+1})", val_style)
            ws_pivot.write_formula(total_row, 5, f"=IF(E{total_row+1}=0,0,B{total_row+1}/E{total_row+1})", pct_fmt)
        else:
            ws_pivot.write_blank(total_row, 4, None, text_fmt)
            ws_pivot.write_blank(total_row, 5, None, text_fmt)

        # Backfill row formulas referencing total row
        for idx_offset, it in enumerate(items):
            r = data_start + idx_offset
            ws_pivot.write_formula(r, 2, f"=IF($B${total_row+1}=0,0,B{r+1}/$B${total_row+1})", pct_fmt)
            ws_pivot.write_number(r, 3, it.records, num_fmt)
            if it.target is not None:
                ws_pivot.write_number(r, 4, it.target, val_style)
                ws_pivot.write_formula(r, 5, f"=IF(E{r+1}=0,0,B{r+1}/E{r+1})", pct_fmt)
            else:
                ws_pivot.write_blank(r, 4, None, text_fmt)
                ws_pivot.write_blank(r, 5, None, text_fmt)

        # Conditional formatting for Achievement % and data bars for value
        ws_pivot.conditional_format(
            data_start, 1, data_end, 1,
            {"type": "data_bar", "bar_color": "#BFD7ED"},
        )
        if has_tgt:
            ws_pivot.conditional_format(data_start, 5, data_end, 5, {"type": "cell", "criteria": ">=", "value": 1.0, "format": good_fmt})
            ws_pivot.conditional_format(data_start, 5, data_end, 5, {"type": "cell", "criteria": "between", "minimum": 0.85, "maximum": 0.9999, "format": warn_fmt})
            ws_pivot.conditional_format(data_start, 5, data_end, 5, {"type": "cell", "criteria": "<", "value": 0.85, "format": crit_fmt})

        chart_ranges[key] = {
            "header_row": header_r,
            "start_row": data_start,
            "end_row": min(data_end, data_start + 11),
            "has_target": has_tgt,
            "title": heading,
        }
        cursor = total_row + 3

    # Monthly Trend Table first
    if result.monthly_trends:
        ws_pivot.merge_range(cursor, 0, cursor, 5, "Monthly Trend Analysis", section_fmt)
        ws_pivot.set_row(cursor, 22)
        cursor += 1
        has_m_tgt = any("target" in m and m["target"] is not None for m in result.monthly_trends)
        m_headers = ["Month", metric_label, "MoM Growth %", "Records", "Target" if has_m_tgt else "Note", "Achievement %" if has_m_tgt else ""]
        for c_i, h in enumerate(m_headers):
            ws_pivot.write(cursor, c_i, h, tbl_hdr_fmt)
        m_header_r = cursor
        cursor += 1
        m_start = cursor
        for i, m in enumerate(result.monthly_trends):
            ws_pivot.write_string(cursor, 0, str(m["period"]), text_fmt)
            ws_pivot.write_number(cursor, 1, float(m["value"]), val_style)
            if i == 0:
                ws_pivot.write_string(cursor, 2, "—", text_fmt)
            else:
                ws_pivot.write_formula(cursor, 2, f"=IF(B{cursor}=0,0,(B{cursor+1}-B{cursor})/ABS(B{cursor}))", pct_fmt)
            ws_pivot.write_number(cursor, 3, int(m["records"]), num_fmt)
            if has_m_tgt and m.get("target") is not None:
                ws_pivot.write_number(cursor, 4, float(m["target"]), val_style)
                ws_pivot.write_formula(cursor, 5, f"=IF(E{cursor+1}=0,0,B{cursor+1}/E{cursor+1})", pct_fmt)
            else:
                ws_pivot.write_blank(cursor, 4, None, text_fmt)
                ws_pivot.write_blank(cursor, 5, None, text_fmt)
            cursor += 1
        m_end = cursor - 1
        ws_pivot.conditional_format(m_start, 2, m_end, 2, {"type": "cell", "criteria": ">=", "value": 0, "format": good_fmt})
        ws_pivot.conditional_format(m_start, 2, m_end, 2, {"type": "cell", "criteria": "<", "value": 0, "format": crit_fmt})
        chart_ranges["monthly"] = {
            "header_row": m_header_r,
            "start_row": m_start,
            "end_row": m_end,
            "has_target": has_m_tgt,
            "title": f"Monthly {metric_label} Trend",
        }
        cursor += 2

    write_ranked_section("category", "Category Performance", result.category_breakdown, result.column_mapping.category_col or "Category")
    write_ranked_section("region", "Regional Performance", result.region_breakdown, result.column_mapping.region_col or "Region")
    write_ranked_section("employee", "Employee / Team Performance", result.employee_breakdown, result.column_mapping.employee_col or result.column_mapping.team_col or "Contributor")
    write_ranked_section("top10", result.top_10_label, result.top_10_ranking, "Item")

    # ── 4. KPI Summary (with live Excel formulas!) ────────────────────────────
    ws_kpi.hide_gridlines(2)
    ws_kpi.set_column(0, 0, 26)
    ws_kpi.set_column(1, 1, 18)
    ws_kpi.set_column(2, 2, 18)
    ws_kpi.set_column(3, 3, 44)
    ws_kpi.set_column(4, 4, 24)
    ws_kpi.set_column(5, 5, 14)

    ws_kpi.merge_range(0, 0, 0, 5, "DATAPILOT AI  |  KPI SCORECARD & FORMULAS", title_fmt)
    ws_kpi.set_row(0, 34)
    ws_kpi.merge_range(1, 0, 1, 5, "Every KPI is strictly derived from the uploaded dataset with full formula transparency.", subtitle_fmt)
    ws_kpi.set_row(1, 18)

    kpi_headers = ["KPI Name", "Calculated Value", "Formatted", "Formula Definition", "Source Column(s)", "Status"]
    for c_i, h in enumerate(kpi_headers):
        ws_kpi.write(3, c_i, h, tbl_hdr_fmt)
    ws_kpi.set_row(3, 24)

    for idx, kpi in enumerate(result.kpis, start=4):
        ws_kpi.write_string(idx, 0, kpi.label, text_fmt)
        # Use live formula referencing Cleaned Data whenever safe & directly computable
        wrote_formula = False
        if kpi.id in {"total_records", "total_revenue", "avg_revenue", "total_profit", "gross_profit", "total_quantity"} and kpi.excel_formula.startswith("="):
            ws_kpi.write_formula(idx, 1, kpi.excel_formula, curr_fmt if kpi.unit == "currency" else num_fmt, value=float(kpi.value) if isinstance(kpi.value, (int, float)) else 0)
            wrote_formula = True
        elif kpi.id in {"target_achievement", "profit_margin", "gross_margin"} and kpi.excel_formula.startswith("="):
            ws_kpi.write_formula(idx, 1, kpi.excel_formula, pct_fmt, value=float(kpi.value) / 100.0 if isinstance(kpi.value, (int, float)) else 0)
            wrote_formula = True

        if not wrote_formula:
            if isinstance(kpi.value, (int, float)):
                ws_kpi.write_number(idx, 1, float(kpi.value) / (100.0 if kpi.unit == "%" else 1.0), pct_fmt if kpi.unit == "%" else num_fmt)
            else:
                ws_kpi.write_string(idx, 1, str(sanitize_excel_value(kpi.value)), text_fmt)

        ws_kpi.write_string(idx, 2, str(sanitize_excel_value(kpi.formatted_value)), text_fmt)
        ws_kpi.write_string(idx, 3, str(sanitize_excel_value(kpi.formula)), wrap_fmt)
        ws_kpi.write_string(idx, 4, ", ".join(kpi.source_columns), wrap_fmt)
        st_fmt = good_fmt if kpi.status == "good" else (warn_fmt if kpi.status == "warning" else (crit_fmt if kpi.status == "critical" else text_fmt))
        ws_kpi.write_string(idx, 5, kpi.status.upper(), st_fmt)
        ws_kpi.set_row(idx, 26)

    # ── 5. Executive Dashboard (KPI cards + Native Excel Charts!) ─────────────
    ws_dash.hide_gridlines(2)
    ws_dash.set_zoom(90)
    for col_i in range(16):
        ws_dash.set_column(col_i, col_i, 12)

    ws_dash.merge_range(0, 0, 0, 15, "DATAPILOT AI  —  EXECUTIVE BI DASHBOARD", title_fmt)
    ws_dash.set_row(0, 38)
    ws_dash.merge_range(1, 0, 1, 15, f"Source: {result.source_filename}   |   Sheet: {result.primary_sheet}   |   Generated: {result.generated_at.strftime('%Y-%m-%d %H:%M UTC')}   |   Engine: {result.llm_provider_used}", subtitle_fmt)
    ws_dash.set_row(1, 20)
    for col_i in range(16):
        ws_dash.write_blank(2, col_i, None, accent_bar_fmt)
    ws_dash.set_row(2, 4)

    # Executive Summary Banner
    ws_dash.merge_range(4, 0, 4, 15, "EXECUTIVE SUMMARY", section_fmt)
    ws_dash.merge_range(5, 0, 6, 15, sanitize_excel_value(result.executive_summary), wrap_fmt)
    ws_dash.set_row(5, 22)
    ws_dash.set_row(6, 22)

    # KPI Cards (up to 4 per row × 2 rows = 8 cards)
    top_kpis = result.kpis[:8]
    card_start_row = 8
    ws_dash.merge_range(card_start_row - 1, 0, card_start_row - 1, 15, "KEY PERFORMANCE INDICATORS (LIVE FORMULA-LINKED)", section_fmt)
    for idx, kpi in enumerate(top_kpis):
        row_block = card_start_row + (idx // 4) * 4
        col_start = (idx % 4) * 4
        ws_dash.merge_range(row_block, col_start, row_block, col_start + 3, kpi.label.upper(), card_lbl_fmt)
        # Link directly to KPI Summary formatted cell (value displays immediately once Excel opens/recalculates)
        kpi_sheet_row = idx + 5
        ws_dash.merge_range(row_block + 1, col_start, row_block + 1, col_start + 3, "", card_val_fmt)
        ws_dash.write_formula(row_block + 1, col_start, f"='KPI Summary'!C{kpi_sheet_row}", card_val_fmt, value=kpi.formatted_value)
        ws_dash.merge_range(row_block + 2, col_start, row_block + 2, col_start + 3, kpi.formula[:60], card_sub_fmt)
        ws_dash.set_row(row_block, 18)
        ws_dash.set_row(row_block + 1, 30)
        ws_dash.set_row(row_block + 2, 18)

    # Place native Excel charts referencing Pivot-style Analysis
    chart_anchor_row = card_start_row + (2 if len(top_kpis) > 4 else 1) * 4 + 1
    ws_dash.merge_range(chart_anchor_row - 1, 0, chart_anchor_row - 1, 15, "INTERACTIVE NATIVE EXCEL CHARTS", section_fmt)

    def _add_chart(spec_key: str, chart_type: str, row_pos: int, col_pos: int, w: int = 580, h: int = 310) -> bool:
        rng = chart_ranges.get(spec_key)
        if not rng or rng["end_row"] < rng["start_row"]:
            return False
        ch = wb.add_chart({"type": chart_type})
        s_row = rng["start_row"]
        e_row = rng["end_row"]
        h_row = rng["header_row"]
        ch.add_series(
            {
                "name": ["Pivot-style Analysis", h_row, 1],
                "categories": ["Pivot-style Analysis", s_row, 0, e_row, 0],
                "values": ["Pivot-style Analysis", s_row, 1, e_row, 1],
                "fill": {"color": NAVY},
                "line": {"color": NAVY, "width": 2.5},
                "marker": {"type": "circle", "size": 5, "fill": {"color": ORANGE}, "border": {"color": WHITE}},
            }
        )
        if rng["has_target"]:
            ch.add_series(
                {
                    "name": ["Pivot-style Analysis", h_row, 4],
                    "categories": ["Pivot-style Analysis", s_row, 0, e_row, 0],
                    "values": ["Pivot-style Analysis", s_row, 4, e_row, 4],
                    "fill": {"color": ORANGE},
                    "line": {"color": ORANGE, "width": 2.0, "dash_type": "dash"},
                }
            )
        ch.set_title({"name": rng["title"], "name_font": {"size": 12, "bold": True, "color": NAVY}})
        ch.set_legend({"position": "bottom"})
        ch.set_size({"width": w, "height": h})
        ch.set_plotarea({"border": {"none": True}})
        ch.set_chartarea({"border": {"color": BORDER, "width": 1}})
        ws_dash.insert_chart(row_pos, col_pos, ch)
        return True

    chart_slots = [
        ("monthly", "line"),
        ("region", "column"),
        ("category", "column"),
        ("employee", "bar"),
    ]
    placed = 0
    for key, ctype in chart_slots:
        if key not in chart_ranges:
            continue
        r_pos = chart_anchor_row + (placed // 2) * 16
        c_pos = (placed % 2) * 8
        if _add_chart(key, ctype, r_pos, c_pos):
            placed += 1

    if placed == 0 and "top10" in chart_ranges:
        _add_chart("top10", "bar", chart_anchor_row, 0, w=760, h=340)

    # ── 6. Data Quality Audit & Validation ────────────────────────────────────
    ws_audit.hide_gridlines(2)
    ws_audit.set_column(0, 0, 14)
    ws_audit.set_column(1, 1, 20)
    ws_audit.set_column(2, 2, 18)
    ws_audit.set_column(3, 3, 14)
    ws_audit.set_column(4, 4, 48)
    ws_audit.set_column(5, 5, 42)

    ws_audit.merge_range(0, 0, 0, 5, "DATAPILOT AI  |  DATA QUALITY & CLEANING AUDIT", title_fmt)
    ws_audit.set_row(0, 34)

    audit_stats = [
        ("Original Rows", result.cleaning.original_rows),
        ("Cleaned Rows", result.cleaning.cleaned_rows),
        ("Records Discarded", result.cleaning.records_discarded),
        ("Duplicates Flagged", result.cleaning.duplicate_rows_flagged),
        ("Missing Cells (Source)", result.cleaning.missing_cells_before),
        ("Anomaly Rows Flagged", result.cleaning.anomaly_rows_flagged),
        ("Source SHA-256", result.source_sha256[:24] + "..."),
    ]
    ws_audit.write(2, 0, "Metric", tbl_hdr_fmt)
    ws_audit.write(2, 1, "Value", tbl_hdr_fmt)
    for i, (k, v) in enumerate(audit_stats, start=3):
        ws_audit.write_string(i, 0, k, text_fmt)
        if isinstance(v, int):
            ws_audit.write_number(i, 1, v, num_fmt)
        else:
            ws_audit.write_string(i, 1, str(v), text_fmt)

    r_cur = 12
    ws_audit.merge_range(r_cur, 0, r_cur, 5, "DETECTED DATA QUALITY ISSUES & ACTIONS TAKEN", section_fmt)
    r_cur += 1
    for c_i, h in enumerate(["Severity", "Category", "Column", "Affected Rows", "Description", "Action Taken"]):
        ws_audit.write(r_cur, c_i, h, tbl_hdr_fmt)
    r_cur += 1
    for iss in result.cleaning.issues:
        s_fmt = crit_fmt if iss.severity == "critical" else (warn_fmt if iss.severity == "warning" else text_fmt)
        ws_audit.write_string(r_cur, 0, iss.severity.upper(), s_fmt)
        ws_audit.write_string(r_cur, 1, iss.category, text_fmt)
        ws_audit.write_string(r_cur, 2, iss.column or "All", text_fmt)
        ws_audit.write_number(r_cur, 3, iss.affected_rows, num_fmt)
        ws_audit.write_string(r_cur, 4, str(sanitize_excel_value(iss.description)), wrap_fmt)
        ws_audit.write_string(r_cur, 5, str(sanitize_excel_value(iss.action_taken)), wrap_fmt)
        ws_audit.set_row(r_cur, 26)
        r_cur += 1

    wb.close()
    return path
