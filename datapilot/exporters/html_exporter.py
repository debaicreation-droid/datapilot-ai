"""Standalone Interactive HTML Dashboard Exporter (.html).

Embeds interactive Plotly charts styled in DataPilot AI's Navy Blue / White / Orange
enterprise theme, plus dynamic client-side dimension filters and KPI formula tooltips.
"""

from __future__ import annotations

import html
import json
from pathlib import Path
from typing import Any

import pandas as pd
import plotly.graph_objects as go

from datapilot.domain.models import AnalysisResult, ChartSpec
from datapilot.exporters.common import (
    BG_LIGHT,
    BORDER,
    CHART_PALETTE,
    NAVY,
    NAVY_MID,
    ORANGE,
    TEXT_DARK,
    TEXT_MUTED,
    WHITE,
)


def build_plotly_figure(spec: ChartSpec) -> go.Figure:
    fig = go.Figure()
    if spec.chart_type == "pie":
        first_series = next(iter(spec.series.values()), [])
        fig.add_trace(
            go.Pie(
                labels=spec.categories,
                values=first_series,
                hole=0.45,
                marker=dict(colors=CHART_PALETTE),
                textinfo="label+percent",
            )
        )
    elif spec.chart_type == "line":
        for i, (s_name, vals) in enumerate(spec.series.items()):
            color = CHART_PALETTE[i % len(CHART_PALETTE)]
            fig.add_trace(
                go.Scatter(
                    x=spec.categories,
                    y=vals,
                    name=s_name,
                    mode="lines+markers",
                    line=dict(color=color, width=3, dash="dash" if i == 1 else "solid"),
                    marker=dict(size=7, color=ORANGE if i == 0 else color),
                )
            )
    elif spec.chart_type == "horizontal_bar":
        for i, (s_name, vals) in enumerate(spec.series.items()):
            fig.add_trace(
                go.Bar(
                    y=list(reversed(spec.categories)),
                    x=list(reversed(vals)),
                    name=s_name,
                    orientation="h",
                    marker=dict(color=CHART_PALETTE[i % len(CHART_PALETTE)]),
                )
            )
    else:
        for i, (s_name, vals) in enumerate(spec.series.items()):
            fig.add_trace(
                go.Bar(
                    x=spec.categories,
                    y=vals,
                    name=s_name,
                    marker=dict(color=CHART_PALETTE[i % len(CHART_PALETTE)]),
                )
            )

    fig.update_layout(
        title=dict(text=spec.title, font=dict(size=15, color=NAVY, family="Inter, Segoe UI, sans-serif")),
        barmode="group" if spec.chart_type == "grouped_bar" else "relative",
        plot_bgcolor=WHITE,
        paper_bgcolor=WHITE,
        margin=dict(l=44, r=24, t=54, b=48),
        height=360,
        legend=dict(orientation="h", yanchor="bottom", y=-0.25, xanchor="center", x=0.5),
        font=dict(color=TEXT_DARK, family="Inter, Segoe UI, sans-serif"),
    )
    if spec.chart_type != "pie":
        fig.update_xaxes(showgrid=False, linecolor=BORDER)
        fig.update_yaxes(showgrid=True, gridcolor="#EDF2F7", zerolinecolor=BORDER)
    return fig


def export_html_dashboard(result: AnalysisResult, cleaned_df: pd.DataFrame, output_path: str | Path) -> Path:
    path = Path(output_path)
    path.parent.mkdir(parents=True, exist_ok=True)

    # Render Plotly figures to JSON dicts for clean client-side embedding
    chart_divs = []
    for idx, spec in enumerate(result.charts):
        fig = build_plotly_figure(spec)
        div_html = fig.to_html(full_html=False, include_plotlyjs="cdn" if idx == 0 else False)
        chart_divs.append(f'<div class="chart-card">{div_html}</div>')

    # Prepare compact sample data (max 2,500 rows) for interactive filter dropdowns in standalone HTML
    filter_cols: list[str] = []
    for cand in (result.column_mapping.region_col, result.column_mapping.category_col, result.column_mapping.employee_col):
        if cand and cand in cleaned_df.columns and cand not in filter_cols:
            filter_cols.append(cand)
    metric_col = result.column_mapping.revenue_col
    keep_cols = list(filter_cols)
    if metric_col and metric_col in cleaned_df.columns:
        keep_cols.append(metric_col)

    compact_records: list[dict[str, Any]] = []
    if keep_cols:
        sample_df = cleaned_df[keep_cols].head(2500).copy()
        for col in filter_cols:
            sample_df[col] = sample_df[col].fillna("Unspecified").astype(str)
        if metric_col and metric_col in sample_df.columns:
            sample_df[metric_col] = pd.to_numeric(sample_df[metric_col], errors="coerce").fillna(0.0).round(2)
        compact_records = sample_df.to_dict(orient="records")

    kpi_cards_html = "\n".join(
        f"""
        <div class="kpi-card status-{html.escape(k.status)}">
          <div class="kpi-label">{html.escape(k.label)}</div>
          <div class="kpi-value">{html.escape(k.formatted_value)}</div>
          <div class="kpi-formula" title="{html.escape(k.formula)}">ƒ {html.escape(k.formula)}</div>
          {f'<div class="kpi-detail">{html.escape(k.detail)}</div>' if k.detail else ''}
        </div>
        """
        for k in result.kpis
    )

    filter_selects_html = "\n".join(
        f'<label class="filter-item"><span>{html.escape(col)}</span><select id="flt_{i}" data-col="{html.escape(col)}" onchange="applyFilters()"><option value="__ALL__">All</option></select></label>'
        for i, col in enumerate(filter_cols)
    )

    insights_html = "\n".join(
        f'<li><strong>{html.escape(ins.title)}</strong> <span class="badge">{html.escape(ins.impact.upper())}</span><br><span class="muted">{html.escape(ins.evidence)} — {html.escape(ins.narrative)}</span></li>'
        for ins in result.insights
    )

    recs_html = "\n".join(f"<li>{html.escape(r)}</li>" for r in result.recommendations)

    html_doc = f"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>DataPilot AI — {html.escape(result.source_filename)}</title>
  <style>
    :root {{
      --navy: {NAVY};
      --navy-mid: {NAVY_MID};
      --orange: {ORANGE};
      --bg: {BG_LIGHT};
      --white: {WHITE};
      --border: {BORDER};
      --text: {TEXT_DARK};
      --muted: {TEXT_MUTED};
    }}
    * {{ box-sizing: border-box; }}
    body {{
      margin: 0; font-family: Inter, "Segoe UI", system-ui, sans-serif;
      background: var(--bg); color: var(--text);
    }}
    header {{
      background: linear-gradient(120deg, var(--navy) 0%, var(--navy-mid) 100%);
      color: var(--white); padding: 24px 36px; border-bottom: 4px solid var(--orange);
      display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 12px;
    }}
    header h1 {{ margin: 0; font-size: 24px; letter-spacing: -0.02em; }}
    header .sub {{ color: #CBD5E1; font-size: 13px; margin-top: 4px; }}
    .brand-tag {{ color: var(--orange); font-size: 11px; font-weight: 700; letter-spacing: 0.12em; text-transform: uppercase; }}
    main {{ max-width: 1400px; margin: 0 auto; padding: 24px 28px 48px; }}
    .summary-box {{
      background: var(--white); border-left: 5px solid var(--orange); border-radius: 10px;
      padding: 18px 22px; box-shadow: 0 2px 10px rgba(11,31,58,.06); margin-bottom: 22px;
    }}
    .filters-bar {{
      background: var(--white); border: 1px solid var(--border); border-radius: 10px;
      padding: 14px 18px; display: flex; flex-wrap: wrap; gap: 16px; align-items: flex-end; margin-bottom: 22px;
    }}
    .filter-item {{ display: flex; flex-direction: column; gap: 4px; font-size: 12px; font-weight: 600; color: var(--navy); }}
    .filter-item select {{
      padding: 7px 12px; border: 1px solid var(--border); border-radius: 6px; min-width: 170px; background: var(--white);
    }}
    .filter-summary {{ margin-left: auto; font-size: 13px; font-weight: 700; color: var(--navy); background: #EEF2F8; padding: 8px 14px; border-radius: 6px; }}
    .kpi-grid {{
      display: grid; grid-template-columns: repeat(auto-fill, minmax(240px, 1fr)); gap: 16px; margin-bottom: 26px;
    }}
    .kpi-card {{
      background: var(--white); border: 1px solid var(--border); border-top: 4px solid var(--navy);
      border-radius: 10px; padding: 16px 18px; box-shadow: 0 2px 8px rgba(11,31,58,.05);
    }}
    .kpi-card.status-good {{ border-top-color: #16A34A; }}
    .kpi-card.status-warning {{ border-top-color: var(--orange); }}
    .kpi-card.status-critical {{ border-top-color: #DC2626; }}
    .kpi-label {{ font-size: 11px; font-weight: 700; text-transform: uppercase; color: var(--muted); letter-spacing: 0.04em; }}
    .kpi-value {{ font-size: 26px; font-weight: 800; color: var(--navy); margin: 8px 0 6px; }}
    .kpi-formula {{ font-size: 11px; color: var(--muted); background: var(--bg); padding: 4px 8px; border-radius: 5px; font-family: ui-monospace, monospace; word-break: break-word; }}
    .kpi-detail {{ font-size: 11.5px; color: var(--navy-mid); margin-top: 6px; font-weight: 600; }}
    .charts-grid {{
      display: grid; grid-template-columns: repeat(auto-fit, minmax(520px, 1fr)); gap: 20px; margin-bottom: 26px;
    }}
    .chart-card {{
      background: var(--white); border: 1px solid var(--border); border-radius: 10px; padding: 10px;
      box-shadow: 0 2px 8px rgba(11,31,58,.05);
    }}
    .two-col {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(420px, 1fr)); gap: 20px; }}
    .panel {{ background: var(--white); border: 1px solid var(--border); border-radius: 10px; padding: 18px 22px; }}
    .panel h2 {{ margin: 0 0 12px; font-size: 16px; color: var(--navy); border-bottom: 2px solid var(--orange); padding-bottom: 6px; }}
    .panel ul {{ margin: 0; padding-left: 18px; line-height: 1.55; }}
    .panel li {{ margin-bottom: 8px; font-size: 13.5px; }}
    .badge {{ background: #FFF1E8; color: var(--orange); font-size: 10px; font-weight: 700; padding: 2px 6px; border-radius: 4px; margin-left: 6px; }}
    .muted {{ color: var(--muted); font-size: 12.5px; }}
    footer {{ text-align: center; color: var(--muted); font-size: 12px; padding: 20px; }}
  </style>
</head>
<body>
  <header>
    <div>
      <div class="brand-tag">DataPilot AI • Autonomous Business Intelligence</div>
      <h1>Executive Interactive Dashboard</h1>
      <div class="sub">Source: {html.escape(result.source_filename)} &nbsp;|&nbsp; Sheet: {html.escape(result.primary_sheet)} &nbsp;|&nbsp; {result.cleaning.cleaned_rows:,} preserved rows &nbsp;|&nbsp; Engine: {html.escape(result.llm_provider_used)}</div>
    </div>
    <div style="text-align:right; font-size:12px; color:#CBD5E1;">
      Generated {result.generated_at.strftime('%Y-%m-%d %H:%M UTC')}<br/>
      SHA-256: {html.escape(result.source_sha256[:16])}…
    </div>
  </header>
  <main>
    <div class="summary-box">
      <div style="font-size:11px; font-weight:700; color:var(--orange); text-transform:uppercase; margin-bottom:6px;">Executive Summary</div>
      <div>{html.escape(result.executive_summary)}</div>
    </div>

    {f'<div class="filters-bar">{filter_selects_html}<div class="filter-summary" id="filterSummary">Showing all records</div></div>' if filter_cols else ''}

    <div class="kpi-grid">{kpi_cards_html}</div>
    <div class="charts-grid">{"".join(chart_divs)}</div>

    <div class="two-col">
      <div class="panel"><h2>Verified Business Insights</h2><ul>{insights_html}</ul></div>
      <div class="panel"><h2>Strategic Recommendations</h2><ul>{recs_html}</ul></div>
    </div>
  </main>
  <footer>DataPilot AI — Zero records silently discarded • Every KPI formula documented • Standalone interactive export</footer>

  <script>
    const RAW_ROWS = {json.dumps(compact_records)};
    const FILTER_COLS = {json.dumps(filter_cols)};
    const METRIC_COL = {json.dumps(metric_col)};

    function initFilters() {{
      FILTER_COLS.forEach((col, i) => {{
        const sel = document.getElementById("flt_" + i);
        if (!sel) return;
        const vals = [...new Set(RAW_ROWS.map(r => r[col]))].sort();
        vals.forEach(v => {{
          const opt = document.createElement("option");
          opt.value = v; opt.textContent = v; sel.appendChild(opt);
        }});
      }});
      applyFilters();
    }}
    function applyFilters() {{
      const el = document.getElementById("filterSummary");
      if (!el) return;
      const active = FILTER_COLS.map((col, i) => [col, document.getElementById("flt_" + i)?.value || "__ALL__"]);
      const filtered = RAW_ROWS.filter(r => active.every(([col, val]) => val === "__ALL__" || r[col] === val));
      let msg = "Filtered sample: " + filtered.length.toLocaleString() + " row(s)";
      if (METRIC_COL) {{
        const total = filtered.reduce((acc, r) => acc + (Number(r[METRIC_COL]) || 0), 0);
        msg += "  •  " + METRIC_COL + ": " + total.toLocaleString(undefined, {{maximumFractionDigits: 2}});
      }}
      el.textContent = msg;
    }}
    if (FILTER_COLS.length > 0) initFilters();
  </script>
</body>
</html>
"""
    path.write_text(html_doc, encoding="utf-8")
    return path
