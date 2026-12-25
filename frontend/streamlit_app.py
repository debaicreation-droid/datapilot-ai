"""DataPilot AI — Enterprise Streamlit Frontend (Integrated with FastAPI Backend).

Communicates exclusively over HTTP with the FastAPI backend configured via API_BASE_URL
(default: http://127.0.0.1:8000). Supports Docker Compose and standalone local runs.
"""

from __future__ import annotations

import os
import sys
from pathlib import Path

import pandas as pd
import streamlit as st

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from datapilot.agents.bi_agent import compute_business_intelligence
from datapilot.agents.viz_agent import build_chart_specs
from datapilot.domain.models import AnalysisResult, ClarificationQuestion
from datapilot.exporters.html_exporter import build_plotly_figure
from frontend.api_client import DataPilotAPIClient, DataPilotAPIError

st.set_page_config(
    page_title="DataPilot AI — Autonomous Excel BI",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ── Enterprise Navy / White / Orange Styling ──────────────────────────────────
st.markdown(
    """
    <style>
      .stApp { background-color: #F4F6FA; }
      section[data-testid="stSidebar"] {
        background-color: #0B1F3A;
        color: #FFFFFF;
      }
      section[data-testid="stSidebar"] * { color: #E2E8F0; }
      section[data-testid="stSidebar"] h1,
      section[data-testid="stSidebar"] h2,
      section[data-testid="stSidebar"] h3 { color: #FFFFFF !important; }
      .dp-hero {
        background: linear-gradient(120deg, #0B1F3A 0%, #16325C 100%);
        padding: 26px 32px;
        border-radius: 14px;
        border-bottom: 5px solid #F26419;
        color: #FFFFFF;
        margin-bottom: 20px;
      }
      .dp-brand {
        color: #F26419;
        font-size: 12px;
        font-weight: 800;
        letter-spacing: 0.14em;
        text-transform: uppercase;
        margin-bottom: 6px;
      }
      .dp-hero h1 { color: #FFFFFF; margin: 0 0 6px 0; font-size: 30px; font-weight: 800; }
      .dp-hero p { color: #CBD5E1; margin: 0; font-size: 14.5px; }
      .dp-kpi-card {
        background: #FFFFFF;
        border: 1px solid #DCE3EE;
        border-top: 4px solid #0B1F3A;
        border-radius: 10px;
        padding: 14px 16px;
        box-shadow: 0 2px 8px rgba(11,31,58,0.05);
        height: 100%;
      }
      .dp-kpi-card.good { border-top-color: #16A34A; }
      .dp-kpi-card.warning { border-top-color: #F26419; }
      .dp-kpi-card.critical { border-top-color: #DC2626; }
      .dp-kpi-lbl { font-size: 11px; font-weight: 700; color: #5A6B82; text-transform: uppercase; letter-spacing: 0.04em; }
      .dp-kpi-val { font-size: 24px; font-weight: 800; color: #0B1F3A; margin: 6px 0; }
      .dp-kpi-formula { font-size: 10.5px; color: #5A6B82; background: #F4F6FA; padding: 3px 7px; border-radius: 4px; font-family: monospace; }
      .dp-kpi-detail { font-size: 11px; color: #16325C; margin-top: 6px; font-weight: 600; }
      .dp-summary-banner {
        background: #FFFFFF;
        border-left: 5px solid #F26419;
        border-radius: 10px;
        padding: 16px 20px;
        margin-bottom: 18px;
        box-shadow: 0 2px 8px rgba(11,31,58,0.05);
      }
      div.stButton > button[kind="primary"] {
        background-color: #F26419 !important;
        border-color: #F26419 !important;
        color: #FFFFFF !important;
        font-weight: 800 !important;
        letter-spacing: 0.04em;
        padding: 0.65rem 1.4rem !important;
        border-radius: 8px !important;
      }
      div.stButton > button[kind="primary"]:hover {
        background-color: #D9530F !important;
        border-color: #D9530F !important;
      }
      div[data-testid="stFileUploader"] {
        background: #FFFFFF;
        border: 2px dashed #16325C;
        border-radius: 12px;
        padding: 14px;
      }
    </style>
    """,
    unsafe_allow_html=True,
)


def _get_api_client() -> DataPilotAPIClient:
    base_url = os.getenv("API_BASE_URL", "http://127.0.0.1:8000")
    return DataPilotAPIClient(base_url=base_url)


@st.cache_data(show_spinner=False, ttl=300)
def _fetch_export_cached(base_url: str, run_id: str, fmt: str) -> tuple[bytes, str]:
    client = DataPilotAPIClient(base_url=base_url)
    return client.download_export(run_id, fmt)


def _render_kpi_grid(kpis) -> None:
    cols_per_row = 4
    for i in range(0, len(kpis), cols_per_row):
        row_items = kpis[i : i + cols_per_row]
        cols = st.columns(cols_per_row)
        for col, k in zip(cols, row_items):
            detail_html = f'<div class="dp-kpi-detail">{k.detail}</div>' if k.detail else ""
            col.markdown(
                f"""
                <div class="dp-kpi-card {k.status}">
                  <div class="dp-kpi-lbl">{k.label}</div>
                  <div class="dp-kpi-val">{k.formatted_value}</div>
                  <div class="dp-kpi-formula">ƒ {k.formula}</div>
                  {detail_html}
                </div>
                """,
                unsafe_allow_html=True,
            )


def _render_download_bar(client: DataPilotAPIClient, result: AnalysisResult) -> None:
    st.markdown("### Export Executive BI Package")
    c1, c2, c3, c4 = st.columns(4)
    specs = [
        (c1, "Download PowerPoint (.pptx)", "pptx", "application/vnd.openxmlformats-officedocument.presentationml.presentation"),
        (c2, "Download Excel (.xlsx)", "xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
        (c3, "Download PDF Report (.pdf)", "pdf", "application/pdf"),
        (c4, "Download HTML Dashboard", "html", "text/html"),
    ]
    for col, label, fmt, mime in specs:
        try:
            data, filename = _fetch_export_cached(client.base_url, result.run_id, fmt)
            col.download_button(
                label=label,
                data=data,
                file_name=filename,
                mime=mime,
                use_container_width=True,
                key=f"dl_{result.run_id}_{fmt}",
            )
        except DataPilotAPIError:
            col.button(label, disabled=True, use_container_width=True, key=f"dl_disabled_{result.run_id}_{fmt}")


def _render_dashboard(client: DataPilotAPIClient, result: AnalysisResult, cleaned_df: pd.DataFrame | None) -> None:
    st.markdown(
        f"""
        <div class="dp-summary-banner">
          <div style="font-size:11px;font-weight:800;color:#F26419;text-transform:uppercase;margin-bottom:5px;">
            Executive Summary &nbsp;•&nbsp; {result.source_filename} ({result.primary_sheet})
          </div>
          <div style="font-size:14.5px;color:#102033;line-height:1.55;">{result.executive_summary}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    _render_download_bar(client, result)
    st.divider()

    tab_dash, tab_insights, tab_quality, tab_validation = st.tabs(
        ["📊 Executive Dashboard", "💡 Insights & Action Plan", "🧹 Data Quality Audit", "✅ Agent Validation & Trace"]
    )

    with tab_dash:
        active_kpis = result.kpis
        active_charts = result.charts
        active_top10 = result.top_10_ranking

        if cleaned_df is not None and not cleaned_df.empty:
            filter_dims = [
                c
                for c in (
                    result.column_mapping.region_col,
                    result.column_mapping.category_col,
                    result.column_mapping.employee_col or result.column_mapping.team_col,
                )
                if c and c in cleaned_df.columns
            ]
            if filter_dims:
                with st.expander("Dynamic Filters", expanded=True):
                    f_cols = st.columns(len(filter_dims))
                    filtered_df = cleaned_df
                    filter_changed = False
                    for fc, dim in zip(f_cols, filter_dims):
                        options = sorted(cleaned_df[dim].fillna("Unspecified").astype(str).unique().tolist())
                        selected = fc.multiselect(dim, options, placeholder=f"All {dim}", key=f"flt_{result.run_id}_{dim}")
                        if selected:
                            filter_changed = True
                            filtered_df = filtered_df[filtered_df[dim].fillna("Unspecified").astype(str).isin(selected)]

                    if filter_changed:
                        st.caption(f"Filtered view: **{len(filtered_df):,}** of {len(cleaned_df):,} rows loaded from API.")
                        bi_live = compute_business_intelligence(
                            df=filtered_df,
                            mapping=result.column_mapping,
                            cleaning=result.cleaning,
                            llm_client=None,
                        )
                        active_kpis = bi_live["kpis"]
                        active_charts = build_chart_specs(
                            mapping=result.column_mapping,
                            monthly_trends=bi_live["monthly_trends"],
                            category_breakdown=bi_live["category_breakdown"],
                            region_breakdown=bi_live["region_breakdown"],
                            employee_breakdown=bi_live["employee_breakdown"],
                            top_10_ranking=bi_live["top_10_ranking"],
                            top_10_label=bi_live["top_10_label"],
                            primary_sheet=result.primary_sheet,
                        )
                        active_top10 = bi_live["top_10_ranking"]

        st.markdown("#### Key Performance Indicators (with Exact Formulas)")
        _render_kpi_grid(active_kpis)

        st.markdown("#### Auto-Selected Interactive Charts")
        for i in range(0, len(active_charts), 2):
            c_pair = active_charts[i : i + 2]
            cols = st.columns(len(c_pair))
            for col, spec in zip(cols, c_pair):
                col.plotly_chart(build_plotly_figure(spec), use_container_width=True)

        if active_top10:
            st.markdown(f"#### {result.top_10_label}")
            st.dataframe(pd.DataFrame([t.model_dump() for t in active_top10]), use_container_width=True, hide_index=True)

    with tab_insights:
        c_opp, c_gap = st.columns(2)
        with c_opp:
            st.markdown("#### Growth Opportunities")
            for op in result.opportunities:
                st.success(op)
        with c_gap:
            st.markdown("#### Performance Gaps & Risks")
            for g in result.performance_gaps:
                st.warning(g)

        st.markdown("#### Verified Business Insights")
        for ins in result.insights:
            with st.container(border=True):
                st.markdown(f"**{ins.title}** &nbsp; `{ins.impact.upper()} IMPACT`")
                st.caption(f"Evidence: {ins.evidence}")
                st.write(ins.narrative)

        st.markdown("#### Strategic Recommendations")
        for rec in result.recommendations:
            st.markdown(f"- {rec}")

        if result.action_plan:
            st.markdown("#### 90-Day Action Plan")
            st.dataframe(pd.DataFrame([a.model_dump() for a in result.action_plan]), use_container_width=True, hide_index=True)

    with tab_quality:
        q1, q2, q3, q4 = st.columns(4)
        q1.metric("Original Rows", f"{result.cleaning.original_rows:,}")
        q2.metric("Preserved Rows", f"{result.cleaning.cleaned_rows:,}", delta=f"{result.cleaning.records_discarded} discarded")
        q3.metric("Duplicates Flagged", f"{result.cleaning.duplicate_rows_flagged:,}")
        q4.metric("Anomaly Rows Flagged", f"{result.cleaning.anomaly_rows_flagged:,}")

        if result.cleaning.transformations:
            st.markdown("#### Cleaning Transformations Applied")
            for t in result.cleaning.transformations:
                st.markdown(f"- {t}")

        if result.cleaning.issues:
            st.markdown("#### Detected Data Quality Issues")
            st.dataframe(pd.DataFrame([iss.model_dump() for iss in result.cleaning.issues]), use_container_width=True, hide_index=True)

        if cleaned_df is not None:
            st.markdown("#### Cleaned Dataset Preview (First 200 Rows)")
            st.dataframe(cleaned_df.head(200), use_container_width=True, hide_index=True)

    with tab_validation:
        if result.validation:
            if result.validation.overall_passed:
                st.success("✅ All automated calculation, preservation, and export integrity checks PASSED.")
            else:
                st.warning("⚠️ One or more validation checks require attention.")
            st.dataframe(
                pd.DataFrame([c.model_dump() for c in result.validation.checks]),
                use_container_width=True,
                hide_index=True,
            )
        st.markdown("#### Multi-Agent Execution Trace")
        st.dataframe(pd.DataFrame(result.agent_trace), use_container_width=True, hide_index=True)
        st.caption(f"Source SHA-256: `{result.source_sha256}`  •  Engine: `{result.llm_provider_used}`")


def _load_run_into_state(client: DataPilotAPIClient, run_id: str) -> None:
    payload = client.get_run(run_id)
    result = AnalysisResult.model_validate(payload)
    st.session_state["active_result"] = result
    try:
        cleaned_payload = client.get_cleaned_rows(run_id, limit=5000)
        st.session_state["active_cleaned_df"] = pd.DataFrame(cleaned_payload["rows"])
    except DataPilotAPIError:
        st.session_state["active_cleaned_df"] = None


def main() -> None:
    client = _get_api_client()

    # Check FastAPI backend health
    backend_online = False
    llm_provider = "none"
    backend_err = ""
    try:
        health = client.health()
        backend_online = health.get("status") == "ok"
        llm_provider = str(health.get("llm_provider", "none"))
    except DataPilotAPIError as exc:
        backend_err = str(exc)

    # ── Sidebar ───────────────────────────────────────────────────────────────
    with st.sidebar:
        st.markdown("## 📊 DataPilot AI")
        st.caption("Autonomous Excel Business Intelligence Agent")
        st.markdown("---")
        if backend_online:
            st.success(f"API Connected\n`{client.base_url}`")
            if llm_provider == "none":
                st.info("LLM: **Deterministic Mode**\n\nSet `GEMINI_API_KEY` or `OPENAI_API_KEY` on the backend to enable AI narrative polish.")
            else:
                st.success(f"LLM Active: **{llm_provider.upper()}**")
        else:
            st.error(f"FastAPI Backend Offline\n\n`{client.base_url}`")

        st.markdown("### Recent Analysis Runs")
        if backend_online:
            try:
                recent_runs = client.list_runs(limit=12)
            except DataPilotAPIError:
                recent_runs = []
            if not recent_runs:
                st.caption("No saved runs yet.")
            for r in recent_runs:
                rid = r["run_id"]
                if r.get("status") == "completed":
                    r_col, d_col = st.columns([4, 1])
                    if r_col.button(f"📄 {r['source_filename'][:20]} ({rid[:6]})", key=f"hist_{rid}", use_container_width=True):
                        try:
                            _load_run_into_state(client, rid)
                        except DataPilotAPIError as exc:
                            st.error(str(exc))
                    if d_col.button("🗑", key=f"del_{rid}", help="Delete run"):
                        try:
                            client.delete_run(rid)
                            active = st.session_state.get("active_result")
                            if active and active.run_id == rid:
                                st.session_state.pop("active_result", None)
                                st.session_state.pop("active_cleaned_df", None)
                            st.rerun()
                        except DataPilotAPIError as exc:
                            st.error(str(exc))
        else:
            st.caption("Connect to backend to view history.")

        st.markdown("---")
        st.caption("Security: Original uploads preserved immutably • Formula-injection safe • Zero API key exposure")

    # ── Hero Banner ───────────────────────────────────────────────────────────
    st.markdown(
        """
        <div class="dp-hero">
          <div class="dp-brand">DataPilot AI • Enterprise Business Intelligence</div>
          <h1>Autonomous Excel Intelligence &amp; Executive Reporting</h1>
          <p>Upload any raw Excel (.xlsx, .xls) or CSV workbook. Six specialist AI agents on FastAPI automatically profile, clean non-destructively, compute formula-verified KPIs, and deliver editable PPTX, XLSX, PDF, and interactive HTML dashboards.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    if not backend_online:
        st.error(
            f"**FastAPI backend is unreachable at `{client.base_url}`.** ({backend_err})\n\n"
            "Start the backend with:\n"
            "```bash\n"
            "uvicorn datapilot.api.main:app --reload --port 8000\n"
            "```\n"
            "or run both services together with:\n"
            "```bash\n"
            "docker compose up --build\n"
            "```"
        )
        return

    # ── Upload Area & One-Click GENERATE REPORT ───────────────────────────────
    u_col, act_col = st.columns([3, 1.3], vertical_alignment="bottom")
    with u_col:
        uploaded = st.file_uploader(
            "Upload Raw Excel (.xlsx, .xls) or CSV Data",
            type=["xlsx", "xls", "csv"],
            help="Uploaded to the FastAPI backend via magic-byte validation. Your original file is preserved untouched.",
        )

    overrides: dict[str, str] = {}
    preview_ready = False
    if uploaded is not None:
        file_bytes = uploaded.getvalue()
        cache_key = f"{uploaded.name}:{len(file_bytes)}"
        if st.session_state.get("preview_key") != cache_key:
            try:
                with st.spinner("Uploading & profiling workbook via FastAPI..."):
                    up_resp = client.upload(uploaded.name, file_bytes)
                st.session_state.update(
                    {
                        "preview_key": cache_key,
                        "preview_run_id": up_resp["run_id"],
                        "preview_filename": up_resp["filename"],
                        "preview_primary": up_resp["primary_sheet"],
                        "preview_sheets": up_resp.get("sheets", []),
                        "preview_clarifications": [
                            ClarificationQuestion.model_validate(q) for q in up_resp.get("clarifications", [])
                        ],
                    }
                )
            except DataPilotAPIError as exc:
                st.error(f"Upload rejected by backend: {exc}")
                st.session_state.pop("preview_key", None)

        if st.session_state.get("preview_key") == cache_key:
            preview_ready = True
            clarifications: list[ClarificationQuestion] = st.session_state.get("preview_clarifications", [])
            if clarifications:
                with st.expander(f"Column Clarification Needed ({len(clarifications)} ambiguity item(s) — optional)", expanded=False):
                    st.caption("DataPilot AI asks for clarification rather than guessing ambiguous meanings. Confirm defaults or adjust below:")
                    for cq in clarifications:
                        opts = cq.options
                        default_idx = opts.index(cq.suggested_value) if cq.suggested_value in opts else 0
                        overrides[cq.field] = st.selectbox(cq.question, opts, index=default_idx, key=f"sel_{cq.id}")

    with act_col:
        generate_clicked = st.button(
            "🚀 GENERATE REPORT",
            type="primary",
            disabled=not preview_ready,
            use_container_width=True,
        )

    if generate_clicked and preview_ready:
        run_id = st.session_state["preview_run_id"]
        with st.status("Running 6-Agent DataPilot AI Pipeline on FastAPI...", expanded=True) as status:
            st.write("1. Excel Reader Agent — profiling worksheets & detecting schema...")
            st.write("2. Data Cleaning Agent — flagging duplicates & anomalies non-destructively...")
            st.write("3. Business Intelligence Agent — calculating formula-verified KPIs & insights...")
            st.write("4. Visualization Agent — selecting executive chart layouts...")
            st.write("5. Presentation & Report Agent — building PPTX, XLSX, PDF & HTML...")
            st.write("6. Validation Agent — reconciling KPIs & verifying exported files...")
            try:
                result_dict = client.analyze(run_id, overrides=overrides)
                result = AnalysisResult.model_validate(result_dict)
                st.session_state["active_result"] = result
                _fetch_export_cached.clear()
                try:
                    cleaned_payload = client.get_cleaned_rows(run_id, limit=5000)
                    st.session_state["active_cleaned_df"] = pd.DataFrame(cleaned_payload["rows"])
                except DataPilotAPIError:
                    st.session_state["active_cleaned_df"] = None
                status.update(label="BI Report Package Ready!", state="complete", expanded=False)
            except DataPilotAPIError as exc:
                status.update(label="Pipeline Failed", state="error", expanded=True)
                st.error(f"Could not generate report: {exc}")

    # ── Render Active Report Dashboard ────────────────────────────────────────
    active_result: AnalysisResult | None = st.session_state.get("active_result")
    if active_result is not None:
        st.markdown("---")
        _render_dashboard(client, active_result, st.session_state.get("active_cleaned_df"))
    elif not preview_ready:
        st.markdown("### How DataPilot AI Works")
        s1, s2, s3 = st.columns(3)
        s1.info("**1. Upload Any Spreadsheet**\n\nSupports multi-sheet `.xlsx`, legacy `.xls`, and large `.csv` files with magic-byte validation.")
        s2.info("**2. Autonomous 6-Agent Audit**\n\nNon-destructive cleaning, duplicate/anomaly flagging, formula-backed KPIs, and independent reconciliation.")
        s3.info("**3. Executive Deliverables**\n\nDownload editable PowerPoint (native charts), formula-driven Excel dashboard, PDF report & interactive HTML.")


if __name__ == "__main__":
    main()
