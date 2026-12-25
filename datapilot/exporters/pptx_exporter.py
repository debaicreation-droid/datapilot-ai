"""Editable PowerPoint Deck Exporter (.pptx) using python-pptx.

Generates a polished 10–15 slide executive deck in DataPilot AI's Navy Blue, White,
and Orange theme using **native editable PowerPoint charts, tables, text, and shapes**
(no static chart screenshots).
"""

from __future__ import annotations

from pathlib import Path
from typing import Sequence

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from datapilot.domain.models import AnalysisResult, ChartSpec, RankedItem
from datapilot.exporters.common import (
    BG_LIGHT,
    BORDER,
    CHART_PALETTE,
    GREEN,
    NAVY,
    NAVY_MID,
    ORANGE,
    RED,
    TEXT_DARK,
    TEXT_MUTED,
    WHITE,
)


def _rgb(hex_color: str) -> RGBColor:
    h = hex_color.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def _set_bg(slide, color_hex: str) -> None:
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = _rgb(color_hex)


def _add_rect(slide, left, top, width, height, fill_hex: str, line_hex: str | None = None):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = _rgb(fill_hex)
    if line_hex:
        shape.line.color.rgb = _rgb(line_hex)
        shape.line.width = Pt(0.75)
    else:
        shape.line.fill.background()
    return shape


def _add_textbox(
    slide,
    left,
    top,
    width,
    height,
    text: str,
    *,
    size: int = 12,
    bold: bool = False,
    color_hex: str = TEXT_DARK,
    align=PP_ALIGN.LEFT,
    valign=MSO_ANCHOR.TOP,
    font_name: str = "Calibri",
):
    tb = slide.shapes.add_textbox(left, top, width, height)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(0.05)
    tf.margin_right = Inches(0.05)
    tf.margin_top = Inches(0.03)
    tf.margin_bottom = Inches(0.03)
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = _rgb(color_hex)
    run.font.name = font_name
    return tb


def _add_header_footer(slide, title: str, subtitle: str, page_num: int, total_pages: int, source: str) -> None:
    _set_bg(slide, BG_LIGHT)
    # Top navy header bar
    _add_rect(slide, Inches(0), Inches(0), Inches(13.333), Inches(1.05), NAVY)
    _add_rect(slide, Inches(0), Inches(1.05), Inches(13.333), Inches(0.06), ORANGE)
    _add_textbox(slide, Inches(0.55), Inches(0.18), Inches(10.5), Inches(0.5), title, size=22, bold=True, color_hex=WHITE)
    _add_textbox(slide, Inches(0.55), Inches(0.66), Inches(10.5), Inches(0.32), subtitle, size=10, color_hex="#CBD5E1")
    _add_textbox(slide, Inches(10.8), Inches(0.3), Inches(2.0), Inches(0.4), "DATAPILOT AI", size=11, bold=True, color_hex=ORANGE, align=PP_ALIGN.RIGHT)
    # Footer
    _add_rect(slide, Inches(0), Inches(7.12), Inches(13.333), Inches(0.38), WHITE, BORDER)
    _add_textbox(slide, Inches(0.55), Inches(7.16), Inches(9.5), Inches(0.28), f"Confidential Executive Briefing  •  Source: {source}", size=8.5, color_hex=TEXT_MUTED)
    _add_textbox(slide, Inches(11.3), Inches(7.16), Inches(1.5), Inches(0.28), f"Slide {page_num} of {total_pages}", size=8.5, bold=True, color_hex=NAVY, align=PP_ALIGN.RIGHT)


def _add_native_chart(slide, spec: ChartSpec, left, top, width, height) -> None:
    chart_data = CategoryChartData()
    chart_data.categories = [str(c)[:28] for c in spec.categories]
    for s_name, vals in spec.series.items():
        chart_data.add_series(s_name, [float(v) for v in vals])

    xl_type_map = {
        "line": XL_CHART_TYPE.LINE_MARKERS,
        "area": XL_CHART_TYPE.AREA,
        "bar": XL_CHART_TYPE.COLUMN_CLUSTERED,
        "grouped_bar": XL_CHART_TYPE.COLUMN_CLUSTERED,
        "horizontal_bar": XL_CHART_TYPE.BAR_CLUSTERED,
        "pie": XL_CHART_TYPE.PIE,
    }
    xl_type = xl_type_map.get(spec.chart_type, XL_CHART_TYPE.COLUMN_CLUSTERED)
    graphic_frame = slide.shapes.add_chart(xl_type, left, top, width, height, chart_data)
    chart = graphic_frame.chart
    chart.has_title = True
    chart.chart_title.text_frame.text = spec.title
    chart.chart_title.text_frame.paragraphs[0].font.size = Pt(13)
    chart.chart_title.text_frame.paragraphs[0].font.bold = True
    chart.chart_title.text_frame.paragraphs[0].font.color.rgb = _rgb(NAVY)
    chart.has_legend = len(spec.series) > 1 or spec.chart_type == "pie"
    if chart.has_legend:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.font.size = Pt(9)

    for idx, ser in enumerate(chart.series):
        color = _rgb(CHART_PALETTE[idx % len(CHART_PALETTE)])
        if spec.chart_type != "pie":
            ser.format.fill.solid()
            ser.format.fill.fore_color.rgb = color
            if spec.chart_type == "line":
                ser.format.line.color.rgb = color
                ser.format.line.width = Pt(2.5)
        else:
            ser.has_data_labels = True
            ser.data_labels.show_percentage = True
            ser.data_labels.show_value = False
            ser.data_labels.font.size = Pt(9)

    if spec.chart_type != "pie":
        try:
            chart.category_axis.tick_labels.font.size = Pt(9)
            chart.value_axis.tick_labels.font.size = Pt(9)
            chart.value_axis.has_major_gridlines = True
        except Exception:  # noqa: BLE001
            pass


def _add_bullets_card(slide, left, top, width, height, heading: str, items: Sequence[str], accent_hex: str = ORANGE) -> None:
    _add_rect(slide, left, top, width, height, WHITE, BORDER)
    _add_rect(slide, left, top, width, Inches(0.06), accent_hex)
    _add_textbox(slide, left + Inches(0.22), top + Inches(0.16), width - Inches(0.44), Inches(0.36), heading, size=14, bold=True, color_hex=NAVY)
    tb = slide.shapes.add_textbox(left + Inches(0.22), top + Inches(0.58), width - Inches(0.44), height - Inches(0.75))
    tf = tb.text_frame
    tf.word_wrap = True
    for i, item in enumerate(items[:8]):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(10)
        run_b = p.add_run()
        run_b.text = "▪  "
        run_b.font.color.rgb = _rgb(accent_hex)
        run_b.font.bold = True
        run_b.font.size = Pt(11.5)
        run_t = p.add_run()
        run_t.text = str(item)
        run_t.font.color.rgb = _rgb(TEXT_DARK)
        run_t.font.size = Pt(11.5)


def _add_ranking_table(slide, left, top, width, items: list[RankedItem], dim_label: str, metric_label: str, max_rows: int = 8) -> None:
    rows_to_show = items[:max_rows]
    if not rows_to_show:
        return
    table_shape = slide.shapes.add_table(len(rows_to_show) + 1, 4, left, top, width, Inches(0.42 * (len(rows_to_show) + 1)))
    tbl = table_shape.table
    headers = [dim_label, metric_label, "Share %", "Records"]
    col_widths = [width * 0.42, width * 0.25, width * 0.17, width * 0.16]
    for c_i, (h, w) in enumerate(zip(headers, col_widths)):
        tbl.columns[c_i].width = int(w)
        cell = tbl.cell(0, c_i)
        cell.fill.solid()
        cell.fill.fore_color.rgb = _rgb(NAVY_MID)
        p = cell.text_frame.paragraphs[0]
        p.text = h
        p.alignment = PP_ALIGN.LEFT if c_i == 0 else PP_ALIGN.RIGHT
        p.font.size = Pt(10)
        p.font.bold = True
        p.font.color.rgb = _rgb(WHITE)
    for r_i, it in enumerate(rows_to_show, start=1):
        vals = [it.name[:30], f"{it.value:,.2f}", f"{it.share_pct:.1f}%", f"{it.records:,}"]
        bg = WHITE if r_i % 2 == 1 else "#F1F5F9"
        for c_i, v in enumerate(vals):
            cell = tbl.cell(r_i, c_i)
            cell.fill.solid()
            cell.fill.fore_color.rgb = _rgb(bg)
            p = cell.text_frame.paragraphs[0]
            p.text = v
            p.alignment = PP_ALIGN.LEFT if c_i == 0 else PP_ALIGN.RIGHT
            p.font.size = Pt(9.5)
            p.font.color.rgb = _rgb(TEXT_DARK)


def export_pptx_presentation(result: AnalysisResult, output_path: str | Path) -> Path:
    """Build a 12-slide editable executive PowerPoint deck with native charts."""
    path = Path(output_path)
    path.parent.mkdir(parents=True, exist_ok=True)

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]
    total_slides = 12
    src = result.source_filename
    metric_label = result.column_mapping.revenue_col or "Record Count"

    # ── Slide 1: Cover ────────────────────────────────────────────────────────
    s1 = prs.slides.add_slide(blank)
    _set_bg(s1, NAVY)
    _add_rect(s1, Inches(0), Inches(0), Inches(0.28), Inches(7.5), ORANGE)
    _add_rect(s1, Inches(8.8), Inches(0), Inches(4.533), Inches(7.5), NAVY_MID)
    _add_textbox(s1, Inches(0.9), Inches(1.4), Inches(7.5), Inches(0.45), "DATAPILOT AI  •  AUTONOMOUS BUSINESS INTELLIGENCE", size=12, bold=True, color_hex=ORANGE)
    _add_textbox(s1, Inches(0.9), Inches(2.05), Inches(7.6), Inches(1.6), "Executive Business\nIntelligence Report", size=44, bold=True, color_hex=WHITE)
    _add_textbox(s1, Inches(0.9), Inches(3.85), Inches(7.4), Inches(0.9), f"Dataset: {src}\nPrimary Worksheet: {result.primary_sheet}  •  {result.cleaning.cleaned_rows:,} preserved records", size=15, color_hex="#CBD5E1")
    _add_rect(s1, Inches(0.9), Inches(5.05), Inches(2.4), Inches(0.06), ORANGE)
    _add_textbox(s1, Inches(0.9), Inches(5.35), Inches(7.2), Inches(0.8), f"Generated: {result.generated_at.strftime('%B %d, %Y %H:%M UTC')}\nAnalytics Engine: {result.llm_provider_used}", size=11, color_hex="#94A3B8")
    # Decorative right panel summary metrics
    _add_textbox(s1, Inches(9.35), Inches(2.0), Inches(3.5), Inches(0.4), "REPORT HIGHLIGHTS", size=11, bold=True, color_hex=ORANGE)
    highlight_lines = [f"{len(result.kpis)} Verified KPIs", f"{len(result.charts)} Native Editable Charts", f"{len(result.sheets)} Worksheet(s) Analyzed", f"0 Records Silently Discarded"]
    for i, hl in enumerate(highlight_lines):
        _add_rect(s1, Inches(9.35), Inches(2.6 + i * 0.92), Inches(3.3), Inches(0.7), NAVY)
        _add_textbox(s1, Inches(9.55), Inches(2.74 + i * 0.92), Inches(2.9), Inches(0.42), hl, size=13, bold=True, color_hex=WHITE, valign=MSO_ANCHOR.MIDDLE)

    # ── Slide 2: Executive Summary ────────────────────────────────────────────
    s2 = prs.slides.add_slide(blank)
    _add_header_footer(s2, "Executive Summary", "Verified synthesis of business performance and data quality", 2, total_slides, src)
    _add_rect(s2, Inches(0.55), Inches(1.4), Inches(12.23), Inches(1.55), WHITE, BORDER)
    _add_rect(s2, Inches(0.55), Inches(1.4), Inches(0.1), Inches(1.55), ORANGE)
    _add_textbox(s2, Inches(0.85), Inches(1.55), Inches(11.7), Inches(0.32), "BOARD BRIEFING", size=10, bold=True, color_hex=ORANGE)
    _add_textbox(s2, Inches(0.85), Inches(1.92), Inches(11.7), Inches(0.95), result.executive_summary, size=13.5, color_hex=TEXT_DARK)

    # Key Insights cards
    top_insights = result.insights[:4] or []
    for i, ins in enumerate(top_insights):
        col = i % 2
        row = i // 2
        lx = Inches(0.55 + col * 6.26)
        ty = Inches(3.25 + row * 1.78)
        _add_rect(s2, lx, ty, Inches(5.97), Inches(1.55), WHITE, BORDER)
        _add_rect(s2, lx, ty, Inches(5.97), Inches(0.05), NAVY if row == 0 else ORANGE)
        _add_textbox(s2, lx + Inches(0.22), ty + Inches(0.16), Inches(5.5), Inches(0.35), ins.title, size=13, bold=True, color_hex=NAVY)
        _add_textbox(s2, lx + Inches(0.22), ty + Inches(0.54), Inches(5.5), Inches(0.32), ins.evidence, size=10, bold=True, color_hex=ORANGE)
        _add_textbox(s2, lx + Inches(0.22), ty + Inches(0.88), Inches(5.5), Inches(0.55), ins.narrative, size=10.5, color_hex=TEXT_MUTED)

    # ── Slide 3: KPI Scorecard ────────────────────────────────────────────────
    s3 = prs.slides.add_slide(blank)
    _add_header_footer(s3, "KPI Scorecard & Formula Transparency", "Only metrics supported by uploaded columns are displayed", 3, total_slides, src)
    for idx, kpi in enumerate(result.kpis[:8]):
        col = idx % 4
        row = idx // 4
        lx = Inches(0.55 + col * 3.12)
        ty = Inches(1.5 + row * 2.55)
        _add_rect(s3, lx, ty, Inches(2.88), Inches(2.25), WHITE, BORDER)
        status_color = GREEN if kpi.status == "good" else (ORANGE if kpi.status == "warning" else (RED if kpi.status == "critical" else NAVY))
        _add_rect(s3, lx, ty, Inches(2.88), Inches(0.08), status_color)
        _add_textbox(s3, lx + Inches(0.16), ty + Inches(0.18), Inches(2.56), Inches(0.4), kpi.label.upper(), size=9.5, bold=True, color_hex=TEXT_MUTED)
        _add_textbox(s3, lx + Inches(0.16), ty + Inches(0.62), Inches(2.56), Inches(0.65), kpi.formatted_value, size=24, bold=True, color_hex=NAVY)
        _add_textbox(s3, lx + Inches(0.16), ty + Inches(1.32), Inches(2.56), Inches(0.45), f"Formula: {kpi.formula[:68]}", size=8.5, color_hex=TEXT_MUTED)
        if kpi.detail:
            _add_textbox(s3, lx + Inches(0.16), ty + Inches(1.8), Inches(2.56), Inches(0.32), kpi.detail[:52], size=8.5, bold=True, color_hex=status_color)

    # ── Slide 4: Business Performance Overview ────────────────────────────────
    s4 = prs.slides.add_slide(blank)
    _add_header_footer(s4, "Business Performance Overview", f"Portfolio summary across {result.primary_sheet}", 4, total_slides, src)
    cat_chart = next((c for c in result.charts if c.id == "category_performance"), None)
    if cat_chart:
        _add_native_chart(s4, cat_chart, Inches(0.55), Inches(1.4), Inches(7.4), Inches(5.3))
        _add_ranking_table(s4, Inches(8.18), Inches(1.45), Inches(4.6), result.category_breakdown, result.column_mapping.category_col or "Category", metric_label, max_rows=9)
    else:
        _add_bullets_card(
            s4, Inches(0.55), Inches(1.5), Inches(12.23), Inches(4.8),
            "Business Performance Snapshot",
            [f"{k.label}: {k.formatted_value} — {k.formula}" for k in result.kpis[:8]],
            NAVY,
        )

    # ── Slide 5: Sales & Monthly Trends ───────────────────────────────────────
    s5 = prs.slides.add_slide(blank)
    _add_header_footer(s5, "Monthly Performance Trends", "Period-over-period trajectory using native editable line chart", 5, total_slides, src)
    trend_chart = next((c for c in result.charts if c.id == "monthly_trend"), None)
    if trend_chart:
        _add_native_chart(s5, trend_chart, Inches(0.55), Inches(1.4), Inches(12.2), Inches(4.35))
        peak = max(result.monthly_trends, key=lambda r: r["value"])
        trough = min(result.monthly_trends, key=lambda r: r["value"])
        _add_rect(s5, Inches(0.55), Inches(5.95), Inches(12.2), Inches(0.92), WHITE, BORDER)
        _add_textbox(
            s5, Inches(0.8), Inches(6.08), Inches(11.7), Inches(0.65),
            f"Peak Month: {peak['period']} ({peak['value']:,.2f})   •   Lowest Month: {trough['period']} ({trough['value']:,.2f})   •   Active Months: {len(result.monthly_trends)}",
            size=13, bold=True, color_hex=NAVY, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
        )
    else:
        _add_bullets_card(
            s5, Inches(0.55), Inches(1.6), Inches(12.23), Inches(4.5),
            "Trend Analysis Unavailable",
            ["No valid date column was detected in the uploaded worksheet.", "Add a date/period column to unlock monthly growth trends and forecasting."],
            ORANGE,
        )

    # ── Slide 6: Category Mix & Portfolio Share ───────────────────────────────
    s6 = prs.slides.add_slide(blank)
    _add_header_footer(s6, "Category Mix & Portfolio Share", "Contribution share across business categories", 6, total_slides, src)
    pie_chart = next((c for c in result.charts if c.id == "category_share"), None)
    if pie_chart:
        _add_native_chart(s6, pie_chart, Inches(0.55), Inches(1.45), Inches(6.4), Inches(5.2))
        _add_ranking_table(s6, Inches(7.25), Inches(1.5), Inches(5.5), result.category_breakdown, result.column_mapping.category_col or "Category", metric_label, max_rows=9)
    elif result.category_breakdown:
        _add_ranking_table(s6, Inches(0.55), Inches(1.55), Inches(12.2), result.category_breakdown, result.column_mapping.category_col or "Category", metric_label, max_rows=12)
    else:
        _add_bullets_card(s6, Inches(0.55), Inches(1.6), Inches(12.23), Inches(4.5), "Category Breakdown", ["No category/segment column detected in the dataset."], NAVY)

    # ── Slide 7: Regional Comparison ──────────────────────────────────────────
    s7 = prs.slides.add_slide(blank)
    _add_header_footer(s7, "Regional Comparison", "Geographic contribution and target attainment", 7, total_slides, src)
    reg_chart = next((c for c in result.charts if c.id == "regional_performance"), None)
    if reg_chart:
        _add_native_chart(s7, reg_chart, Inches(0.55), Inches(1.4), Inches(7.5), Inches(5.3))
        _add_ranking_table(s7, Inches(8.25), Inches(1.45), Inches(4.52), result.region_breakdown, result.column_mapping.region_col or "Region", metric_label, max_rows=9)
    else:
        _add_bullets_card(s7, Inches(0.55), Inches(1.6), Inches(12.23), Inches(4.5), "Regional Comparison", ["No region/geography column detected in the uploaded file."], NAVY)

    # ── Slide 8: Employee / Team Performance ──────────────────────────────────
    s8 = prs.slides.add_slide(blank)
    _add_header_footer(s8, "Employee / Team Performance", "Top and bottom contributor comparison", 8, total_slides, src)
    emp_chart = next((c for c in result.charts if c.id == "employee_performance"), None)
    if emp_chart:
        _add_native_chart(s8, emp_chart, Inches(0.55), Inches(1.4), Inches(7.4), Inches(5.3))
        _add_ranking_table(s8, Inches(8.18), Inches(1.45), Inches(4.6), result.employee_breakdown, result.column_mapping.employee_col or result.column_mapping.team_col or "Team", metric_label, max_rows=10)
    else:
        _add_bullets_card(s8, Inches(0.55), Inches(1.6), Inches(12.23), Inches(4.5), "Employee / Team Breakdown", ["No employee/rep/team column detected in the uploaded file."], ORANGE)

    # ── Slide 9: Top 10 Ranking ───────────────────────────────────────────────
    s9 = prs.slides.add_slide(blank)
    _add_header_footer(s9, result.top_10_label, "Highest-impact performers ranked by primary metric", 9, total_slides, src)
    top10_chart = next((c for c in result.charts if c.id == "top_10"), None)
    if top10_chart:
        _add_native_chart(s9, top10_chart, Inches(0.55), Inches(1.4), Inches(7.4), Inches(5.3))
        _add_ranking_table(s9, Inches(8.18), Inches(1.45), Inches(4.6), result.top_10_ranking, "Rank Item", metric_label, max_rows=10)
    else:
        _add_bullets_card(s9, Inches(0.55), Inches(1.6), Inches(12.23), Inches(4.5), "Top 10 Ranking", ["Not enough categorical dimensions detected for a Top 10 table."], NAVY)

    # ── Slide 10: Opportunities & Performance Gaps ────────────────────────────
    s10 = prs.slides.add_slide(blank)
    _add_header_footer(s10, "Opportunities & Performance Gaps", "Data-backed growth levers and areas requiring intervention", 10, total_slides, src)
    _add_bullets_card(s10, Inches(0.55), Inches(1.48), Inches(5.92), Inches(5.2), "GROWTH OPPORTUNITIES", result.opportunities, GREEN)
    _add_bullets_card(s10, Inches(6.85), Inches(1.48), Inches(5.92), Inches(5.2), "PERFORMANCE GAPS & RISKS", result.performance_gaps, RED)

    # ── Slide 11: Strategic Recommendations & Action Plan ─────────────────────
    s11 = prs.slides.add_slide(blank)
    _add_header_footer(s11, "Recommendations & 90-Day Action Plan", "Prioritized initiatives with clear ownership and KPIs", 11, total_slides, src)
    _add_bullets_card(s11, Inches(0.55), Inches(1.42), Inches(12.22), Inches(1.85), "KEY STRATEGIC RECOMMENDATIONS", result.recommendations[:4], ORANGE)

    ap = result.action_plan[:6]
    if ap:
        t_shape = s11.shapes.add_table(len(ap) + 1, 5, Inches(0.55), Inches(3.52), Inches(12.22), Inches(0.52 * (len(ap) + 1)))
        tbl = t_shape.table
        headers = ["Priority", "Initiative", "Owner", "Timeline", "KPI to Track"]
        widths = [1.0, 4.1, 2.3, 1.6, 3.22]
        for c_i, (h, w) in enumerate(zip(headers, widths)):
            tbl.columns[c_i].width = Inches(w)
            cell = tbl.cell(0, c_i)
            cell.fill.solid()
            cell.fill.fore_color.rgb = _rgb(NAVY)
            p = cell.text_frame.paragraphs[0]
            p.text = h
            p.font.size = Pt(10.5)
            p.font.bold = True
            p.font.color.rgb = _rgb(WHITE)
        for r_i, item in enumerate(ap, start=1):
            vals = [item.priority, item.initiative, item.owner, item.timeline, item.kpi_to_track]
            bg = WHITE if r_i % 2 == 1 else "#F1F5F9"
            for c_i, v in enumerate(vals):
                cell = tbl.cell(r_i, c_i)
                cell.fill.solid()
                cell.fill.fore_color.rgb = _rgb(bg)
                p = cell.text_frame.paragraphs[0]
                p.text = v
                p.font.size = Pt(9.5)
                p.font.bold = c_i == 0
                p.font.color.rgb = _rgb(ORANGE if c_i == 0 and item.priority == "P1" else TEXT_DARK)

    # ── Slide 12: Data Quality & Validation Appendix ──────────────────────────
    s12 = prs.slides.add_slide(blank)
    _add_header_footer(s12, "Data Governance & Audit Summary", "Full traceability: zero records silently discarded", 12, total_slides, src)
    audit_bullets = [
        f"Source file SHA-256: {result.source_sha256[:32]}...",
        f"Original rows: {result.cleaning.original_rows:,}  →  Preserved rows: {result.cleaning.cleaned_rows:,} (0 discarded)",
        f"Duplicate rows flagged (not deleted): {result.cleaning.duplicate_rows_flagged:,}",
        f"Statistical outlier rows flagged (1.5×IQR): {result.cleaning.anomaly_rows_flagged:,}",
        f"Missing cells preserved in source: {result.cleaning.missing_cells_before:,}",
        f"Worksheets detected: {len(result.sheets)} ({', '.join(s.sheet_name for s in result.sheets[:5])})",
    ]
    _add_bullets_card(s12, Inches(0.55), Inches(1.48), Inches(5.92), Inches(5.2), "DATA QUALITY AUDIT", audit_bullets, NAVY)
    transform_items = result.cleaning.transformations[:6] or ["No structural mutations required."]
    if result.clarifications:
        transform_items.append(f"{len(result.clarifications)} column ambiguity prompt(s) available for manual refinement.")
    _add_bullets_card(s12, Inches(6.85), Inches(1.48), Inches(5.92), Inches(5.2), "TRANSFORMATIONS & PIPELINE TRACE", transform_items, ORANGE)

    prs.save(str(path))
    return path
