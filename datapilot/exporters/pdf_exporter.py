"""Executive PDF Report Exporter (.pdf) using ReportLab.

Produces a crisp, board-ready multi-page PDF featuring:
- Navy Blue / White / Orange enterprise branding & running headers/footers
- Executive summary & KPI Scorecard table with exact calculation formulas
- Native ReportLab vector charts (line & bar charts matching the dataset)
- Category, Regional, Employee, and Top 10 breakdown tables
- Opportunities, Performance Gaps, Strategic Recommendations & Action Plan
- Data Quality Audit & Transformation Log
"""

from __future__ import annotations

from pathlib import Path

from reportlab.graphics.charts.barcharts import VerticalBarChart
from reportlab.graphics.charts.lineplots import LinePlot
from reportlab.graphics.shapes import Drawing, String
from reportlab.lib import colors
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import inch
from reportlab.platypus import (
    PageBreak,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

from datapilot.domain.models import AnalysisResult, ChartSpec, RankedItem
from datapilot.exporters.common import (
    BG_LIGHT,
    BORDER,
    NAVY,
    NAVY_MID,
    ORANGE,
    TEXT_DARK,
    TEXT_MUTED,
    WHITE,
)


def _c(hex_color: str) -> colors.HexColor:
    return colors.HexColor(hex_color)


def _draw_chart(spec: ChartSpec) -> Drawing | None:
    if not spec.categories or not spec.series:
        return None
    d = Drawing(500, 195)
    d.add(String(10, 178, spec.title, fontSize=11, fontName="Helvetica-Bold", fillColor=_c(NAVY)))

    cats = [str(c)[:12] for c in spec.categories[:10]]
    first_series_name = next(iter(spec.series.keys()))
    vals = [float(v) for v in spec.series[first_series_name][:10]]

    if spec.chart_type == "line" and len(vals) >= 2:
        lp = LinePlot()
        lp.x = 55
        lp.y = 32
        lp.width = 420
        lp.height = 130
        lp.data = [[(i, v) for i, v in enumerate(vals)]]
        lp.lines[0].strokeColor = _c(NAVY)
        lp.lines[0].strokeWidth = 2.2
        lp.xValueAxis.valueMin = 0
        lp.xValueAxis.valueMax = max(len(vals) - 1, 1)
        lp.xValueAxis.valueStep = 1
        lp.xValueAxis.labelTextFormat = lambda x: cats[int(round(x))] if 0 <= int(round(x)) < len(cats) else ""
        lp.xValueAxis.labels.fontSize = 7
        lp.xValueAxis.labels.angle = 25
        lp.yValueAxis.labels.fontSize = 7
        lp.yValueAxis.valueMin = min(0, min(vals))
        d.add(lp)
        return d

    bc = VerticalBarChart()
    bc.x = 55
    bc.y = 36
    bc.height = 128
    bc.width = 420
    bc.data = [vals]
    bc.categoryAxis.categoryNames = cats
    bc.categoryAxis.labels.fontSize = 7
    bc.categoryAxis.labels.angle = 20
    bc.categoryAxis.labels.boxAnchor = "ne"
    bc.valueAxis.valueMin = min(0, min(vals))
    bc.valueAxis.labels.fontSize = 7
    bc.bars[0].fillColor = _c(NAVY)
    bc.bars[0].strokeColor = _c(ORANGE)
    bc.bars[0].strokeWidth = 0.4
    d.add(bc)
    return d


def _ranking_table(items: list[RankedItem], dim_label: str, metric_label: str) -> Table:
    rows = [[dim_label, metric_label, "Share %", "Records"]]
    for it in items[:10]:
        rows.append([it.name[:34], f"{it.value:,.2f}", f"{it.share_pct:.1f}%", f"{it.records:,}"])
    tbl = Table(rows, colWidths=[2.6 * inch, 1.5 * inch, 1.0 * inch, 0.9 * inch], repeatRows=1)
    tbl.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), _c(NAVY_MID)),
                ("TEXTCOLOR", (0, 0), (-1, 0), _c(WHITE)),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("FONTSIZE", (0, 0), (-1, -1), 8.5),
                ("ALIGN", (1, 0), (-1, -1), "RIGHT"),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [_c(WHITE), _c(BG_LIGHT)]),
                ("GRID", (0, 0), (-1, -1), 0.4, _c(BORDER)),
                ("TOPPADDING", (0, 0), (-1, -1), 4),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
            ]
        )
    )
    return tbl


def export_pdf_report(result: AnalysisResult, output_path: str | Path) -> Path:
    path = Path(output_path)
    path.parent.mkdir(parents=True, exist_ok=True)

    styles = getSampleStyleSheet()
    h1_style = ParagraphStyle("DP_H1", parent=styles["Heading1"], fontSize=22, textColor=_c(WHITE), spaceAfter=6)
    sub_style = ParagraphStyle("DP_Sub", parent=styles["Normal"], fontSize=10, textColor=_c("#CBD5E1"))
    h2_style = ParagraphStyle("DP_H2", parent=styles["Heading2"], fontSize=13, textColor=_c(NAVY), spaceBefore=12, spaceAfter=6)
    body_style = ParagraphStyle("DP_Body", parent=styles["Normal"], fontSize=9.5, leading=14, textColor=_c(TEXT_DARK))
    bullet_style = ParagraphStyle("DP_Bullet", parent=body_style, leftIndent=14, spaceAfter=4)

    def _on_page(canvas, doc) -> None:
        canvas.saveState()
        canvas.setFillColor(_c(NAVY))
        canvas.rect(0, letter[1] - 28, letter[0], 28, fill=1, stroke=0)
        canvas.setFillColor(_c(ORANGE))
        canvas.rect(0, letter[1] - 30, letter[0], 2, fill=1, stroke=0)
        canvas.setFillColor(_c(WHITE))
        canvas.setFont("Helvetica-Bold", 8.5)
        canvas.drawString(36, letter[1] - 18, "DATAPILOT AI  |  EXECUTIVE BI REPORT")
        canvas.setFont("Helvetica", 8)
        canvas.drawRightString(letter[0] - 36, letter[1] - 18, result.source_filename[:45])
        # Footer
        canvas.setFillColor(_c(TEXT_MUTED))
        canvas.setFont("Helvetica", 7.5)
        canvas.drawString(36, 20, f"Generated {result.generated_at.strftime('%Y-%m-%d %H:%M UTC')}  •  All KPIs formula-verified")
        canvas.drawRightString(letter[0] - 36, 20, f"Page {doc.page}")
        canvas.restoreState()

    doc = SimpleDocTemplate(
        str(path),
        pagesize=letter,
        leftMargin=0.6 * inch,
        rightMargin=0.6 * inch,
        topMargin=0.72 * inch,
        bottomMargin=0.55 * inch,
        title=f"DataPilot AI Executive Report - {result.source_filename}",
    )

    story = []
    # Cover banner box
    cover_tbl = Table(
        [
            [Paragraph("DataPilot AI — Executive Business Intelligence Report", h1_style)],
            [Paragraph(f"Source: {result.source_filename}  •  Primary Sheet: {result.primary_sheet}  •  {result.cleaning.cleaned_rows:,} Records Preserved", sub_style)],
        ],
        colWidths=[7.3 * inch],
    )
    cover_tbl.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, -1), _c(NAVY)),
                ("LINEBELOW", (0, -1), (-1, -1), 4, _c(ORANGE)),
                ("TOPPADDING", (0, 0), (-1, 0), 18),
                ("BOTTOMPADDING", (0, -1), (-1, -1), 16),
                ("LEFTPADDING", (0, 0), (-1, -1), 16),
                ("RIGHTPADDING", (0, 0), (-1, -1), 16),
            ]
        )
    )
    story.append(cover_tbl)
    story.append(Spacer(1, 14))

    story.append(Paragraph("Executive Summary", h2_style))
    story.append(Paragraph(result.executive_summary, body_style))
    story.append(Spacer(1, 10))

    # KPI Scorecard with Formulas
    story.append(Paragraph("KPI Scorecard & Formula Transparency", h2_style))
    kpi_rows = [["KPI Metric", "Value", "Calculation Formula", "Status"]]
    for k in result.kpis:
        kpi_rows.append([
            Paragraph(k.label, body_style),
            Paragraph(f"<b>{k.formatted_value}</b>", body_style),
            Paragraph(k.formula, ParagraphStyle("sm", parent=body_style, fontSize=7.8, leading=10)),
            k.status.upper(),
        ])
    kpi_tbl = Table(kpi_rows, colWidths=[1.8 * inch, 1.15 * inch, 3.5 * inch, 0.85 * inch], repeatRows=1)
    kpi_tbl.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), _c(NAVY)),
                ("TEXTCOLOR", (0, 0), (-1, 0), _c(WHITE)),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("FONTSIZE", (0, 0), (-1, 0), 8.5),
                ("FONTSIZE", (3, 1), (3, -1), 7.5),
                ("ALIGN", (3, 0), (3, -1), "CENTER"),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [_c(WHITE), _c(BG_LIGHT)]),
                ("GRID", (0, 0), (-1, -1), 0.4, _c(BORDER)),
                ("TOPPADDING", (0, 0), (-1, -1), 5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
            ]
        )
    )
    story.append(kpi_tbl)

    # Charts Page
    story.append(PageBreak())
    story.append(Paragraph("Visual Analytics", h2_style))
    drawn = 0
    for spec in result.charts[:4]:
        if spec.chart_type == "pie":
            continue
        drawing = _draw_chart(spec)
        if drawing:
            story.append(drawing)
            story.append(Spacer(1, 10))
            drawn += 1
        if drawn >= 3:
            break

    # Breakdowns
    metric_label = result.column_mapping.revenue_col or "Record Count"
    if result.category_breakdown:
        story.append(Paragraph("Category Breakdown", h2_style))
        story.append(_ranking_table(result.category_breakdown, result.column_mapping.category_col or "Category", metric_label))
    if result.region_breakdown:
        story.append(Paragraph("Regional Comparison", h2_style))
        story.append(_ranking_table(result.region_breakdown, result.column_mapping.region_col or "Region", metric_label))
    if result.employee_breakdown:
        story.append(Paragraph("Employee / Team Performance", h2_style))
        story.append(_ranking_table(result.employee_breakdown, result.column_mapping.employee_col or result.column_mapping.team_col or "Team", metric_label))

    # Recommendations & Action Plan
    story.append(PageBreak())
    story.append(Paragraph("Opportunities", h2_style))
    for op in result.opportunities:
        story.append(Paragraph(f"• {op}", bullet_style))

    story.append(Paragraph("Performance Gaps & Risks", h2_style))
    for g in result.performance_gaps:
        story.append(Paragraph(f"• {g}", bullet_style))

    story.append(Paragraph("Strategic Recommendations", h2_style))
    for rec in result.recommendations:
        story.append(Paragraph(f"• {rec}", bullet_style))

    if result.action_plan:
        story.append(Paragraph("Prioritized Action Plan", h2_style))
        ap_rows = [["Priority", "Initiative", "Owner", "Timeline", "KPI"]]
        for ap in result.action_plan:
            ap_rows.append([ap.priority, Paragraph(ap.initiative, body_style), ap.owner, ap.timeline, ap.kpi_to_track])
        ap_tbl = Table(ap_rows, colWidths=[0.7 * inch, 2.6 * inch, 1.4 * inch, 1.0 * inch, 1.6 * inch], repeatRows=1)
        ap_tbl.setStyle(
            TableStyle(
                [
                    ("BACKGROUND", (0, 0), (-1, 0), _c(NAVY)),
                    ("TEXTCOLOR", (0, 0), (-1, 0), _c(WHITE)),
                    ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                    ("FONTSIZE", (0, 0), (-1, -1), 8.2),
                    ("ROWBACKGROUNDS", (0, 1), (-1, -1), [_c(WHITE), _c(BG_LIGHT)]),
                    ("GRID", (0, 0), (-1, -1), 0.4, _c(BORDER)),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("TOPPADDING", (0, 0), (-1, -1), 4),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                ]
            )
        )
        story.append(ap_tbl)

    # Data Quality Audit
    story.append(Paragraph("Data Quality & Audit Trail", h2_style))
    audit_rows = [
        ["Original Rows", f"{result.cleaning.original_rows:,}"],
        ["Preserved Cleaned Rows", f"{result.cleaning.cleaned_rows:,}"],
        ["Records Silently Discarded", f"{result.cleaning.records_discarded:,}"],
        ["Duplicates Flagged", f"{result.cleaning.duplicate_rows_flagged:,}"],
        ["Missing Cells (Source)", f"{result.cleaning.missing_cells_before:,}"],
        ["Statistical Anomalies Flagged", f"{result.cleaning.anomaly_rows_flagged:,}"],
        ["Source SHA-256", result.source_sha256[:32] + "..."],
    ]
    audit_tbl = Table(audit_rows, colWidths=[2.5 * inch, 4.8 * inch])
    audit_tbl.setStyle(
        TableStyle(
            [
                ("ROWBACKGROUNDS", (0, 0), (-1, -1), [_c(WHITE), _c(BG_LIGHT)]),
                ("FONTNAME", (0, 0), (0, -1), "Helvetica-Bold"),
                ("FONTSIZE", (0, 0), (-1, -1), 8.5),
                ("GRID", (0, 0), (-1, -1), 0.4, _c(BORDER)),
                ("TOPPADDING", (0, 0), (-1, -1), 4),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
            ]
        )
    )
    story.append(audit_tbl)

    doc.build(story, onFirstPage=_on_page, onLaterPages=_on_page)
    return path
