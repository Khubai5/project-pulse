"""Weekly status report: one data model, two outputs (Excel and PDF)."""
from __future__ import annotations

from dataclasses import dataclass
from io import BytesIO
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from . import metrics, risks
from .data import Project

RAG_HEX = {"Green": "0AAC23", "Amber": "FBB315", "Red": "DC3C3D"}
RAG_TEXT = {"Green": "FFFFFF", "Amber": "191919", "Red": "FFFFFF"}


@dataclass
class StatusReport:
    project: str
    as_of: pd.Timestamp
    summary: metrics.Summary
    risk_rag: str
    workstreams: pd.DataFrame
    completed: pd.DataFrame
    upcoming: pd.DataFrame
    issues: pd.DataFrame  # overdue / at-risk tasks
    top_risks: pd.DataFrame
    headline: str


def _headline(s: metrics.Summary, issues: pd.DataFrame, warnings: pd.DataFrame) -> str:
    parts = [
        f"Overall {s.overall_rag}.",
        f"{s.pct_complete:.0%} complete vs {s.planned_pct:.0%} planned (SPI {s.spi:.2f}, CPI {s.cpi:.2f}).",
    ]
    if s.finish_slip_days > 0:
        parts.append(f"Forecast finish {s.forecast_finish:%d %b %Y}, {s.finish_slip_days} days after baseline.")
    else:
        parts.append(f"On track for baseline finish {s.baseline_finish:%d %b %Y}.")
    if len(issues):
        parts.append(f"{len(issues)} task(s) overdue or at risk; {len(warnings)} risk early warning(s).")
    return " ".join(parts)


def build_report(project: Project, as_of: pd.Timestamp | None = None) -> StatusReport:
    as_of = pd.Timestamp(as_of or project.status_date).normalize()
    tasks = metrics.enrich_tasks(project.tasks, as_of)
    assessed = risks.assess_risks(project.risks, tasks, as_of)
    r_rag = risks.risk_rag(assessed)
    summary = metrics.summarise(tasks, as_of, risk_rag=r_rag)
    issues = tasks[tasks["status"].isin(["Overdue", "At Risk"])].sort_values("slip_days", ascending=False)
    warnings = assessed[assessed["early_warning"]]
    top = warnings.head(5)
    return StatusReport(
        project=project.name,
        as_of=as_of,
        summary=summary,
        risk_rag=r_rag,
        workstreams=metrics.workstream_summary(tasks),
        completed=metrics.recently_completed(tasks, as_of),
        upcoming=metrics.upcoming(tasks, as_of),
        issues=issues,
        top_risks=top,
        headline=_headline(summary, issues, warnings),
    )


# --------------------------------------------------------------------------- Excel

_THIN = Side(style="thin", color="D0D0D0")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_HEAD_FILL = PatternFill("solid", fgColor="1F3864")
_HEAD_FONT = Font(bold=True, color="FFFFFF")


def _rag_cell(cell, value: str) -> None:
    cell.value = value
    cell.fill = PatternFill("solid", fgColor=RAG_HEX[value])
    cell.font = Font(bold=True, color=RAG_TEXT[value])
    cell.alignment = Alignment(horizontal="center")


def _table(ws, top: int, title: str, df: pd.DataFrame, formats: dict[str, str] | None = None) -> int:
    """Write a titled table at row ``top``; return the next free row."""
    formats = formats or {}
    ws.cell(row=top, column=1, value=title).font = Font(bold=True, size=12, color="1F3864")
    top += 1
    if df.empty:
        ws.cell(row=top, column=1, value="None").font = Font(italic=True, color="666666")
        return top + 2
    for j, col in enumerate(df.columns, start=1):
        c = ws.cell(row=top, column=j, value=col)
        c.fill, c.font, c.border = _HEAD_FILL, _HEAD_FONT, _BORDER
    for i, row in enumerate(df.itertuples(index=False), start=top + 1):
        for j, (col, val) in enumerate(zip(df.columns, row), start=1):
            if isinstance(val, pd.Timestamp):
                val = val.to_pydatetime()
            c = ws.cell(row=i, column=j, value=val)
            c.border = _BORDER
            c.alignment = Alignment(vertical="top", wrap_text=isinstance(val, str) and len(val) > 30)
            if col in formats:
                c.number_format = formats[col]
            if col == "RAG" and val in RAG_HEX:
                _rag_cell(c, val)
    return top + len(df) + 2


def _task_view(df: pd.DataFrame) -> pd.DataFrame:
    return pd.DataFrame(
        {
            "ID": df["id"],
            "Task": df["task"],
            "Owner": df["owner"],
            "Baseline Finish": df["baseline_finish"],
            "Forecast Finish": df["finish"],
            "Slip (days)": df["slip_days"],
            "% Complete": df["pct_complete"],
            "Status": df["status"],
        }
    )


def _risk_view(df: pd.DataFrame) -> pd.DataFrame:
    return pd.DataFrame(
        {
            "ID": df["id"],
            "Risk": df["risk"],
            "Owner": df["owner"],
            "Score": df["score"],
            "Rating": df["rating"],
            "Early Warning": df["flags"].map("; ".join),
            "Mitigation": df["mitigation"],
            "Due": df["mitigation_due"],
        }
    )


def to_excel(report: StatusReport) -> bytes:
    s = report.summary
    wb = Workbook()
    ws = wb.active
    ws.title = "Status Report"
    ws.sheet_view.showGridLines = False

    ws["A1"] = f"{report.project} - Weekly Status Report"
    ws["A1"].font = Font(bold=True, size=16, color="1F3864")
    ws["A2"] = f"Status date: {report.as_of:%d %b %Y}"
    ws["A2"].font = Font(color="666666")
    ws["A3"] = report.headline
    ws["A3"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells("A3:H3")
    ws.row_dimensions[3].height = 48

    ws["A5"], ws["C5"], ws["E5"], ws["G5"] = "Overall", "Schedule", "Cost", "Risk"
    for col in "ACEG":
        ws[f"{col}5"].font = Font(bold=True)
    _rag_cell(ws["B5"], s.overall_rag)
    _rag_cell(ws["D5"], s.schedule_rag)
    _rag_cell(ws["F5"], s.cost_rag)
    _rag_cell(ws["H5"], report.risk_rag)

    kpis = [
        ("% Complete (earned)", s.pct_complete, "0%"),
        ("% Planned", s.planned_pct, "0%"),
        ("SPI", s.spi, "0.00"),
        ("CPI", s.cpi, "0.00"),
        ("Budget at completion (₹ lakh)", s.bac, "0.0"),
        ("Estimate at completion (₹ lakh)", s.eac, "0.0"),
        ("Baseline finish", s.baseline_finish.to_pydatetime(), "dd mmm yyyy"),
        ("Forecast finish", s.forecast_finish.to_pydatetime(), "dd mmm yyyy"),
    ]
    for i, (label, value, fmt) in enumerate(kpis, start=7):
        ws.cell(row=i, column=1, value=label)
        c = ws.cell(row=i, column=3, value=value)
        c.number_format, c.font = fmt, Font(bold=True)

    row = 7 + len(kpis) + 1
    ws_view = report.workstreams[["Workstream", "Tasks", "Complete", "Overdue", "At Risk", "% Complete", "SPI", "CPI", "RAG"]]
    row = _table(ws, row, "Workstreams", ws_view, {"% Complete": "0%", "SPI": "0.00", "CPI": "0.00"})
    date_fmt = {"Baseline Finish": "dd mmm", "Forecast Finish": "dd mmm", "% Complete": "0%"}
    row = _table(ws, row, "Completed in the last 2 weeks", _task_view(report.completed), date_fmt)
    row = _table(ws, row, "Overdue / at-risk tasks", _task_view(report.issues), date_fmt)
    row = _table(ws, row, "Coming up in the next 2 weeks", _task_view(report.upcoming), date_fmt)
    _table(ws, row, "Top risks with early warnings", _risk_view(report.top_risks), {"Due": "dd mmm"})

    widths = [10, 42, 16, 16, 16, 30, 40, 12]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToHeight = 0

    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


# --------------------------------------------------------------------------- PDF

def to_pdf(report: StatusReport) -> bytes:
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.lib.units import mm
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    styles = getSampleStyleSheet()
    small = styles["BodyText"].clone("small", fontSize=8, leading=10)
    s = report.summary
    buf = BytesIO()
    doc = SimpleDocTemplate(
        buf, pagesize=landscape(A4), leftMargin=14 * mm, rightMargin=14 * mm, topMargin=12 * mm, bottomMargin=12 * mm,
        title=f"{report.project} status report {report.as_of:%Y-%m-%d}",
    )
    navy = colors.HexColor("#1F3864")
    story = [
        Paragraph(f"<font color='#1F3864'><b>{report.project}</b> - Weekly Status Report</font>", styles["Title"]),
        Paragraph(f"Status date: {report.as_of:%d %b %Y}", styles["Normal"]),
        Spacer(1, 4 * mm),
        Paragraph(report.headline, styles["BodyText"]),
        Spacer(1, 4 * mm),
    ]

    rag_row = [["Overall", s.overall_rag, "Schedule", s.schedule_rag, "Cost", s.cost_rag, "Risk", report.risk_rag]]
    rag_tbl = Table(rag_row, colWidths=[22 * mm, 22 * mm] * 4)
    rag_style = [("FONTNAME", (0, 0), (-1, -1), "Helvetica-Bold"), ("ALIGN", (0, 0), (-1, -1), "CENTER")]
    for i in (1, 3, 5, 7):
        val = rag_row[0][i]
        rag_style += [
            ("BACKGROUND", (i, 0), (i, 0), colors.HexColor("#" + RAG_HEX[val])),
            ("TEXTCOLOR", (i, 0), (i, 0), colors.HexColor("#" + RAG_TEXT[val])),
        ]
    rag_tbl.setStyle(TableStyle(rag_style))
    story += [rag_tbl, Spacer(1, 4 * mm)]

    kpi = [
        ["% complete", "% planned", "SPI", "CPI", "BAC (INR lakh)", "EAC (INR lakh)", "Baseline finish", "Forecast finish"],
        [f"{s.pct_complete:.0%}", f"{s.planned_pct:.0%}", f"{s.spi:.2f}", f"{s.cpi:.2f}", f"{s.bac:.1f}",
         f"{s.eac:.1f}", f"{s.baseline_finish:%d %b %Y}", f"{s.forecast_finish:%d %b %Y}"],
    ]
    story += [_grid(kpi, navy, colors), Spacer(1, 5 * mm)]

    def section(title: str, rows: list[list[str]], widths=None):
        story.append(Paragraph(f"<font color='#1F3864'><b>{title}</b></font>", styles["Heading4"]))
        if len(rows) == 1:
            story.append(Paragraph("<i>None</i>", small))
        else:
            body = [rows[0]] + [[Paragraph(str(c), small) for c in r] for r in rows[1:]]
            story.append(_grid(body, navy, colors, widths))
        story.append(Spacer(1, 3 * mm))

    wsd = report.workstreams
    section(
        "Workstreams",
        [["Workstream", "Tasks", "Done", "Overdue", "At risk", "% complete", "SPI", "CPI", "RAG"]]
        + [[r["Workstream"], r["Tasks"], r["Complete"], r["Overdue"], r["At Risk"], f"{r['% Complete']:.0%}",
            _fmt(r["SPI"]), _fmt(r["CPI"]), r["RAG"]] for _, r in wsd.iterrows()],
    )
    task_head = ["ID", "Task", "Owner", "Baseline", "Forecast", "Slip (d)", "% done", "Status"]
    tw = [14 * mm, 80 * mm, 28 * mm, 22 * mm, 22 * mm, 18 * mm, 18 * mm, 22 * mm]

    def task_rows(df):
        return [task_head] + [
            [r.id, r.task, r.owner, f"{r.baseline_finish:%d %b}", f"{r.finish:%d %b}", r.slip_days,
             f"{r.pct_complete:.0%}", r.status] for r in df.itertuples()
        ]

    section("Completed in the last 2 weeks", task_rows(report.completed), tw)
    section("Overdue / at-risk tasks", task_rows(report.issues), tw)
    section("Coming up in the next 2 weeks", task_rows(report.upcoming), tw)
    section(
        "Top risks with early warnings",
        [["ID", "Risk", "Owner", "Score", "Early warning", "Mitigation", "Due"]]
        + [[r.id, r.risk, r.owner, r.score, "; ".join(r.flags), r.mitigation, f"{r.mitigation_due:%d %b}"]
           for r in report.top_risks.itertuples()],
        [12 * mm, 62 * mm, 26 * mm, 14 * mm, 52 * mm, 78 * mm, 16 * mm],
    )
    doc.build(story)
    return buf.getvalue()


def _fmt(v: float) -> str:
    return "-" if pd.isna(v) else f"{v:.2f}"


def _grid(rows, navy, colors, widths=None):
    from reportlab.platypus import Table, TableStyle

    t = Table(rows, colWidths=widths, repeatRows=1)
    style = [
        ("BACKGROUND", (0, 0), (-1, 0), navy),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 8),
        ("GRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#D0D0D0")),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F4F6FA")]),
    ]
    for i, row in enumerate(rows[1:], start=1):
        last = row[-1]
        val = getattr(last, "text", last)
        if val in RAG_HEX:
            style += [
                ("BACKGROUND", (-1, i), (-1, i), colors.HexColor("#" + RAG_HEX[val])),
                ("TEXTCOLOR", (-1, i), (-1, i), colors.HexColor("#" + RAG_TEXT[val])),
            ]
    t.setStyle(TableStyle(style))
    return t


def save(report: StatusReport, out_dir: str | Path) -> list[Path]:
    """Write both formats to ``out_dir``; return the file paths."""
    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)
    stem = f"status_report_{report.as_of:%Y-%m-%d}"
    xlsx, pdf = out / f"{stem}.xlsx", out / f"{stem}.pdf"
    xlsx.write_bytes(to_excel(report))
    pdf.write_bytes(to_pdf(report))
    return [xlsx, pdf]
