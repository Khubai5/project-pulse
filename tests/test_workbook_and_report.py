from openpyxl import load_workbook

from pulse import report
from pulse.data import load_project


def test_sample_workbook_loads(sample_path):
    p = load_project(sample_path)
    assert p.name.startswith("Nova-2")
    assert len(p.tasks) > 20 and len(p.risks) >= 10 and len(p.kpis) >= 10
    assert p.tasks["milestone"].sum() >= 3


def test_sample_workbook_has_formulas_tables_and_charts(sample_path):
    wb = load_workbook(sample_path)
    assert {"Dashboard", "Settings", "Tasks", "Risks", "KPI_History"} <= set(wb.sheetnames)
    assert "tblTasks" in wb["Tasks"].tables and "tblRisks" in wb["Risks"].tables
    assert str(wb["Tasks"]["P2"].value).startswith("=IF(")
    assert len(wb["Dashboard"]._charts) == 3
    assert "StatusDate" in wb.defined_names


def test_report_exports(sample_path, tmp_path):
    rep = report.build_report(load_project(sample_path))
    assert rep.summary.overall_rag in {"Green", "Amber", "Red"}
    xlsx, pdf = report.save(rep, tmp_path)
    assert pdf.read_bytes()[:4] == b"%PDF"
    ws = load_workbook(xlsx)["Status Report"]
    assert "Weekly Status Report" in ws["A1"].value
