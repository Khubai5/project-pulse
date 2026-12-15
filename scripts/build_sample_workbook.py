"""Build data/sample_project.xlsx - the demo project workbook.

The project, people and numbers are fictional. The workbook is built the way a
PM would keep a tracker in Excel:

* Excel Tables (tblTasks, tblRisks, tblKPI) so Power BI / Power Automate can
  read them directly
* formula columns for Planned %, Slip, Status, PV/EV, risk Score, Rating and
  Early Warning, all driven by the named cell ``StatusDate``
* conditional formatting, data validation and drop-downs
* a Dashboard sheet built only from formulas (COUNTIFS / SUMIFS / SUMPRODUCT)
  with native Excel charts and a 5x5 risk heat map

Run:  python scripts/build_sample_workbook.py
"""
from __future__ import annotations

import sys
from datetime import date, timedelta
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import CellIsRule, DataBarRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from pulse import metrics  # noqa: E402

OUT = ROOT / "data" / "sample_project.xlsx"
PROJECT = "Nova-2 Patient Monitor - Firmware 2.0 Release"
STATUS_DATE = date(2026, 12, 11)


def d(s: str) -> date:
    """'09-14' -> date; Sep-Dec are 2026, Jan-Apr are 2027."""
    m, day = map(int, s.split("-"))
    return date(2026 if m >= 9 else 2027, m, day)


# fmt: off
# ID, Task, Workstream, Owner, Baseline Start, Baseline Finish, Start, Finish, % Complete, Budget, Actual, Depends On, Milestone
TASKS = [
    ("T01", "Stakeholder requirements sign-off", "Requirements & Design", "A. Mehta", "09-01", "09-18", "09-01", "09-18", 1.00, 3.0, 2.8, "", "N"),
    ("T02", "System architecture & design review", "Requirements & Design", "A. Mehta", "09-14", "10-09", "09-14", "10-14", 1.00, 4.0, 4.3, "T01", "N"),
    ("M01", "Design freeze", "Requirements & Design", "A. Mehta", "10-09", "10-09", "10-14", "10-14", 1.00, 0.0, 0.0, "T02", "Y"),
    ("T03", "Sensor driver updates", "Firmware", "R. Iyer", "10-12", "11-13", "10-15", "11-20", 1.00, 6.0, 6.6, "M01", "N"),
    ("T04", "Alarm management module", "Firmware", "R. Iyer", "10-19", "11-27", "10-19", "12-18", 0.80, 8.0, 7.9, "M01", "N"),
    ("T05", "Bluetooth LE connectivity stack", "Firmware", "V. Rao", "10-26", "12-04", "10-26", "12-04", 1.00, 6.5, 6.2, "M01", "N"),
    ("T06", "Power optimisation", "Firmware", "V. Rao", "11-16", "12-18", "11-16", "12-23", 0.55, 4.0, 2.6, "T05", "N"),
    ("M02", "Firmware code complete", "Firmware", "R. Iyer", "12-18", "12-18", "12-23", "12-23", 0.00, 0.0, 0.0, "T04,T06", "Y"),
    ("T07", "App: patient dashboard screens", "Mobile App", "S. Kulkarni", "10-12", "11-20", "10-12", "11-18", 1.00, 5.0, 4.6, "M01", "N"),
    ("T08", "App: device pairing & sync", "Mobile App", "S. Kulkarni", "11-02", "12-11", "11-02", "12-11", 0.85, 5.5, 5.1, "T05", "N"),
    ("T09", "App: alert notifications", "Mobile App", "S. Kulkarni", "11-23", "12-24", "11-30", "01-08", 0.40, 4.0, 1.6, "T04", "N"),
    ("T10", "Test plan & protocols", "Verification & Validation", "P. Deshpande", "10-19", "11-13", "10-19", "11-13", 1.00, 3.0, 2.9, "M01", "N"),
    ("T11", "Test rig & automation setup", "Verification & Validation", "P. Deshpande", "11-09", "12-04", "11-09", "12-16", 0.80, 4.5, 4.4, "T10", "N"),
    ("T12", "Unit & integration testing", "Verification & Validation", "P. Deshpande", "12-07", "01-15", "12-14", "01-22", 0.00, 6.0, 0.0, "T11", "N"),
    ("T13", "System verification testing", "Verification & Validation", "P. Deshpande", "01-18", "02-12", "01-25", "02-19", 0.00, 7.0, 0.0, "T12,M02", "N"),
    ("T14", "Usability validation study", "Verification & Validation", "K. Joshi", "01-25", "02-19", "01-25", "02-19", 0.00, 5.0, 0.0, "T09", "N"),
    ("M03", "V&V complete", "Verification & Validation", "P. Deshpande", "02-19", "02-19", "02-26", "02-26", 0.00, 0.0, 0.0, "T13,T14", "Y"),
    ("T15", "Risk management file update", "Regulatory & Quality", "N. Shaikh", "09-21", "12-04", "09-21", "12-04", 0.90, 3.5, 3.6, "T01", "N"),
    ("T16", "Cybersecurity documentation", "Regulatory & Quality", "N. Shaikh", "11-02", "12-18", "11-02", "12-18", 0.70, 3.0, 2.1, "M01", "N"),
    ("T17", "Design history file compilation", "Regulatory & Quality", "N. Shaikh", "01-04", "02-26", "01-04", "03-05", 0.00, 4.0, 0.0, "T15", "N"),
    ("T18", "Regulatory submission package", "Regulatory & Quality", "N. Shaikh", "02-22", "03-12", "03-01", "03-19", 0.00, 3.0, 0.0, "T17,M03", "N"),
    ("T19", "Supplier PCB qualification", "Manufacturing Readiness", "M. Pillai", "10-05", "11-27", "10-05", "11-27", 1.00, 5.0, 5.4, "M01", "N"),
    ("T20", "Production test fixture build", "Manufacturing Readiness", "M. Pillai", "11-16", "12-24", "11-16", "12-24", 0.55, 6.0, 3.4, "T19", "N"),
    ("T21", "Pilot production run (50 units)", "Manufacturing Readiness", "M. Pillai", "01-11", "02-05", "01-11", "02-05", 0.00, 8.0, 0.0, "T20,M02", "N"),
    ("T22", "Line operator training & SOPs", "Manufacturing Readiness", "M. Pillai", "01-25", "02-19", "01-25", "02-19", 0.00, 2.5, 0.0, "T21", "N"),
    ("M04", "Pilot build complete", "Manufacturing Readiness", "M. Pillai", "02-05", "02-05", "02-05", "02-05", 0.00, 0.0, 0.0, "T21", "Y"),
    ("T23", "Field service & support training", "Launch", "K. Joshi", "02-15", "03-12", "02-15", "03-12", 0.00, 2.0, 0.0, "M03", "N"),
    ("T24", "Launch readiness review", "Launch", "A. Mehta", "03-15", "03-19", "03-22", "03-26", 0.00, 1.0, 0.0, "T18,T23", "N"),
    ("M05", "Release to production", "Launch", "A. Mehta", "03-19", "03-19", "03-26", "03-26", 0.00, 0.0, 0.0, "T24", "Y"),
]

# ID, Risk, Category, Owner, P, I, Mitigation, Mitigation Due, Status, Trend, Linked Task
RISKS = [
    ("R01", "Alarm module complexity delays firmware code complete", "Schedule", "R. Iyer", 4, 4,
     "Move one developer from the app team for 3 weeks; split delivery into core and extended alarms", "12-18", "Mitigating", "Rising", "T04"),
    ("R02", "Single-source PCB supplier lead time increases", "Supply Chain", "M. Pillai", 3, 5,
     "Qualify a second supplier; place buffer order for pilot quantities", "01-08", "Open", "Stable", "T21"),
    ("R03", "Test rig delay compresses the V&V window", "Schedule", "P. Deshpande", 4, 4,
     "Rent an interim rig; automate regression suites first", "12-04", "Open", "Rising", "T11"),
    ("R04", "Gaps found in cybersecurity documentation at QA review", "Compliance", "N. Shaikh", 3, 4,
     "Early gap review with QA against the premarket cybersecurity checklist", "12-15", "Mitigating", "Stable", "T16"),
    ("R05", "Not enough participants for the usability study", "Resource", "K. Joshi", 2, 3,
     "Book clinical site in December; keep a backup participant pool", "01-08", "Open", "Falling", "T14"),
    ("R06", "BLE pairing issues on older phones", "Technical", "S. Kulkarni", 3, 3,
     "Build a device compatibility matrix; test on the top-20 phones in the market", "12-18", "Mitigating", "Stable", "T08"),
    ("R07", "Key firmware engineer on leave in late December", "Resource", "R. Iyer", 3, 3,
     "Knowledge transfer and pair programming before leave", "12-11", "Mitigating", "Stable", "T04"),
    ("R08", "Test fixture build exceeds budget", "Cost", "M. Pillai", 3, 3,
     "Fixed-price quote from vendor; weekly cost review", "12-24", "Open", "Rising", "T20"),
    ("R09", "Regulatory guidance changes mid-project", "Compliance", "N. Shaikh", 1, 5,
     "Monitor regulator updates monthly; consultant on call", "02-26", "Open", "Stable", "T18"),
    ("R10", "Power optimisation misses the battery-life target", "Technical", "V. Rao", 2, 4,
     "Early profiling; fallback to a lower sampling rate in standby", "12-18", "Mitigating", "Stable", "T06"),
    ("R11", "Requirement changes after design freeze", "Scope", "A. Mehta", 2, 3,
     "Weekly change control board; impact assessment for every request", "10-30", "Closed", "Falling", "T02"),
    ("R12", "Pilot units miss the 95% first-pass production yield", "Quality", "M. Pillai", 2, 4,
     "Design-for-manufacture review; golden-unit calibration", "01-29", "Open", "Stable", "T21"),
]

# Weekly defect log (opened, closed) - first 15 Fridays from 4 Sep 2026
DEFECTS = [(0, 0), (0, 0), (1, 0), (2, 1), (3, 1), (5, 3), (6, 4), (8, 5), (9, 7), (11, 8), (12, 9), (10, 9), (13, 8), (11, 9), (12, 8)]
# fmt: on

NAVY = "1F3864"
HEAD_FILL = PatternFill("solid", fgColor=NAVY)
HEAD_FONT = Font(bold=True, color="FFFFFF")
THIN = Side(style="thin", color="D0D0D0")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
GREEN, AMBER, RED = "0AAC23", "FBB315", "DC3C3D"
FILL = {c: PatternFill("solid", fgColor=c) for c in (GREEN, AMBER, RED)}
SOFT = {
    GREEN: PatternFill("solid", fgColor="D6F5DB"),
    AMBER: PatternFill("solid", fgColor="FFF1CC"),
    RED: PatternFill("solid", fgColor="F9D6D6"),
}


def task_frame() -> pd.DataFrame:
    rows = []
    for t in TASKS:
        rows.append(dict(
            id=t[0], task=t[1], workstream=t[2], owner=t[3],
            baseline_start=pd.Timestamp(d(t[4])), baseline_finish=pd.Timestamp(d(t[5])),
            start=pd.Timestamp(d(t[6])), finish=pd.Timestamp(d(t[7])),
            pct_complete=t[8], budget=t[9], actual_cost=t[10], depends_on=t[11], milestone=t[12] == "Y",
        ))
    return pd.DataFrame(rows)


def kpi_history() -> list[tuple]:
    """Weekly snapshots ending on the status date.

    PV and the task counts are derived from the plan. EV and AC for past weeks
    are back-filled along a smooth path that ends at this week's computed
    values, standing in for numbers a PM would have logged each Friday.
    """
    tasks = task_frame()
    weeks = [pd.Timestamp(STATUS_DATE) - pd.Timedelta(weeks=k) for k in range(14, -1, -1)]
    now = metrics.enrich_tasks(tasks, weeks[-1])
    spi_end = now["ev"].sum() / now["pv"].sum()
    cpi_end = now["ev"].sum() / now["ac"].sum()
    rows, open_defects = [], 0
    n = len(weeks)
    for i, (w, (opened, closed)) in enumerate(zip(weeks, DEFECTS)):
        snap = metrics.enrich_tasks(tasks, w)
        pv = snap["pv"].sum()
        f = (i / (n - 1)) ** 2  # stays near plan early, bends toward today's index
        spi = 1.0 + (spi_end - 1.0) * f
        cpi = 1.02 + (cpi_end - 1.02) * f
        ev = now["ev"].sum() if i == n - 1 else pv * spi
        ac = now["ac"].sum() if i == n - 1 else ev / cpi
        work = tasks[~tasks["milestone"]]
        planned_done = int((work["baseline_finish"] <= w).sum())
        done = int(((work["finish"] <= w) & (work["pct_complete"] >= 1)).sum())
        open_defects += opened - closed
        rows.append((w.date(), round(pv, 2), round(ev, 2), round(ac, 2), planned_done, done, opened, closed, open_defects))
    return rows


def header(ws, cols: list[str], widths: list[int]) -> None:
    for j, (name, w) in enumerate(zip(cols, widths), start=1):
        c = ws.cell(row=1, column=j, value=name)
        c.font, c.fill = HEAD_FONT, HEAD_FILL
        c.alignment = Alignment(wrap_text=True, vertical="center")
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.row_dimensions[1].height = 32
    ws.freeze_panes = "C2"


def add_table(ws, name: str, ncols: int, nrows: int) -> None:
    ref = f"A1:{get_column_letter(ncols)}{nrows + 1}"
    tbl = Table(displayName=name, ref=ref)
    tbl.tableStyleInfo = TableStyleInfo(name="TableStyleLight9", showRowStripes=True)
    ws.add_table(tbl)


def build_settings(wb: Workbook) -> None:
    ws = wb.create_sheet("Settings")
    rows = [
        ("Setting", "Value", "Notes"),
        ("Project Name", PROJECT, ""),
        ("Status Date", STATUS_DATE, "Change this each week - every formula in the workbook follows it"),
        ("Sponsor", "Head of Product, Patient Monitoring", ""),
        ("Project Manager", "PMO", ""),
        ("Green threshold (SPI/CPI)", metrics.GREEN_THRESHOLD, "Index at or above this is Green"),
        ("Amber threshold (SPI/CPI)", metrics.AMBER_THRESHOLD, "Index at or above this is Amber, below is Red"),
        ("Behind-plan tolerance", metrics.BEHIND_TOLERANCE, "A task more than this many points behind plan is At Risk"),
    ]
    for r in rows:
        ws.append(r)
    for c in ws[1]:
        c.font, c.fill = HEAD_FONT, HEAD_FILL
    ws["B3"].number_format = "dd mmm yyyy"
    ws["B3"].fill = PatternFill("solid", fgColor="FFF1CC")
    ws["B3"].font = Font(bold=True)
    for cell in ("B6", "B7"):
        ws[cell].number_format = "0.00"
    ws["B8"].number_format = "0%"
    ws.column_dimensions["A"].width, ws.column_dimensions["B"].width, ws.column_dimensions["C"].width = 28, 44, 62
    for name, ref in {"StatusDate": "$B$3", "GreenAt": "$B$6", "AmberAt": "$B$7", "Tolerance": "$B$8"}.items():
        wb.defined_names[name] = DefinedName(name, attr_text=f"Settings!{ref}")


def build_tasks(wb: Workbook) -> int:
    ws = wb.create_sheet("Tasks")
    cols = ["ID", "Task", "Workstream", "Owner", "Baseline Start", "Baseline Finish", "Start", "Finish",
            "% Complete", "Budget (₹ lakh)", "Actual Cost (₹ lakh)", "Depends On", "Milestone",
            "Planned %", "Slip (days)", "Status", "PV (₹ lakh)", "EV (₹ lakh)"]
    header(ws, cols, [6, 36, 24, 13, 11, 11, 11, 11, 10, 10, 10, 11, 9, 9, 8, 12, 9, 9])
    for i, t in enumerate(TASKS, start=2):
        values = list(t[:4]) + [d(x) for x in t[4:8]] + list(t[8:])
        for j, v in enumerate(values, start=1):
            ws.cell(row=i, column=j, value=v)
        ws[f"N{i}"] = f"=MAX(0,MIN(1,(StatusDate-E{i}+1)/(F{i}-E{i}+1)))"
        ws[f"O{i}"] = f"=H{i}-F{i}"
        ws[f"P{i}"] = (f'=IF(I{i}>=1,"Complete",IF(H{i}<StatusDate,"Overdue",'
                       f'IF(I{i}<N{i}-Tolerance,"At Risk",'
                       f'IF(AND(G{i}>StatusDate,I{i}=0),"Not Started",'
                       f'IF(O{i}>0,"At Risk","On Track")))))')
        ws[f"Q{i}"] = f"=J{i}*N{i}"
        ws[f"R{i}"] = f"=J{i}*I{i}"
        for col in "EFGH":
            ws[f"{col}{i}"].number_format = "dd-mmm-yy"
        for col in "IN":
            ws[f"{col}{i}"].number_format = "0%"
        for col in "JKQR":
            ws[f"{col}{i}"].number_format = "0.00"
        if t[12] == "Y":
            ws[f"B{i}"].font = Font(bold=True)
    last = len(TASKS) + 1
    add_table(ws, "tblTasks", len(cols), len(TASKS))

    status = f"P2:P{last}"
    for text, color in (("Complete", GREEN), ("Overdue", RED), ("At Risk", AMBER)):
        ws.conditional_formatting.add(status, CellIsRule(operator="equal", formula=[f'"{text}"'], fill=SOFT[color]))
    ws.conditional_formatting.add(f"O2:O{last}", CellIsRule(operator="greaterThan", formula=["0"], font=Font(color=RED, bold=True)))
    ws.conditional_formatting.add(f"I2:I{last}", DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color="257DE0"))

    pct = DataValidation(type="decimal", operator="between", formula1="0", formula2="1", allow_blank=True)
    pct.error, pct.errorTitle = "Enter a value between 0% and 100%", "% Complete"
    ws_list = DataValidation(type="list", formula1='"' + ",".join(dict.fromkeys(t[2] for t in TASKS)) + '"')
    yn = DataValidation(type="list", formula1='"Y,N"')
    for dv, rng in ((pct, f"I2:I{last}"), (ws_list, f"C2:C{last}"), (yn, f"M2:M{last}")):
        ws.add_data_validation(dv)
        dv.add(rng)
    return last


def build_risks(wb: Workbook) -> int:
    ws = wb.create_sheet("Risks")
    cols = ["ID", "Risk", "Category", "Owner", "Probability (1-5)", "Impact (1-5)", "Mitigation",
            "Mitigation Due", "Status", "Trend", "Linked Task", "Score", "Rating", "Early Warning"]
    header(ws, cols, [6, 44, 13, 13, 11, 9, 54, 12, 11, 9, 9, 7, 9, 12])
    for i, r in enumerate(RISKS, start=2):
        values = list(r[:7]) + [d(r[7])] + list(r[8:])
        for j, v in enumerate(values, start=1):
            c = ws.cell(row=i, column=j, value=v)
            c.alignment = Alignment(wrap_text=j in (2, 7), vertical="top")
        ws[f"H{i}"].number_format = "dd-mmm-yy"
        ws[f"L{i}"] = f"=E{i}*F{i}"
        ws[f"M{i}"] = f'=IF(L{i}>=15,"High",IF(L{i}>=8,"Medium","Low"))'
        slipping = (f'COUNTIFS(Tasks!$A:$A,K{i},Tasks!$P:$P,"Overdue")'
                    f'+COUNTIFS(Tasks!$A:$A,K{i},Tasks!$P:$P,"At Risk")>0')
        ws[f"N{i}"] = (f'=IF(I{i}="Closed","",IF(OR(L{i}>=15,H{i}<StatusDate,'
                       f'AND(I{i}="Open",H{i}<=StatusDate+14),J{i}="Rising",{slipping}),"Yes",""))')
    last = len(RISKS) + 1
    add_table(ws, "tblRisks", len(cols), len(RISKS))
    for text, color in (("High", RED), ("Medium", AMBER), ("Low", GREEN)):
        ws.conditional_formatting.add(f"M2:M{last}", CellIsRule(operator="equal", formula=[f'"{text}"'], fill=SOFT[color]))
    ws.conditional_formatting.add(f"N2:N{last}", CellIsRule(operator="equal", formula=['"Yes"'], font=Font(bold=True, color=RED)))
    ws.conditional_formatting.add(
        f"H2:H{last}", FormulaRule(formula=[f'AND($I2<>"Closed",H2<StatusDate)'], font=Font(bold=True, color=RED))
    )
    one_five = DataValidation(type="whole", operator="between", formula1="1", formula2="5")
    status = DataValidation(type="list", formula1='"Open,Mitigating,Closed"')
    trend = DataValidation(type="list", formula1='"Rising,Stable,Falling"')
    for dv, rng in ((one_five, f"E2:F{last}"), (status, f"I2:I{last}"), (trend, f"J2:J{last}")):
        ws.add_data_validation(dv)
        dv.add(rng)
    return last


def build_kpis(wb: Workbook) -> int:
    ws = wb.create_sheet("KPI_History")
    cols = ["Week Ending", "PV (₹ lakh)", "EV (₹ lakh)", "AC (₹ lakh)", "Tasks Planned Done", "Tasks Actually Done",
            "Defects Opened", "Defects Closed", "Open Defects", "SPI", "CPI"]
    header(ws, cols, [12, 10, 10, 10, 11, 11, 10, 10, 10, 8, 8])
    ws.freeze_panes = "B2"
    rows = kpi_history()
    for i, row in enumerate(rows, start=2):
        for j, v in enumerate(row, start=1):
            ws.cell(row=i, column=j, value=v)
        ws[f"A{i}"].number_format = "dd-mmm-yy"
        ws[f"J{i}"] = f"=IF(B{i}=0,\"\",C{i}/B{i})"
        ws[f"K{i}"] = f"=IF(D{i}=0,\"\",C{i}/D{i})"
        for col in "BCDJK":
            ws[f"{col}{i}"].number_format = "0.00"
    last = len(rows) + 1
    add_table(ws, "tblKPI", len(cols), len(rows))
    return last


def build_dashboard(wb: Workbook, t_last: int, r_last: int, k_last: int) -> None:
    ws = wb["Dashboard"]
    ws.sheet_view.showGridLines = False
    for col, w in zip("ABCDEFGHIJKLMN", [26, 11, 11, 11, 11, 11, 11, 11, 11, 11, 11, 11, 11, 4]):
        ws.column_dimensions[col].width = w

    T = lambda c: f"Tasks!${c}$2:${c}${t_last}"  # noqa: E731
    R = lambda c: f"Risks!${c}$2:${c}${r_last}"  # noqa: E731

    ws["A1"] = "=Settings!B2"
    ws["A1"].font = Font(bold=True, size=18, color=NAVY)
    ws["A2"] = '="Status as of "&TEXT(StatusDate,"dd mmm yyyy")&"  |  change the date on the Settings sheet"'
    ws["A2"].font = Font(color="666666")

    # KPI tiles: label row 4, value row 5
    tiles = [
        ("% Complete", f"=SUM({T('R')})/SUM({T('J')})", "0%"),
        ("% Planned", f"=SUM({T('Q')})/SUM({T('J')})", "0%"),
        ("SPI", f"=SUM({T('R')})/SUM({T('Q')})", "0.00"),
        ("CPI", f"=SUM({T('R')})/SUM({T('K')})", "0.00"),
        ("Overdue", f'=COUNTIF({T("P")},"Overdue")', "0"),
        ("At Risk", f'=COUNTIF({T("P")},"At Risk")', "0"),
        ("High Risks", f'=COUNTIFS({R("M")},"High",{R("I")},"<>Closed")', "0"),
        ("Early Warnings", f'=COUNTIF({R("N")},"Yes")', "0"),
        ("EAC (₹ lakh)", f"=SUM({T('J')})/E5", "0.0"),
        ("Finish Slip (d)", f"=MAX({T('H')})-MAX({T('F')})", "0"),
    ]
    ws["A4"], ws["A5"] = "Key indicators", "Overall RAG"
    ws["A4"].font = ws["A5"].font = Font(bold=True)
    for j, (label, formula, fmt) in enumerate(tiles, start=2):
        lab = ws.cell(row=4, column=j, value=label)
        lab.font, lab.alignment = Font(bold=True, color="666666", size=9), Alignment(horizontal="center", wrap_text=True)
        val = ws.cell(row=5, column=j, value=formula)
        val.font, val.alignment, val.number_format = Font(bold=True, size=14), Alignment(horizontal="center"), fmt
        lab.border = val.border = BOX
    ws.row_dimensions[4].height = 28
    # Overall RAG in A6 - same rules as pulse.metrics / pulse.risks
    ms_overdue = f'COUNTIFS({T("M")},"Y",{T("P")},"Overdue")'
    ms_late10 = f'COUNTIFS({T("M")},"Y",{T("O")},">10",{T("P")},"<>Complete")'
    ms_late = f'COUNTIFS({T("M")},"Y",{T("O")},">0",{T("P")},"<>Complete")'
    high_overdue = f'COUNTIFS({R("M")},"High",{R("I")},"<>Closed",{R("H")},"<"&StatusDate)'
    ws["A6"] = (f'=IF(OR(D5<AmberAt,E5<AmberAt,{ms_overdue}>0,{ms_late10}>0,{high_overdue}>0),"Red",'
                f'IF(OR(D5<GreenAt,E5<GreenAt,{ms_late}>0,H5>0),"Amber","Green"))')
    ws["A6"].font = Font(bold=True, size=16)
    ws["A6"].alignment = Alignment(horizontal="center")
    for text, color in (("Green", GREEN), ("Amber", AMBER), ("Red", RED)):
        ws.conditional_formatting.add("A6", CellIsRule(operator="equal", formula=[f'"{text}"'], fill=FILL[color]))
    for col in "DE":  # colour SPI / CPI tiles
        rng = f"{col}5"
        ws.conditional_formatting.add(rng, CellIsRule(operator="lessThan", formula=["AmberAt"], fill=SOFT[RED]))
        ws.conditional_formatting.add(rng, CellIsRule(operator="lessThan", formula=["GreenAt"], fill=SOFT[AMBER]))
        ws.conditional_formatting.add(rng, CellIsRule(operator="greaterThanOrEqual", formula=["GreenAt"], fill=SOFT[GREEN]))

    # Workstream table
    top = 8
    ws.cell(row=top, column=1, value="Workstream summary").font = Font(bold=True, size=12, color=NAVY)
    heads = ["Workstream", "Tasks", "Complete", "Overdue", "At Risk", "Budget", "PV", "EV", "AC", "% Complete", "SPI", "CPI", "RAG"]
    for j, h in enumerate(heads, start=1):
        c = ws.cell(row=top + 1, column=j, value=h)
        c.font, c.fill, c.border = HEAD_FONT, HEAD_FILL, BOX
    streams = list(dict.fromkeys(t[2] for t in TASKS))
    for i, name in enumerate(streams, start=top + 2):
        a = f"$A{i}"
        work = f'{T("C")},{a},{T("M")},"N"'
        f = {
            "B": f"=COUNTIFS({work})",
            "C": f'=COUNTIFS({work},{T("P")},"Complete")',
            "D": f'=COUNTIFS({work},{T("P")},"Overdue")',
            "E": f'=COUNTIFS({work},{T("P")},"At Risk")',
            "F": f"=SUMIFS({T('J')},{T('C')},{a})",
            "G": f"=SUMIFS({T('Q')},{T('C')},{a})",
            "H": f"=SUMIFS({T('R')},{T('C')},{a})",
            "I": f"=SUMIFS({T('K')},{T('C')},{a})",
            "J": f"=IF(F{i}=0,0,H{i}/F{i})",
            "K": f'=IF(G{i}=0,"",H{i}/G{i})',
            "L": f'=IF(I{i}=0,"",H{i}/I{i})',
            "M": (f'=IF(OR(AND(ISNUMBER(K{i}),K{i}<AmberAt),AND(ISNUMBER(L{i}),L{i}<AmberAt)),"Red",'
                  f'IF(OR(AND(ISNUMBER(K{i}),K{i}<GreenAt),AND(ISNUMBER(L{i}),L{i}<GreenAt),D{i}>0),"Amber","Green"))'),
        }
        ws.cell(row=i, column=1, value=name).border = BOX
        for col, formula in f.items():
            c = ws[f"{col}{i}"]
            c.value, c.border = formula, BOX
            c.number_format = {"J": "0%", "K": "0.00", "L": "0.00"}.get(col, "0.0" if col in "FGHI" else "0")
    ws_last = top + 1 + len(streams)
    for text, color in (("Green", GREEN), ("Amber", AMBER), ("Red", RED)):
        ws.conditional_formatting.add(f"M{top + 2}:M{ws_last}", CellIsRule(operator="equal", formula=[f'"{text}"'], fill=SOFT[color]))
    ws.conditional_formatting.add(
        f"J{top + 2}:J{ws_last}", DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color="257DE0")
    )

    # Risk heat map (open risks), impact rows 5..1, probability columns 1..5
    hm_top = ws_last + 3
    ws.cell(row=hm_top, column=1, value="Risk heat map (open risks)").font = Font(bold=True, size=12, color=NAVY)
    ws.cell(row=hm_top + 1, column=1, value="Impact ↓ / Probability →").font = Font(italic=True, color="666666")
    for p in range(1, 6):
        c = ws.cell(row=hm_top + 1, column=1 + p, value=p)
        c.font, c.alignment = Font(bold=True), Alignment(horizontal="center")
    for k, impact in enumerate(range(5, 0, -1)):
        r = hm_top + 2 + k
        ws.cell(row=r, column=1, value=impact).alignment = Alignment(horizontal="right")
        ws.cell(row=r, column=1).font = Font(bold=True)
        for p in range(1, 6):
            score = p * impact
            zone = RED if score >= 15 else AMBER if score >= 8 else GREEN
            c = ws.cell(row=r, column=1 + p)
            c.value = f'=COUNTIFS({R("E")},{p},{R("F")},{impact},{R("I")},"<>Closed")'
            c.fill, c.border = SOFT[zone], BOX
            c.alignment, c.font = Alignment(horizontal="center", vertical="center"), Font(bold=True, size=12)
            c.number_format = '0;-0;""'
            ws.row_dimensions[r].height = 24

    # Charts
    k = wb["KPI_History"]
    dates = Reference(k, min_col=1, min_row=2, max_row=k_last)

    idx = LineChart()
    idx.title, idx.y_axis.title, idx.height, idx.width = "SPI and CPI by week", "Index", 7.5, 16
    idx.add_data(Reference(k, min_col=10, max_col=11, min_row=1, max_row=k_last), titles_from_data=True)
    idx.set_categories(dates)
    idx.y_axis.scaling.min, idx.y_axis.scaling.max = 0.7, 1.1
    idx.x_axis.number_format = "dd-mmm"
    for s, color in zip(idx.series, ("257DE0", "F47230")):
        s.graphicalProperties.line.solidFill, s.graphicalProperties.line.width, s.smooth = color, 22000, False
    ws.add_chart(idx, f"H{hm_top}")

    ev = LineChart()
    ev.title, ev.y_axis.title, ev.height, ev.width = "Earned value S-curve (₹ lakh)", "₹ lakh", 7.5, 16
    ev.add_data(Reference(k, min_col=2, max_col=4, min_row=1, max_row=k_last), titles_from_data=True)
    ev.set_categories(dates)
    ev.x_axis.number_format = "dd-mmm"
    for s, color in zip(ev.series, ("8C8C8C", "257DE0", "F47230")):
        s.graphicalProperties.line.solidFill, s.graphicalProperties.line.width, s.smooth = color, 22000, False
    ws.add_chart(ev, f"H{hm_top + 16}")

    bar = BarChart()
    bar.type, bar.title, bar.height, bar.width = "bar", "% complete by workstream", 7.5, 13
    bar.add_data(Reference(ws, min_col=10, min_row=top + 1, max_row=ws_last), titles_from_data=True)
    bar.set_categories(Reference(ws, min_col=1, min_row=top + 2, max_row=ws_last))
    bar.y_axis.scaling.min, bar.y_axis.scaling.max, bar.y_axis.number_format = 0, 1, "0%"
    bar.legend = None
    bar.series[0].graphicalProperties.solidFill = "257DE0"
    ws.add_chart(bar, f"A{hm_top + 9}")

    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def main() -> Path:
    wb = Workbook()
    wb.active.title = "Dashboard"
    build_settings(wb)
    t_last = build_tasks(wb)
    r_last = build_risks(wb)
    k_last = build_kpis(wb)
    build_dashboard(wb, t_last, r_last, k_last)
    wb.calculation.fullCalcOnLoad = True
    OUT.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT)
    return OUT


if __name__ == "__main__":
    print(f"Wrote {main()}")
