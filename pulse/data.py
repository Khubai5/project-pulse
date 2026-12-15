"""Load and validate a project workbook.

The workbook is the single source of truth a PM keeps up to date each week.
It needs four sheets:

* ``Settings``  - key/value pairs (project name, status date, sponsor, ...)
* ``Tasks``     - the project plan: baseline vs forecast dates, % complete, cost
* ``Risks``     - the risk register
* ``KPI_History`` - one row per week, logged at each status update

Formula columns that Excel adds (Status, Planned %, Score, ...) are ignored
here: the app recomputes everything from the input columns so the numbers can
never drift from the rules in :mod:`pulse.metrics` and :mod:`pulse.risks`.
"""
from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import BinaryIO

import pandas as pd

TASK_COLUMNS = {
    "ID": "id",
    "Task": "task",
    "Workstream": "workstream",
    "Owner": "owner",
    "Baseline Start": "baseline_start",
    "Baseline Finish": "baseline_finish",
    "Start": "start",
    "Finish": "finish",
    "% Complete": "pct_complete",
    "Budget (₹ lakh)": "budget",
    "Actual Cost (₹ lakh)": "actual_cost",
    "Depends On": "depends_on",
    "Milestone": "milestone",
}

RISK_COLUMNS = {
    "ID": "id",
    "Risk": "risk",
    "Category": "category",
    "Owner": "owner",
    "Probability (1-5)": "probability",
    "Impact (1-5)": "impact",
    "Mitigation": "mitigation",
    "Mitigation Due": "mitigation_due",
    "Status": "status",
    "Trend": "trend",
    "Linked Task": "linked_task",
}

KPI_COLUMNS = {
    "Week Ending": "week_ending",
    "PV (₹ lakh)": "pv",
    "EV (₹ lakh)": "ev",
    "AC (₹ lakh)": "ac",
    "Tasks Planned Done": "tasks_planned",
    "Tasks Actually Done": "tasks_done",
    "Defects Opened": "defects_opened",
    "Defects Closed": "defects_closed",
    "Open Defects": "open_defects",
}


class WorkbookError(ValueError):
    """Raised when the workbook is missing sheets or columns."""


@dataclass
class Project:
    name: str
    status_date: pd.Timestamp
    tasks: pd.DataFrame
    risks: pd.DataFrame
    kpis: pd.DataFrame
    settings: dict = field(default_factory=dict)


def _select(df: pd.DataFrame, mapping: dict[str, str], sheet: str) -> pd.DataFrame:
    missing = [c for c in mapping if c not in df.columns]
    if missing:
        raise WorkbookError(f"Sheet '{sheet}' is missing column(s): {', '.join(missing)}")
    out = df[list(mapping)].rename(columns=mapping)
    # Drop fully empty rows (Excel tables often carry blank rows at the end).
    return out.dropna(how="all").reset_index(drop=True)


def load_project(source: str | Path | BinaryIO) -> Project:
    """Read a project workbook from a path or an uploaded file object."""
    try:
        sheets = pd.read_excel(source, sheet_name=None)
    except Exception as exc:  # pragma: no cover - pandas raises many types
        raise WorkbookError(f"Could not read workbook: {exc}") from exc

    for required in ("Settings", "Tasks", "Risks", "KPI_History"):
        if required not in sheets:
            raise WorkbookError(f"Workbook needs a '{required}' sheet")

    settings_df = sheets["Settings"].dropna(how="all")
    settings = dict(zip(settings_df.iloc[:, 0].astype(str), settings_df.iloc[:, 1]))

    tasks = _select(sheets["Tasks"], TASK_COLUMNS, "Tasks")
    for col in ("baseline_start", "baseline_finish", "start", "finish"):
        tasks[col] = pd.to_datetime(tasks[col])
    tasks["pct_complete"] = pd.to_numeric(tasks["pct_complete"]).fillna(0.0)
    # Accept 0-100 as well as 0-1 for % complete.
    if tasks["pct_complete"].max() > 1:
        tasks["pct_complete"] = tasks["pct_complete"] / 100
    tasks["budget"] = pd.to_numeric(tasks["budget"]).fillna(0.0)
    tasks["actual_cost"] = pd.to_numeric(tasks["actual_cost"]).fillna(0.0)
    tasks["depends_on"] = tasks["depends_on"].fillna("").astype(str)
    tasks["milestone"] = tasks["milestone"].astype(str).str.upper().str.startswith("Y")

    bad = tasks[tasks["finish"] < tasks["start"]]
    if not bad.empty:
        raise WorkbookError(f"Finish before Start for task(s): {', '.join(bad['id'])}")

    risks = _select(sheets["Risks"], RISK_COLUMNS, "Risks")
    risks["mitigation_due"] = pd.to_datetime(risks["mitigation_due"])
    risks["probability"] = pd.to_numeric(risks["probability"]).astype(int)
    risks["impact"] = pd.to_numeric(risks["impact"]).astype(int)
    risks["linked_task"] = risks["linked_task"].fillna("").astype(str)
    risks["trend"] = risks["trend"].fillna("Stable").astype(str)

    kpis = _select(sheets["KPI_History"], KPI_COLUMNS, "KPI_History")
    kpis["week_ending"] = pd.to_datetime(kpis["week_ending"])
    kpis = kpis.sort_values("week_ending").reset_index(drop=True)

    status_date = pd.Timestamp(settings.get("Status Date", pd.Timestamp.today().normalize()))
    return Project(
        name=str(settings.get("Project Name", "Untitled project")),
        status_date=status_date.normalize(),
        tasks=tasks,
        risks=risks,
        kpis=kpis,
        settings=settings,
    )
