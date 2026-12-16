"""Schedule, cost and RAG calculations.

Rules are kept deliberately simple and explicit so they can be explained in a
status meeting (and so the Excel workbook can reproduce them with formulas):

* **Planned %** - share of the baseline duration that has elapsed on the
  status date (inclusive of start and finish day).
* **Earned value** - PV = budget x planned %, EV = budget x actual % complete,
  AC = actual cost logged. SPI = EV / PV, CPI = EV / AC.
* **Task status** - checked in this order: Complete; Overdue (forecast
  finish has passed but not done); At Risk (more than 10 points behind
  plan); Not Started (future start, nothing done yet); At Risk (in progress
  and forecast finish later than baseline); otherwise On Track.
* **RAG** - Green when the index is >= 0.95, Amber when >= 0.85, else Red.
"""
from __future__ import annotations

from dataclasses import dataclass

import numpy as np
import pandas as pd

GREEN_THRESHOLD = 0.95
AMBER_THRESHOLD = 0.85
BEHIND_TOLERANCE = 0.10  # 10 percentage points behind plan => At Risk

RAG_ORDER = {"Green": 0, "Amber": 1, "Red": 2}


def planned_pct(baseline_start: pd.Series, baseline_finish: pd.Series, as_of: pd.Timestamp) -> pd.Series:
    """Share of baseline duration elapsed on ``as_of`` (0..1, inclusive days)."""
    duration = (baseline_finish - baseline_start).dt.days + 1
    elapsed = (as_of - baseline_start).dt.days + 1
    return (elapsed / duration).clip(lower=0, upper=1)


def task_status(row: pd.Series, as_of: pd.Timestamp) -> str:
    if row["pct_complete"] >= 1:
        return "Complete"
    if row["finish"] < as_of:
        return "Overdue"
    if row["pct_complete"] < row["planned_pct"] - BEHIND_TOLERANCE:
        return "At Risk"
    if row["start"] > as_of and row["pct_complete"] == 0:
        return "Not Started"
    if row["slip_days"] > 0:
        return "At Risk"
    return "On Track"


def enrich_tasks(tasks: pd.DataFrame, as_of: pd.Timestamp) -> pd.DataFrame:
    """Add planned %, slip, status and earned-value columns to the task list."""
    t = tasks.copy()
    t["planned_pct"] = planned_pct(t["baseline_start"], t["baseline_finish"], as_of)
    t["slip_days"] = (t["finish"] - t["baseline_finish"]).dt.days
    t["status"] = t.apply(task_status, axis=1, as_of=as_of)
    t["pv"] = t["budget"] * t["planned_pct"]
    t["ev"] = t["budget"] * t["pct_complete"]
    t["ac"] = t["actual_cost"]
    return t


def rag(index: float) -> str:
    if index is None or np.isnan(index):
        return "Green"
    if index >= GREEN_THRESHOLD:
        return "Green"
    if index >= AMBER_THRESHOLD:
        return "Amber"
    return "Red"


def worst(*ratings: str) -> str:
    return max(ratings, key=lambda r: RAG_ORDER[r])


def _safe_div(a: float, b: float) -> float:
    return float(a / b) if b else float("nan")


@dataclass
class Summary:
    as_of: pd.Timestamp
    bac: float
    pv: float
    ev: float
    ac: float
    spi: float
    cpi: float
    eac: float
    pct_complete: float
    planned_pct: float
    tasks_total: int
    tasks_complete: int
    tasks_overdue: int
    tasks_at_risk: int
    baseline_finish: pd.Timestamp
    forecast_finish: pd.Timestamp
    schedule_rag: str
    cost_rag: str
    milestone_rag: str
    overall_rag: str

    @property
    def finish_slip_days(self) -> int:
        return int((self.forecast_finish - self.baseline_finish).days)


def milestone_rag(tasks: pd.DataFrame) -> str:
    """Red if a milestone is overdue or slips > 10 days, Amber if any slips."""
    ms = tasks[tasks["milestone"] & (tasks["status"] != "Complete")]
    if ms.empty:
        return "Green"
    if (ms["status"] == "Overdue").any() or (ms["slip_days"] > 10).any():
        return "Red"
    if (ms["slip_days"] > 0).any():
        return "Amber"
    return "Green"


def summarise(tasks: pd.DataFrame, as_of: pd.Timestamp, risk_rag: str = "Green") -> Summary:
    """Project-level KPIs from an enriched task list."""
    bac, pv, ev, ac = (float(tasks[c].sum()) for c in ("budget", "pv", "ev", "ac"))
    spi, cpi = _safe_div(ev, pv), _safe_div(ev, ac)
    s_rag, c_rag, m_rag = rag(spi), rag(cpi), milestone_rag(tasks)
    return Summary(
        as_of=as_of,
        bac=bac,
        pv=pv,
        ev=ev,
        ac=ac,
        spi=spi,
        cpi=cpi,
        eac=_safe_div(bac, cpi) if cpi == cpi else bac,
        pct_complete=_safe_div(ev, bac),
        planned_pct=_safe_div(pv, bac),
        tasks_total=int((~tasks["milestone"]).sum()),
        tasks_complete=int(((tasks["status"] == "Complete") & ~tasks["milestone"]).sum()),
        tasks_overdue=int((tasks["status"] == "Overdue").sum()),
        tasks_at_risk=int((tasks["status"] == "At Risk").sum()),
        baseline_finish=tasks["baseline_finish"].max(),
        forecast_finish=tasks["finish"].max(),
        schedule_rag=s_rag,
        cost_rag=c_rag,
        milestone_rag=m_rag,
        overall_rag=worst(s_rag, c_rag, m_rag, risk_rag),
    )


def workstream_summary(tasks: pd.DataFrame) -> pd.DataFrame:
    """One row per workstream with EVM indices and a RAG rating."""
    work = tasks[~tasks["milestone"]].assign(
        _complete=lambda d: (d["status"] == "Complete").astype(int),
        _overdue=lambda d: (d["status"] == "Overdue").astype(int),
        _at_risk=lambda d: (d["status"] == "At Risk").astype(int),
    )
    g = work.groupby("workstream", sort=False)
    out = pd.DataFrame(
        {
            "Tasks": g.size(),
            "Complete": g["_complete"].sum(),
            "Overdue": g["_overdue"].sum(),
            "At Risk": g["_at_risk"].sum(),
            "Budget": g["budget"].sum(),
            "PV": g["pv"].sum(),
            "EV": g["ev"].sum(),
            "AC": g["ac"].sum(),
        }
    )
    out["% Complete"] = out["EV"] / out["Budget"]
    out["SPI"] = out["EV"] / out["PV"].where(out["PV"] > 0)
    out["CPI"] = out["EV"] / out["AC"].where(out["AC"] > 0)
    out["RAG"] = [
        worst(rag(s), rag(c), "Amber" if o > 0 else "Green")
        for s, c, o in zip(out["SPI"], out["CPI"], out["Overdue"])
    ]
    return out.reset_index().rename(columns={"workstream": "Workstream"})


def upcoming(tasks: pd.DataFrame, as_of: pd.Timestamp, days: int = 14) -> pd.DataFrame:
    """Open tasks that start or are due within the next ``days`` days."""
    horizon = as_of + pd.Timedelta(days=days)
    open_ = tasks[tasks["status"] != "Complete"]
    mask = open_["start"].between(as_of, horizon) | open_["finish"].between(as_of, horizon)
    return open_[mask].sort_values("finish")


def recently_completed(tasks: pd.DataFrame, as_of: pd.Timestamp, days: int = 14) -> pd.DataFrame:
    """Tasks completed with a finish date in the last ``days`` days."""
    since = as_of - pd.Timedelta(days=days)
    done = tasks[(tasks["status"] == "Complete") & (tasks["finish"] > since) & (tasks["finish"] <= as_of)]
    return done.sort_values("finish")
