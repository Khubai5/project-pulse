"""Risk register scoring and early-warning flags.

Score = Probability x Impact on a 5x5 matrix.
High >= 15, Medium >= 8, Low otherwise.

An early warning is raised for an open risk when any of these hold:

* High exposure      - score is 15 or more
* Mitigation overdue - the mitigation due date has passed
* Mitigation due soon - due within the next 14 days and still "Open"
  (nobody has started on it yet)
* Linked task slipping - the task the risk is attached to is Overdue or At Risk
* Rising trend       - the owner marked the risk as getting worse
"""
from __future__ import annotations

import pandas as pd

HIGH, MEDIUM = 15, 8
DUE_SOON_DAYS = 14


def rating(score: int) -> str:
    if score >= HIGH:
        return "High"
    if score >= MEDIUM:
        return "Medium"
    return "Low"


def assess_risks(risks: pd.DataFrame, tasks: pd.DataFrame, as_of: pd.Timestamp) -> pd.DataFrame:
    """Return the register with score, rating and early-warning flags added.

    ``tasks`` must already be enriched (have a ``status`` column).
    """
    r = risks.copy()
    r["score"] = r["probability"] * r["impact"]
    r["rating"] = r["score"].map(rating)
    task_status = dict(zip(tasks["id"], tasks["status"]))

    def flags(row: pd.Series) -> list[str]:
        if row["status"] == "Closed":
            return []
        out = []
        if row["score"] >= HIGH:
            out.append("High exposure")
        due = row["mitigation_due"]
        if pd.notna(due) and due < as_of:
            out.append("Mitigation overdue")
        elif (
            pd.notna(due)
            and row["status"] == "Open"
            and due <= as_of + pd.Timedelta(days=DUE_SOON_DAYS)
        ):
            out.append("Mitigation due soon")
        if task_status.get(row["linked_task"]) in ("Overdue", "At Risk"):
            out.append(f"Linked task {row['linked_task']} slipping")
        if row["trend"].lower() == "rising":
            out.append("Rising trend")
        return out

    r["flags"] = r.apply(flags, axis=1)
    r["early_warning"] = r["flags"].map(bool)
    return r.sort_values(["early_warning", "score"], ascending=False).reset_index(drop=True)


def risk_rag(assessed: pd.DataFrame) -> str:
    """Red if a High risk has its mitigation overdue, Amber if any High risk is open."""
    open_high = assessed[(assessed["status"] != "Closed") & (assessed["rating"] == "High")]
    if open_high.empty:
        return "Green"
    if open_high["flags"].map(lambda f: "Mitigation overdue" in f).any():
        return "Red"
    return "Amber"


def heatmap_counts(assessed: pd.DataFrame) -> pd.DataFrame:
    """5x5 grid (impact rows 5..1, probability cols 1..5) of open-risk IDs."""
    open_ = assessed[assessed["status"] != "Closed"]
    grid = pd.DataFrame("", index=range(5, 0, -1), columns=range(1, 6))
    for _, row in open_.iterrows():
        cell = grid.at[row["impact"], row["probability"]]
        grid.at[row["impact"], row["probability"]] = (cell + " " + row["id"]).strip()
    return grid
