import pandas as pd
import pytest

from pulse import metrics
from tests.conftest import make_task


def enrich(rows, as_of):
    return metrics.enrich_tasks(pd.DataFrame(rows), as_of)


def test_planned_pct_is_inclusive_and_clipped(as_of):
    t = enrich([
        make_task("A", "2026-12-02", "2026-12-21"),   # day 10 of 20
        make_task("B", "2026-12-20", "2026-12-30"),   # not started yet
        make_task("C", "2026-11-01", "2026-11-30"),   # baseline finished
        make_task("M", "2026-12-11", "2026-12-11", milestone=True),  # milestone today
    ], as_of)
    assert t["planned_pct"].tolist() == pytest.approx([0.5, 0.0, 1.0, 1.0])


@pytest.mark.parametrize(
    "kwargs, expected",
    [
        (dict(pct=1.0, f="2026-12-01", bf="2026-12-01"), "Complete"),
        (dict(pct=0.5, bf="2026-12-05", f="2026-12-08"), "Overdue"),
        (dict(pct=0.1, bs="2026-12-02", bf="2026-12-21"), "At Risk"),       # 10% done vs 50% planned
        (dict(pct=0.45, bs="2026-12-02", bf="2026-12-21"), "On Track"),     # within tolerance
        (dict(pct=0.5, bs="2026-12-02", bf="2026-12-21", f="2026-12-28"), "At Risk"),  # forecast slip
        (dict(pct=0.0, bs="2026-12-20", bf="2026-12-30", f="2027-01-05"), "Not Started"),  # future, slip shown separately
    ],
)
def test_task_status(kwargs, expected, as_of):
    assert enrich([make_task(**kwargs)], as_of)["status"].iloc[0] == expected


def test_earned_value_and_indices(as_of):
    t = enrich([
        make_task("A", "2026-12-02", "2026-12-21", pct=0.4, budget=10, ac=5),  # PV 5, EV 4
        make_task("B", "2026-11-01", "2026-11-30", pct=1.0, budget=6, ac=6),   # PV 6, EV 6
    ], as_of)
    s = metrics.summarise(t, as_of)
    assert (s.pv, s.ev, s.ac) == pytest.approx((11, 10, 11))
    assert s.spi == pytest.approx(10 / 11)
    assert s.cpi == pytest.approx(10 / 11)
    assert s.eac == pytest.approx(16 / (10 / 11))
    assert s.schedule_rag == "Amber"


@pytest.mark.parametrize("value, expected", [(1.02, "Green"), (0.95, "Green"), (0.9, "Amber"), (0.85, "Amber"), (0.8, "Red")])
def test_rag_thresholds(value, expected):
    assert metrics.rag(value) == expected


def test_milestone_rag(as_of):
    late = enrich([make_task("M", "2027-01-10", "2027-01-10", f="2027-01-25", milestone=True)], as_of)
    slight = enrich([make_task("M", "2027-01-10", "2027-01-10", f="2027-01-13", milestone=True)], as_of)
    assert metrics.milestone_rag(late) == "Red"
    assert metrics.milestone_rag(slight) == "Amber"


def test_overall_rag_takes_the_worst(as_of):
    t = enrich([make_task("A", "2026-11-01", "2026-11-30", pct=1.0, budget=5, ac=5)], as_of)
    assert metrics.summarise(t, as_of).overall_rag == "Green"
    assert metrics.summarise(t, as_of, risk_rag="Red").overall_rag == "Red"


def test_workstream_summary_excludes_milestones(as_of):
    t = enrich([
        make_task("A", workstream="FW", pct=0.5, ac=5),
        make_task("M", "2026-12-20", "2026-12-20", milestone=True, workstream="FW"),
    ], as_of)
    ws = metrics.workstream_summary(t)
    assert ws.loc[0, "Tasks"] == 1
