import pandas as pd

from pulse import metrics, risks
from tests.conftest import make_task


def register(**overrides):
    row = dict(id="R1", risk="r", category="c", owner="o", probability=2, impact=2, mitigation="m",
               mitigation_due=pd.Timestamp("2027-02-01"), status="Open", trend="Stable", linked_task="")
    row.update(overrides)
    return pd.DataFrame([row])


def assess(as_of, tasks=None, **overrides):
    tasks = tasks if tasks is not None else metrics.enrich_tasks(pd.DataFrame([make_task()]), as_of)
    return risks.assess_risks(register(**overrides), tasks, as_of).iloc[0]


def test_score_and_rating(as_of):
    r = assess(as_of, probability=3, impact=5)
    assert (r["score"], r["rating"]) == (15, "High")
    assert risks.rating(8) == "Medium" and risks.rating(6) == "Low"


def test_quiet_risk_has_no_warning(as_of):
    assert assess(as_of)["flags"] == []


def test_warning_flags(as_of):
    assert "Mitigation overdue" in assess(as_of, mitigation_due=pd.Timestamp("2026-12-01"))["flags"]
    assert "Mitigation due soon" in assess(as_of, mitigation_due=pd.Timestamp("2026-12-20"))["flags"]
    assert "Rising trend" in assess(as_of, trend="Rising")["flags"]
    # due soon only matters while nobody has started on the mitigation
    assert assess(as_of, mitigation_due=pd.Timestamp("2026-12-20"), status="Mitigating")["flags"] == []


def test_linked_task_slipping(as_of):
    tasks = metrics.enrich_tasks(pd.DataFrame([make_task("T9", bf="2026-12-05", f="2026-12-08", pct=0.5)]), as_of)
    assert "Linked task T9 slipping" in assess(as_of, tasks=tasks, linked_task="T9")["flags"]


def test_closed_risks_never_warn(as_of):
    assert assess(as_of, probability=5, impact=5, status="Closed", trend="Rising")["flags"] == []


def test_risk_rag(as_of):
    tasks = metrics.enrich_tasks(pd.DataFrame([make_task()]), as_of)
    high = risks.assess_risks(register(probability=4, impact=4), tasks, as_of)
    overdue = risks.assess_risks(register(probability=4, impact=4, mitigation_due=pd.Timestamp("2026-12-01")), tasks, as_of)
    assert risks.risk_rag(high) == "Amber"
    assert risks.risk_rag(overdue) == "Red"
