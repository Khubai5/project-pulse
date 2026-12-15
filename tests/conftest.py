import sys
from pathlib import Path

import pandas as pd
import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

AS_OF = pd.Timestamp("2026-12-11")


def make_task(id="T1", bs="2026-12-01", bf="2026-12-20", s=None, f=None, pct=0.0, budget=10.0, ac=0.0,
              milestone=False, workstream="WS"):
    return dict(id=id, task=f"Task {id}", workstream=workstream, owner="X",
                baseline_start=pd.Timestamp(bs), baseline_finish=pd.Timestamp(bf),
                start=pd.Timestamp(s or bs), finish=pd.Timestamp(f or bf),
                pct_complete=pct, budget=budget, actual_cost=ac, depends_on="", milestone=milestone)


@pytest.fixture
def as_of():
    return AS_OF


@pytest.fixture
def sample_path():
    return ROOT / "data" / "sample_project.xlsx"
