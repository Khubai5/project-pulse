"""Generate the weekly status report from a project workbook.

Usage:
    python scripts/generate_report.py                         # sample workbook, its status date
    python scripts/generate_report.py path/to/project.xlsx --as-of 2026-12-18 --out reports/

Built to run unattended (cron, Windows Task Scheduler or the GitHub Actions
workflow in .github/workflows/weekly-report.yml), so the PM gets the Excel and
PDF report every Friday without opening the dashboard.
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from pulse import report  # noqa: E402
from pulse.data import load_project  # noqa: E402


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("workbook", nargs="?", default=str(ROOT / "data" / "sample_project.xlsx"))
    ap.add_argument("--as-of", help="status date (YYYY-MM-DD); defaults to the workbook's Status Date")
    ap.add_argument("--out", default=str(ROOT / "reports"), help="output folder")
    args = ap.parse_args(argv)

    project = load_project(args.workbook)
    rep = report.build_report(project, args.as_of)
    for path in report.save(rep, args.out):
        print(f"wrote {path}")
    print(rep.headline)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
