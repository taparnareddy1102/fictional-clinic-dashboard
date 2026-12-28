"""
TASK-HPDA-04 — Rebuild everything end-to-end.

Run from the project root:   python source/run_all.py
Steps: 1) analyse (cleaned CSVs + KPI/department outputs)
       2) build Excel workbook   3) build PDF + PNG preview   4) run tests
Requires: pandas, openpyxl, matplotlib, reportlab  (see requirements.txt)
"""
from __future__ import annotations

import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent


def run(script: Path) -> None:
    print("\n" + "=" * 72)
    print(f"RUN  {script.name}")
    print("=" * 72)
    subprocess.run([sys.executable, str(script)], check=True)


if __name__ == "__main__":
    run(HERE / "analysis.py")
    run(HERE / "build_workbook.py")
    run(HERE / "build_pdf_and_preview.py")
    run(HERE / "test_dashboard_logic.py")
    print("\nDONE — see dashboard/ for the Excel workbook (primary), PDF and PNG preview.")
