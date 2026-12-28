"""
TASK-HPDA-04 — Automated tests for the dashboard logic.

Covers:
  * the REAL supplied dataset (expected values verified independently), and
  * one ORDINARY dummy-data case, and
  * BOUNDARY / FAILURE dummy-data cases (no valid waits, negative wait,
    blank attended wait, wait recomputation mismatch, empty input).

Dummy data lives ONLY in this test file — it is never written into the
dashboard dataset. Run:  python source/test_dashboard_logic.py
Exit code 0 = all tests pass.
"""
from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import pandas as pd  # noqa: E402

from analysis import (  # noqa: E402
    average_attended_wait,
    calculate_kpis,
    department_summary,
    load_and_clean,
    recompute_wait_minutes,
)

RESULTS: list[tuple[str, bool, str]] = []


def check(name: str, condition: bool, detail: str = "") -> None:
    RESULTS.append((name, bool(condition), detail))
    print(f"{'PASS' if condition else 'FAIL'}  {name}" + (f"  —  {detail}" if detail else ""))


def frame(rows: list[dict]) -> pd.DataFrame:
    """Build a DataFrame shaped like the cleaned data, with numeric waits."""
    cols = ["VisitID", "AppointmentDate", "Department", "ArrivalTime", "ConsultationTime", "Attendance", "WaitMinutes"]
    df = pd.DataFrame(rows, columns=cols) if not rows else pd.DataFrame(rows)
    for col in cols:
        if col not in df.columns:
            df[col] = pd.Series([pd.NA] * len(df), dtype="object") if len(df) else pd.Series(dtype="object")
    df["WaitMinutes_numeric"] = pd.to_numeric(df["WaitMinutes"], errors="coerce")
    # is_valid_attended_wait in analysis.py reads the 'WaitMinutes' key;
    # mirror the cleaned frame by pointing it at the numeric column values.
    df["WaitMinutes"] = df["WaitMinutes_numeric"]
    return df


def main() -> int:
    print("=" * 72)
    print("A. REAL supplied dataset (appointments.csv) — independently expected values")
    print("=" * 72)
    df = load_and_clean()
    kpis = calculate_kpis(df)
    dept = department_summary(df)
    check("Record count imported = 6", len(df) == 6, f"len={len(df)}")
    check("Total Scheduled Visits = 6", kpis["Total_Scheduled_Visits"] == 6, str(kpis["Total_Scheduled_Visits"]))
    check("Attended Visits = 4", kpis["Attended_Visits"] == 4, str(kpis["Attended_Visits"]))
    check("No-show Visits = 2", kpis["NoShow_Visits"] == 2, str(kpis["NoShow_Visits"]))
    check("Average Attended Waiting Minutes = 27.5",
          kpis["Average_Attended_Waiting_Minutes"] == 27.5, str(kpis["Average_Attended_Waiting_Minutes"]))
    check("Valid waits n = 4 and sum = 110",
          kpis["Valid_Attended_Waits_n"] == 4 and kpis["Sum_Valid_Waits_Minutes"] == 110.0,
          f"n={kpis['Valid_Attended_Waits_n']}, sum={kpis['Sum_Valid_Waits_Minutes']}")
    sched = dict(zip(dept["Department"], dept["Scheduled_Visits"]))
    check("Department counts General/Cardiology/Pediatrics = 3/2/1",
          sched == {"General": 3, "Cardiology": 2, "Pediatrics": 1}, str(sched))
    check("Department sum reconciles to Total Scheduled (6)",
          int(dept["Scheduled_Visits"].sum()) == kpis["Total_Scheduled_Visits"],
          f"sum={int(dept['Scheduled_Visits'].sum())}")
    check("All 4 attended waits match (E-D)*1440 recomputation",
          int((df["WaitMinutes_Check"] == "Match").sum()) == 4,
          str(list(df["WaitMinutes_Check"])))
    check("No-show rows have blank waits and are excluded",
          int((df["Included_in_Average"] == "Yes").sum()) == 4
          and int((df["Included_in_Average"] == "No").sum()) == 2)

    print()
    print("=" * 72)
    print("B. ORDINARY dummy-data case (never enters the dashboard dataset)")
    print("=" * 72)
    ordinary = frame([
        {"VisitID": "T01", "Department": "General", "Attendance": "Attended", "WaitMinutes": 10},
        {"VisitID": "T02", "Department": "General", "Attendance": "Attended", "WaitMinutes": 20},
        {"VisitID": "T03", "Department": "Cardiology", "Attendance": "Attended", "WaitMinutes": 60},
        {"VisitID": "T04", "Department": "Cardiology", "Attendance": "No-show", "WaitMinutes": None},
    ])
    ok = calculate_kpis(ordinary)
    check("Dummy ordinary: total scheduled = 4", ok["Total_Scheduled_Visits"] == 4, str(ok))
    check("Dummy ordinary: average attended wait = 30.0 ((10+20+60)/3)",
          ok["Average_Attended_Waiting_Minutes"] == 30.0, str(ok["Average_Attended_Waiting_Minutes"]))
    od = department_summary(ordinary)
    check("Dummy ordinary: department sum reconciles (2+2=4)",
          int(od["Scheduled_Visits"].sum()) == 4, od.to_dict("records"))

    print()
    print("=" * 72)
    print("C. BOUNDARY / FAILURE dummy-data cases")
    print("=" * 72)
    # C1: no valid attended waits -> None, NOT 0 and NOT a crash
    none_valid = frame([
        {"VisitID": "B01", "Department": "General", "Attendance": "No-show", "WaitMinutes": None},
        {"VisitID": "B02", "Department": "General", "Attendance": "Attended", "WaitMinutes": None},
    ])
    bk = calculate_kpis(none_valid)
    check("Boundary: zero valid waits -> average is None (display '—'), no divide-by-zero",
          bk["Average_Attended_Waiting_Minutes"] is None, str(bk))
    check("Boundary: average_attended_wait(empty frame) is None",
          average_attended_wait(frame([])) is None)

    # C2: negative wait is invalid and excluded; zero wait is valid boundary
    mixed = frame([
        {"VisitID": "B03", "Department": "General", "Attendance": "Attended", "WaitMinutes": -5},
        {"VisitID": "B04", "Department": "General", "Attendance": "Attended", "WaitMinutes": 0},
        {"VisitID": "B05", "Department": "General", "Attendance": "Attended", "WaitMinutes": 30},
    ])
    mk = calculate_kpis(mixed)
    check("Boundary: negative wait (-5) excluded, zero kept -> average = 15.0 ((0+30)/2)",
          mk["Average_Attended_Waiting_Minutes"] == 15.0 and mk["Valid_Attended_Waits_n"] == 2, str(mk))

    # C3: no-show WITH a stray wait value must still be excluded
    stray = frame([
        {"VisitID": "B06", "Department": "General", "Attendance": "No-show", "WaitMinutes": 99},
        {"VisitID": "B07", "Department": "General", "Attendance": "Attended", "WaitMinutes": 20},
    ])
    sk = calculate_kpis(stray)
    check("Failure-mode: no-show carrying a wait (99) is still excluded -> average = 20.0",
          sk["Average_Attended_Waiting_Minutes"] == 20.0, str(sk))

    # C4: wait recomputation — match, mismatch inputs, and blank times
    check("Recompute: 09:00->09:25 = 25.0", recompute_wait_minutes("09:00", "09:25") == 25.0)
    check("Recompute: blank arrival -> None (no-show safe)", recompute_wait_minutes("", "09:25") is None)
    check("Recompute: invalid time '9am' -> None", recompute_wait_minutes("9am", "09:25") is None)
    check("Recompute: consultation before arrival is detectably negative (-30)",
          recompute_wait_minutes("10:00", "09:30") == -30.0)

    # C5: empty input frame -> totals are 0 / None, department summary empty-safe
    empty = frame([])
    ek = calculate_kpis(empty)
    check("Boundary: empty input -> total 0, average None, no crash",
          ek["Total_Scheduled_Visits"] == 0 and ek["Average_Attended_Waiting_Minutes"] is None, str(ek))

    print()
    print("=" * 72)
    failed = [r for r in RESULTS if not r[1]]
    print(f"RESULT: {len(RESULTS) - len(failed)}/{len(RESULTS)} tests passed")
    if failed:
        print("FAILED:", [f[0] for f in failed])
        return 1
    print("ALL TESTS PASSED")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
