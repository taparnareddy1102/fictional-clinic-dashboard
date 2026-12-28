"""
TASK-HPDA-04 — Fictional Clinic Dashboard
analysis.py

Imports the supplied one-row-per-visit CSV (data/original/appointments.csv),
verifies structure and missing values, recomputes waiting minutes from
ArrivalTime -> ConsultationTime, and calculates the two mandatory KPIs.

This module is the single source of truth for the numbers used in the
Excel workbook, the PDF dashboard and the preview image. The original
CSV is never modified.

Mandatory KPIs
--------------
1. Total Scheduled Visits
   COUNT of all visit records (one row = one scheduled visit).
   Counting method: non-blank VisitID rows in appointments.csv.

2. Average Attended Waiting Minutes
   AVERAGE of WaitMinutes where Attendance = 'Attended'
   AND WaitMinutes is numeric AND WaitMinutes >= 0.
   Excludes: no-shows (blank waits by design), blank/non-numeric waits,
   and negative (invalid) waits.

WaitMinutes cross-check: (ConsultationTime - ArrivalTime) in minutes
                       = (E - D) * 1440 in a spreadsheet.
DATEDIF is intentionally NOT used for same-day minutes.
"""
from __future__ import annotations

import csv
from pathlib import Path

import pandas as pd

PROJECT_ROOT = Path(__file__).resolve().parents[1]
ORIGINAL_CSV = PROJECT_ROOT / "data" / "original" / "appointments.csv"
CLEANED_CSV = PROJECT_ROOT / "data" / "cleaned" / "appointments_cleaned.csv"
DEPT_SUMMARY_CSV = PROJECT_ROOT / "data" / "cleaned" / "department_summary.csv"
KPI_SUMMARY_CSV = PROJECT_ROOT / "output" / "KPI_summary.csv"
DEPT_OUTPUT_CSV = PROJECT_ROOT / "output" / "department_summary.csv"

EXPECTED_COLUMNS = [
    "VisitID",
    "AppointmentDate",
    "Department",
    "ArrivalTime",
    "ConsultationTime",
    "Attendance",
    "WaitMinutes",
]


def _minutes_since_midnight(value) -> float | None:
    """Convert an 'HH:MM' time to minutes since midnight; None if blank/invalid."""
    if value is None:
        return None
    text = str(value).strip()
    if not text:
        return None
    parts = text.split(":")
    if len(parts) != 2:
        return None
    try:
        hours = int(parts[0])
        minutes = int(parts[1])
    except ValueError:
        return None
    if not (0 <= hours <= 23 and 0 <= minutes <= 59):
        return None
    return hours * 60 + minutes


def recompute_wait_minutes(arrival, consultation) -> float | None:
    """(Consultation - Arrival) in minutes; None if either time is missing/invalid."""
    start = _minutes_since_midnight(arrival)
    end = _minutes_since_midnight(consultation)
    if start is None or end is None:
        return None
    return float(end - start)


def is_valid_attended_wait(row) -> bool:
    """True only if the row may enter the Average Attended Waiting Minutes KPI."""
    wait = row.get("WaitMinutes")
    if pd.isna(wait):
        return False
    try:
        wait_value = float(wait)
    except (TypeError, ValueError):
        return False
    attendance = str(row.get("Attendance", "")).strip().lower()
    return attendance == "attended" and wait_value >= 0


def average_attended_wait(df: pd.DataFrame) -> float | None:
    """
    Mean of valid attended waits.
    Returns None (never a divide-by-zero, never 0) when no valid waits exist,
    so dashboards must display '—  (no valid attended waits)'.
    """
    if df is None or len(df) == 0 or "WaitMinutes" not in df.columns:
        return None
    waits = pd.to_numeric(df.loc[df.apply(is_valid_attended_wait, axis=1), "WaitMinutes"], errors="coerce")
    waits = waits[waits >= 0]
    if len(waits) == 0:
        return None
    return float(waits.mean())


def load_and_clean(csv_path: Path = ORIGINAL_CSV) -> pd.DataFrame:
    """Load the original CSV, type it, and add audit columns. Original file untouched."""
    df = pd.read_csv(csv_path, dtype=str, keep_default_na=False)
    # Keep a verbatim copy of the supplied columns first.
    df.columns = [c.strip() for c in df.columns]

    missing_cols = [c for c in EXPECTED_COLUMNS if c not in df.columns]
    if missing_cols:
        raise ValueError(f"Missing expected columns in {csv_path.name}: {missing_cols}")

    df["WaitMinutes_numeric"] = pd.to_numeric(df["WaitMinutes"], errors="coerce")
    df["WaitMinutes_Recomputed"] = [
        recompute_wait_minutes(a, c) for a, c in zip(df["ArrivalTime"], df["ConsultationTime"])
    ]
    # A recomputed wait matches when both values are present and equal (1-min tolerance).
    def _matches(row) -> str:
        supplied, recomputed = row["WaitMinutes_numeric"], row["WaitMinutes_Recomputed"]
        # pandas stores the None recomputed values (no-shows) as NaN in a float column.
        supplied_blank = supplied is None or pd.isna(supplied)
        recomputed_blank = recomputed is None or pd.isna(recomputed)
        if supplied_blank and recomputed_blank:
            return "Both blank (no-show)"
        if supplied_blank or recomputed_blank:
            return "CHECK — one value missing"
        return "Match" if abs(float(supplied) - float(recomputed)) < 0.5 else "CHECK — mismatch"

    df["WaitMinutes_Check"] = df.apply(_matches, axis=1)
    df["Included_in_Average"] = df.apply(
        lambda r: "Yes" if is_valid_attended_wait(
            {"Attendance": r["Attendance"], "WaitMinutes": r["WaitMinutes_numeric"]}
        ) else "No", axis=1,
    )
    df["Wait_Valid_Flag"] = df["Included_in_Average"].map({"Yes": "Valid attended wait", "No": "Excluded from average"})
    return df


def calculate_kpis(df: pd.DataFrame) -> dict:
    """Calculate the two mandatory KPIs plus supporting audit counts."""
    if df is None or len(df) == 0 or "VisitID" not in df.columns or "WaitMinutes_numeric" not in df.columns:
        return {
            "Total_Scheduled_Visits": 0,
            "Attended_Visits": 0,
            "NoShow_Visits": 0,
            "NoShow_Rate_Pct": None,
            "Valid_Attended_Waits_n": 0,
            "Sum_Valid_Waits_Minutes": 0.0,
            "Average_Attended_Waiting_Minutes": None,
            "Excluded_From_Average_n": 0,
        }
    total_scheduled = int(df["VisitID"].astype(str).str.strip().ne("").sum()) if len(df) else 0
    attended_mask = df["Attendance"].astype(str).str.strip().str.lower() == "attended"
    attended_visits = int(attended_mask.sum())
    noshow_mask = df["Attendance"].astype(str).str.strip().str.lower() == "no-show"
    noshow_visits = int(noshow_mask.sum())
    valid_waits = df[df.apply(is_valid_attended_wait, axis=1)]["WaitMinutes_numeric"].astype(float)
    avg_wait = float(valid_waits.mean()) if len(valid_waits) else None
    return {
        "Total_Scheduled_Visits": total_scheduled,
        "Attended_Visits": attended_visits,
        "NoShow_Visits": noshow_visits,
        "NoShow_Rate_Pct": round(100 * noshow_visits / total_scheduled, 1) if total_scheduled else None,
        "Valid_Attended_Waits_n": int(len(valid_waits)),
        "Sum_Valid_Waits_Minutes": float(valid_waits.sum()) if len(valid_waits) else 0.0,
        "Average_Attended_Waiting_Minutes": avg_wait,
        "Excluded_From_Average_n": int(total_scheduled - len(valid_waits)),
    }


def department_summary(df: pd.DataFrame) -> pd.DataFrame:
    """Scheduled / attended / no-show counts by department (scheduled = all rows)."""
    if df is None or len(df) == 0 or "Department" not in df.columns or "WaitMinutes_numeric" not in df.columns:
        return pd.DataFrame(columns=["Department", "Scheduled_Visits", "Attended_Visits", "NoShow_Visits",
                                     "Valid_Waits_n", "Avg_Attended_Wait_Minutes", "Share_of_Scheduled_Pct"])
    rows = []
    for dept, group in df.groupby(df["Department"].astype(str).str.strip(), sort=False):
        sched = int((group["VisitID"].astype(str).str.strip() != "").sum())
        att = int((group["Attendance"].astype(str).str.strip().str.lower() == "attended").sum())
        valid = group[group.apply(is_valid_attended_wait, axis=1)]
        rows.append(
            {
                "Department": dept,
                "Scheduled_Visits": sched,
                "Attended_Visits": att,
                "NoShow_Visits": sched - att,
                "Valid_Waits_n": int(len(valid)),
                "Avg_Attended_Wait_Minutes": float(valid["WaitMinutes_numeric"].mean()) if len(valid) else None,
            }
        )
    out = pd.DataFrame(rows)
    total = out["Scheduled_Visits"].sum() if len(out) else 0
    out["Share_of_Scheduled_Pct"] = [round(100 * v / total, 1) if total else 0.0 for v in out["Scheduled_Visits"]]
    # Present in descending scheduled order for the chart; ties alphabetical for stability.
    out = out.sort_values(["Scheduled_Visits", "Department"], ascending=[False, True]).reset_index(drop=True)
    return out


def main() -> dict:
    df = load_and_clean()
    kpis = calculate_kpis(df)
    dept = department_summary(df)

    CLEANED_CSV.parent.mkdir(parents=True, exist_ok=True)
    KPI_SUMMARY_CSV.parent.mkdir(parents=True, exist_ok=True)
    df.to_csv(CLEANED_CSV, index=False)
    dept.to_csv(DEPT_SUMMARY_CSV, index=False)
    dept.to_csv(DEPT_OUTPUT_CSV, index=False)
    pd.DataFrame([kpis]).to_csv(KPI_SUMMARY_CSV, index=False)

    print("=== TASK-HPDA-04 Analysis ===")
    print(f"Source (unmodified): {ORIGINAL_CSV}")
    print(f"Columns: {list(df.columns[:len(EXPECTED_COLUMNS)])}")
    print(f"Rows imported: {len(df)}")
    print(f"Missing VisitID: {int((df['VisitID'].astype(str).str.strip()=='').sum())}")
    print(f"Missing Department: {int((df['Department'].astype(str).str.strip()=='').sum())}")
    print(f"Blank WaitMinutes: {int((df['WaitMinutes'].astype(str).str.strip()=='').sum())} (2 no-shows, by design)")
    print()
    print(kpis)
    print()
    print(dept.to_string(index=False))
    print()
    recon = int(dept["Scheduled_Visits"].sum())
    print(f"Reconciliation: department scheduled sum = {recon} vs Total Scheduled = {kpis['Total_Scheduled_Visits']} -> {'PASS' if recon == kpis['Total_Scheduled_Visits'] else 'FAIL'}")
    print(f"Wait cross-check mismatches: {int((df['WaitMinutes_Check'].str.startswith('CHECK')).sum())}")
    print(f"Wrote: {CLEANED_CSV}")
    print(f"Wrote: {DEPT_SUMMARY_CSV}")
    print(f"Wrote: {KPI_SUMMARY_CSV}")
    return {"df": df, "kpis": kpis, "dept": dept}


if __name__ == "__main__":
    main()
