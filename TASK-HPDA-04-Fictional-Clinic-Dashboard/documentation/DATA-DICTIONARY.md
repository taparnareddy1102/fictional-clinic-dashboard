# Data Dictionary — TASK-HPDA-04

> **Fictional and Educational Data – Not Real Patient Information.** Every record below is a synthetic row from the supplied EdBytes starter pack.

## 1. `data/original/appointments.csv` — supplied dashboard input (UNMODIFIED)

One row per scheduled visit. 6 data rows + header. All 6 visits are dated **2026-01-05**.

| # | Column | Type | Description | Values in supplied file | Null / blank rule |
|---|---|---|---|---|---|
| 1 | `VisitID` | Text (ID) | Unique identifier of the scheduled visit | V01–V06, all present, no duplicates | Never blank; blank would exclude the row from Total Scheduled Visits and fail QA check #10 |
| 2 | `AppointmentDate` | Date (YYYY-MM-DD) | Date the visit was scheduled for | 2026-01-05 (all 6 rows) | Complete in supplied file |
| 3 | `Department` | Text (category) | Clinic department the visit belongs to | General (×3), Cardiology (×2), Pediatrics (×1) | Never blank; drives the department chart (COUNTIF) |
| 4 | `ArrivalTime` | Time (HH:MM) | Time the patient arrived | 09:00, 10:00, 11:00, 09:30 for attended; blank for no-shows | Blank **by design** for no-shows (patient never arrived) |
| 5 | `ConsultationTime` | Time (HH:MM) | Time the consultation started | 09:25, 10:45, 11:10, 10:00 for attended; blank for no-shows | Blank **by design** for no-shows |
| 6 | `Attendance` | Text (category) | Did the visit take place? | `Attended` (×4), `No-show` (×2) | Complete; the filter field for the waiting-time average |
| 7 | `WaitMinutes` | Number (minutes) | Supplied waiting time, arrival → consultation | 25, 45, 10, 30 for attended; blank for no-shows | Blank **by design** for no-shows — blank means *not applicable*, **not zero** |

**Row grain:** one row = one scheduled visit (VisitID is the key). There are no duplicate VisitIDs.

**Full supplied contents (for verification):**

| VisitID | AppointmentDate | Department | ArrivalTime | ConsultationTime | Attendance | WaitMinutes |
|---|---|---|---|---|---|---|
| V01 | 2026-01-05 | General | 09:00 | 09:25 | Attended | 25 |
| V02 | 2026-01-05 | Cardiology | 10:00 | 10:45 | Attended | 45 |
| V03 | 2026-01-05 | Pediatrics | 11:00 | 11:10 | Attended | 10 |
| V04 | 2026-01-05 | Cardiology | *(blank)* | *(blank)* | No-show | *(blank)* |
| V05 | 2026-01-05 | General | 09:30 | 10:00 | Attended | 30 |
| V06 | 2026-01-05 | General | *(blank)* | *(blank)* | No-show | *(blank)* |

## 2. `data/cleaned/appointments_cleaned.csv` — derived copy (originals preserved)

Same 7 supplied columns, verbatim, plus audit columns computed by `source/analysis.py` (and mirrored as live formulas on the workbook's `Data_Cleaned` sheet):

| Column | Type | Derivation | Meaning |
|---|---|---|---|
| *(columns 1–7)* | as above | copied unchanged | supplied values, untouched |
| `WaitMinutes_numeric` | Number / blank | `to_numeric(WaitMinutes)` (coerce errors to blank) | numeric wait used in calculations; blank for no-shows |
| `WaitMinutes_Recomputed` | Number / blank | `(ConsultationTime − ArrivalTime)` in minutes = `(E−D)*1440` in Excel | independently recomputed wait; blank when either time is blank |
| `WaitMinutes_Check` | Text | compares supplied vs recomputed | `Match` (×4 attended) · `Both blank (no-show)` (×2) · `CHECK — …` would flag any discrepancy |
| `Included_in_Average` | Yes/No | Yes iff `Attendance="Attended"` AND wait is numeric AND wait ≥ 0 | the exact inclusion rule for KPI 2 |
| `Wait_Valid_Flag` | Text | Yes → "Valid attended wait"; No → "Excluded from average" | human-readable version of the flag |

In the workbook, `ArrivalTime`/`ConsultationTime` are stored as real Excel times (hh:mm) and `AppointmentDate` as a real date, so the recomputation is a genuine time subtraction rather than text arithmetic.

## 3. `data/cleaned/department_summary.csv` (= `output/department_summary.csv`)

One row per department, sorted by scheduled visits descending.

| Column | Type | Definition |
|---|---|---|
| `Department` | Text | General / Cardiology / Pediatrics |
| `Scheduled_Visits` | Integer | COUNTIF(Department) over **all** rows — the charted measure (3 / 2 / 1) |
| `Attended_Visits` | Integer | rows in department with Attendance = Attended (2 / 1 / 1) |
| `NoShow_Visits` | Integer | Scheduled − Attended (1 / 1 / 0) |
| `Valid_Waits_n` | Integer | attended rows with a valid wait (2 / 1 / 1) |
| `Avg_Attended_Wait_Minutes` | Number (1 d.p.) | mean valid wait in department — context only (27.5 / 45.0 / 10.0) |
| `Share_of_Scheduled_Pct` | Number (1 d.p.) | Scheduled ÷ 6 × 100 (50.0 / 33.3 / 16.7) |

Sum of `Scheduled_Visits` = 6 = Total Scheduled Visits (reconciliation rule).

## 4. `output/KPI_summary.csv`

One-row machine-readable KPI table: `Total_Scheduled_Visits` (6), `Attended_Visits` (4), `NoShow_Visits` (2), `NoShow_Rate_Pct` (33.3), `Valid_Attended_Waits_n` (4), `Sum_Valid_Waits_Minutes` (110), `Average_Attended_Waiting_Minutes` (27.5), `Excluded_From_Average_n` (2).

## 5. Starter files that are **not** dashboard inputs (preserved, documented to prevent misuse)

| File | Contents | Role in this project |
|---|---|---|
| `cases.csv` | `CaseID` (P01–P06), `AgeBand` (0-17, 18-29, 30-49, 50+), `Department` — 6 fictional *cases* | **Not used.** A separate teaching asset (the guide's notebook exercise). Its department distribution coincides with appointments.csv, but the files describe different fictional entities and must not be merged or substituted. |
| `practice.sql` | SQL DDL + inserts mirroring the 6 appointments, with NULL waits for no-shows; prompt to write three queries | Preserved as supplied. Equivalent SQL for the KPIs is documented in `Metric-definitions.md`. |
| `START-HERE.md`, `guide.md`, `CLINIC-GUIDE.md`, `EXAMPLE-OUTPUT.md`, `PASS-CHECKLIST.md`, `LICENSE.txt` | Task instructions and target-shape notes from EdBytes | Copied verbatim to `starter-files-preserved/`; see `STARTER-NOTES.md`. |

## 6. Data-quality profile of the supplied file (measured, not assumed)

- Rows imported: **6** · Columns: **7** (all expected columns present, exact names as above).
- `VisitID`: 0 missing, 0 duplicates. `Department`: 0 missing. `Attendance`: 0 missing; values ∈ {Attended, No-show}.
- `WaitMinutes`: 2 blanks — exactly the 2 no-show rows (expected pattern, verified row-by-row); 0 negative values; 0 non-numeric values.
- Supplied waits vs recomputed `(Consultation − Arrival)`: **4/4 attended rows match**; no-show rows blank in both.
- `AppointmentDate`: single value 2026-01-05 — the dataset is a one-day snapshot; no time-series or date-filter analysis is meaningful.
