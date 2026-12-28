# Metric Definitions — TASK-HPDA-04 Fictional Clinic Operations Dashboard

> **Fictional and Educational Data – Not Real Patient Information.** All values are computed from the 6-row supplied teaching file `data/original/appointments.csv`. No medical inference is possible.

Each metric below gives: definition → Excel formula (as implemented) → Python/pandas equivalent → inclusions/exclusions → worked arithmetic on the supplied data → boundary behaviour.

---

## 1 ★ Total Scheduled Visits

| | |
|---|---|
| **Value** | **6** |
| **Definition** | Count of all scheduled visit records. The dataset is one-row-per-visit, so the count of visit records = the count of scheduled visits. |
| **Counting method** | Count non-blank `VisitID` values in `appointments.csv`. Every row counts — attended **and** no-show rows alike, because a no-show was still a scheduled visit. |
| **Excel** | `=COUNTA(Data_Cleaned!A2:A7)` |
| **Python** | `int(df["VisitID"].astype(str).str.strip().ne("").sum())` |

**Worked check:** VisitIDs V01…V06 → 6. No blank or duplicate VisitIDs exist in the supplied file.

**Boundary behaviour:** an empty input returns 0 (never an error). A row with a blank VisitID would not be counted and would be flagged by QA check #10 (missing VisitID/Department = 0 expected).

---

## 2 ★ Average Attended Waiting Minutes

| | |
|---|---|
| **Value** | **27.5 minutes** |
| **Definition** | Arithmetic mean of waiting minutes **for attended visits with a valid wait only**. |
| **Excel** | `=AVERAGEIF(Data_Cleaned!J2:J7,"Yes",Data_Cleaned!G2:G7)` where column J (`Included_in_Average`) = `=IF(AND(F="Attended",ISNUMBER(G),G>=0),"Yes","No")` — equivalent to `AVERAGEIFS(WaitMinutes, Attendance,"Attended", WaitMinutes,">=0")`. Guarded: if no valid waits exist the KPI displays `—`, never 0 and never `#DIV/0!`. |
| **Python** | mean of `WaitMinutes_numeric` over rows where `Attendance == "Attended"` and the wait is numeric and `>= 0`; returns `None` if no such rows exist. |

**Worked arithmetic:**

```
Attended valid waits: V01 = 25, V02 = 45, V03 = 10, V05 = 30
Sum = 110        n = 4        Average = 110 / 4 = 27.5 minutes
```

**Excluded from this metric (2 of 6 rows):**

| Visit | Reason excluded |
|---|---|
| V04 (Cardiology, No-show) | Did not attend; Arrival/Consultation/WaitMinutes blank **by design** |
| V06 (General, No-show) | Did not attend; times and wait blank **by design** |

**General exclusion rules (applied in code and formulas):** exclude (a) all no-shows regardless of any stray wait value, (b) attended rows with blank or non-numeric waits, (c) negative waits (data error — consultation before arrival). **Include** a wait of exactly 0 (boundary: attended immediately — valid). No-shows are never treated as 0-minute waits: blank ≠ zero (see TESTING.md, "one thing learned").

**Cross-check:** each supplied `WaitMinutes` is independently recomputed as `(ConsultationTime − ArrivalTime) × 1440` (Excel times in columns D/E). All 4 attended waits match exactly (25, 45, 10, 30). `DATEDIF` is intentionally **not** used — it truncates to whole days and cannot express same-day minute differences.

---

## 3 Visits by Department (scheduled) — charted measure

| | |
|---|---|
| **Definition** | Number of **scheduled** visits per department (attended + no-show). This is the measure plotted in the dashboard chart. |
| **Excel** | `=COUNTIF(Data_Cleaned!C2:C7, department)` on `Dept_Summary`, chart linked to that range. |
| **Python** | `groupby(Department).size()` over all rows. |

| Department | Scheduled | Attended | No-show | Share of scheduled |
|---|---:|---:|---:|---:|
| General | 3 | 2 | 1 | 50.0% |
| Cardiology | 2 | 1 | 1 | 33.3% |
| Pediatrics | 1 | 1 | 0 | 16.7% |
| **Total** | **6** | **4** | **2** | **100.0%** |

**Reconciliation (mandatory):** 3 + 2 + 1 = 6 = Total Scheduled Visits ✓. The dashboard displays this reconciliation explicitly and QA check #6 fails loudly if it ever breaks. Results are never adjusted to force a match.

**Why scheduled (not attended) counts are charted:** the requirement is a *department visit-count chart that reconciles with the scheduled visit total*. Charting attended-only counts (2/1/1 = 4) would silently drop the two no-shows and break reconciliation. Attended counts are shown alongside in the detail table for context.

**Context only (not charted):** average attended wait by department — General 27.5 min (waits 25, 30), Cardiology 45.0 min (45), Pediatrics 10.0 min (10). With n ≤ 2 per department these describe the six fictional rows only.

---

## 4 Supporting metrics (context, not mandatory KPIs)

| Metric | Definition | Value |
|---|---|---|
| Attended Visits | `COUNTIF(Attendance="Attended")` | 4 (V01, V02, V03, V05) |
| No-show Visits | `COUNTIF(Attendance="No-show")` | 2 (V04, V06) |
| No-show Rate | No-show ÷ Total Scheduled = 2/6 | 33.3% |
| Valid Attended Waits (n) | Rows with `Included_in_Average = Yes` | 4 |
| Excluded from Average (n) | Total Scheduled − Valid Waits = 6 − 4 | 2 |
| Share of Scheduled | Department scheduled ÷ 6, 1 d.p. | see table above |

The no-show indicator is the optional stretch item from the task guide; it is included as a supporting KPI because it explains *why* the average's denominator is 4 rather than 6. The optional date filter is **not** included: all 6 records share one date (2026-01-05), so a date filter could only ever show one state.

## Rounding & display

- Waiting-minute average: shown to 1 decimal place (`27.5 min`). The underlying sum/n (110/4) is exact, so no rounding ambiguity arises.
- Shares: 1 decimal place (33.3%, 16.7%); 50.0% + 33.3% + 16.7% = 100.0%.
- Counts: integers. Department-average contexts: 1 decimal place.

## SQL equivalent (for reference; `practice.sql` starter file)

```sql
SELECT COUNT(*) AS total_scheduled FROM clinic;                                  -- 6
SELECT AVG(WaitMinutes) AS avg_attended_wait                                     -- 27.5
FROM clinic WHERE WaitMinutes IS NOT NULL AND WaitMinutes >= 0;                  -- NULLs = no-shows
SELECT Department, COUNT(*) AS scheduled_visits FROM clinic
GROUP BY Department ORDER BY scheduled_visits DESC;                               -- General 3, Cardiology 2, Pediatrics 1
```
