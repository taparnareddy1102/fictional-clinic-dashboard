# Starter-File Notes — what was supplied, what was used, what was preserved

> **Fictional and Educational Data – Not Real Patient Information.**

All supplied files were preserved verbatim in `starter-files-preserved/` (and the data inputs also in `data/original/`). Nothing supplied was edited, renamed in place, or replaced with invented data.

| Supplied file | What it is | Used as dashboard input? |
|---|---|---|
| `appointments.csv` | 6-row fictional appointment sheet: VisitID, AppointmentDate, Department, ArrivalTime, ConsultationTime, Attendance, WaitMinutes; 4 attended, 2 no-shows, all on 2026-01-05 | **YES — the sole dashboard input.** Copied to `data/original/appointments.csv`, byte-identical to the upload. |
| `cases.csv` | 6 fictional *cases*: CaseID, AgeBand, Department (P01–P06) | **NO.** Separate teaching asset (the guide describes a notebook exercise over cases by Department/AgeBand). Preserved in `data/original/` and documented in `DATA-DICTIONARY.md` so it cannot be confused with appointments. Note its department split (General 3, Cardiology 2, Pediatrics 1) coincidentally equals the appointments split — the *entities* are different, so the dashboard never cites it. |
| `practice.sql` | Starter SQL: creates `clinic(VisitID, Department, WaitMinutes)`, inserts the same 6 appointments (NULL waits for no-shows), prompts for three written queries | Preserved as supplied. The three answers (total = 6; mean valid wait = 27.5; waits > 30 min → V02) are given as reference SQL in `Metric-definitions.md`. |
| `START-HERE.md` | Milestone brief: display scheduled count, average attended wait, visits by department | Followed; requirements traced into `PASS-CHECKLIST-COMPLETED.md`. |
| `guide.md` | EdBytes download/guide text for TASK-HPDA-04 (checks 1–4; test ordinary + boundary cases; one dashboard/workbook/PDF link with metric definitions) | Followed — see README "Submission guidance". |
| `CLINIC-GUIDE.md` | Domain notes: 6 scheduled / 4 attended / 2 no-shows; valid-wait mean 27.5; spreadsheet formula `(E−D)*1440`; leave absent times blank; don't use DATEDIF for minutes; department pivot counts visits | **Applied exactly** — these rules are implemented in both the Excel formulas and `analysis.py`, and independently re-derived from the data rather than trusted blindly. |
| `EXAMPLE-OUTPUT.md` | Target shape + the expected headline values ("6 visits, 4 attended, mean valid wait 27.5 minutes… Cardiology >30-minute query returns V02") | Used as a *check target only*: every value was recomputed from the CSV (Python + Excel formulas) and matched — the example was never copied into the deliverables as a substitute for calculation. |
| `PASS-CHECKLIST.md` | The 4 required checks (+ optional stretch) | Completed version: `PASS-CHECKLIST-COMPLETED.md` (project root). |
| `LICENSE.txt` | EdBytes CC0 1.0 for synthetic teaching assets | Noted in README. |

## Requirement traceability

| Task requirement | Where evidenced |
|---|---|
| Import the supplied one-row-per-visit CSV | `Original_Data` sheet + `data/original/appointments.csv`; `source/analysis.py: load_and_clean()` |
| Total Scheduled Visits KPI | Dashboard KPI card 1 (live `COUNTA` formula); Metric-definitions §1 |
| Average Attended Waiting Minutes KPI (attended only, documented exclusions) | Dashboard KPI card 2 (live `AVERAGEIF` over inclusion flags); Metric-definitions §2 |
| Department visit-count chart, reconciled | Native Excel chart on Dashboard (linked to `Dept_Summary`); reconciliation line + QA check #6 |
| Label data fictional/educational | Amber banner on Dashboard sheet, PDF and PNG; README header |
| Test ordinary + boundary/failure cases with dummy data | `testing/TESTING.md` + `source/test_dashboard_logic.py` (dummy data lives only in the test file) |
| One dashboard/workbook/PDF link with metric definitions | `dashboard/Fictional-Clinic-Operations-Dashboard.xlsx` (+ PDF twin); definitions sheet + `documentation/Metric-definitions.md` |
