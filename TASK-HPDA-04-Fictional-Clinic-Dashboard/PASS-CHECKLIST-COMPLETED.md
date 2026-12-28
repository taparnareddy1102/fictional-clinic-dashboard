# PASS Checklist — COMPLETED ✅

**TASK-HPDA-04 · Fictional Clinic Operations Dashboard**
> ⚠️ **Fictional and Educational Data – Not Real Patient Information.**

All four mandatory requirements are complete and evidenced below. Values were recomputed independently in Python and as live Excel formulas — they agree exactly.

## Mandatory requirements

- [x] **1. Import the supplied one-row-per-visit CSV.**
  `data/original/appointments.csv` imported (6 rows, 7 columns verified; missing-value profile in `documentation/DATA-DICTIONARY.md` §6). Original preserved byte-identical in `data/original/` and `starter-files-preserved/`; verbatim copy on workbook sheet `Original_Data`.

- [x] **2. Show Total Scheduled Visits and Average Attended Waiting Minutes.**
  Dashboard KPI cards (live formulas on `Data_Cleaned`):
  - **Total Scheduled Visits = 6** — `COUNTA(VisitID)`, one row = one scheduled visit.
  - **Average Attended Waiting Minutes = 27.5 min** — `AVERAGEIF` over attended, numeric, ≥ 0 waits: (25 + 45 + 10 + 30) ÷ 4. The 2 no-shows (V04, V06) and any blank/non-numeric/negative waits are excluded by an explicit per-row `Included_in_Average` flag. Definitions: `documentation/Metric-definitions.md` §§1–2.

- [x] **3. Add one department visit-count chart.**
  Native Excel column chart **"Scheduled Visits by Department"** on the Dashboard sheet, linked to `Dept_Summary`: General **3**, Cardiology **2**, Pediatrics **1**, with data labels. Identical chart in the PDF and PNG renderings.

- [x] **4. Reconcile totals and label the data fictional and educational.**
  Reconciliation: 3 + 2 + 1 = **6** = Total Scheduled Visits ✓ (shown on the Dashboard/PDF/PNG and enforced by QA check #6 — nothing was adjusted to force a match).
  Fictional-data label ("Fictional and Educational Data – Not Real Patient Information") appears on the Excel Dashboard, the PDF and the preview image.

## Supporting evidence in this pack

- [x] Metric definitions with formulas, inclusions/exclusions and worked arithmetic — `documentation/Metric-definitions.md` (+ workbook `Definitions` sheet)
- [x] Data dictionary (all files/columns, null rules, quality profile) — `documentation/DATA-DICTIONARY.md`
- [x] Methodology & calculation notes — `documentation/METHODOLOGY.md`
- [x] Testing: real-data checks + **ordinary dummy case** + **7 boundary/failure cases** — **22/22 PASS** (`testing/TESTING.md`, captured run in `testing/test-results.txt`, automated in `source/test_dashboard_logic.py`)
- [x] In-workbook QA: 9 live PASS/FAIL formula checks (`QA_Checks` sheet)
- [x] Python source to reproduce everything — `source/` (`run_all.py` rebuilds workbook, PDF, PNG, cleaned data and re-runs tests)
- [x] Cleaned dataset + machine-readable outputs — `data/cleaned/`, `output/KPI_summary.csv`
- [x] Dashboard preview image — `dashboard/dashboard-preview.png`
- [x] Starter files preserved untouched — `starter-files-preserved/` (+ inventory in `documentation/STARTER-NOTES.md`)

## Optional stretch (not required for approval)

- [x] **No-show indicator** — included as supporting KPIs (No-show Visits = 2; rate 33.3%), explaining the average's denominator.
- [ ] Date filter — intentionally omitted: all 6 records share a single date (2026-01-05), so a filter could only ever show one state. Rationale documented in `Metric-definitions.md` §4.

## Primary submission file

**`dashboard/Fictional-Clinic-Operations-Dashboard.xlsx`** — submit this workbook to EdBytes (the identical one-page `dashboard/Fictional-Clinic-Operations-Dashboard.pdf` is the alternative if a PDF link is preferred). Submit this ZIP as the companion source pack.
