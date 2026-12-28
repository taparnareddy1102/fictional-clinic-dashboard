# Methodology & Calculation Notes — TASK-HPDA-04

## Objective

Build a professional, auditable dashboard from the supplied fictional clinic appointments file showing (1) Total Scheduled Visits, (2) Average Attended Waiting Minutes, and (3) a Visits-by-Department chart that reconciles to (1) — labelled throughout as fictional/educational data.

## Tools

| Layer | Tool | Why |
|---|---|---|
| Profiling, cleaning, KPI computation | Python 3 · pandas (`source/analysis.py`) | Reproducible, scriptable cross-check independent of Excel |
| Primary dashboard | Excel workbook via openpyxl (`source/build_workbook.py`) — live formulas + native chart | Mentors can audit every number; no values hard-coded |
| PDF dashboard | ReportLab (`source/build_pdf_and_preview.py`) | One-page, print-ready evidence file |
| Preview image | matplotlib (same script) | Portfolio/GitHub display |
| Tests | Python asserts (`source/test_dashboard_logic.py`) + in-workbook QA sheet | Ordinary + boundary/failure coverage |

Run everything with `python source/run_all.py` (needs `source/requirements.txt`).

## Step-by-step method

**1. Preserve first.** Every supplied starter file was copied untouched to `starter-files-preserved/` and the appointments CSV to `data/original/`. All work happens on derived copies; the original is only ever read. (SHA-verified: the working `appointments.csv` is byte-identical to the supplied upload.)

**2. Import & profile before calculating.** pandas reads the CSV as text first so nothing is silently coerced. Checks: expected 7 columns present; 6 data rows; VisitID complete/unique; Department complete; Attendance ∈ {Attended, No-show}; WaitMinutes blanks = exactly the 2 no-show rows. Result: the file is clean as supplied — **no rows were dropped, imputed or "fixed"**, because the only blanks are structural (a no-show has no arrival, consultation or wait).

**3. Type & derive (minimal cleaning).**
- `WaitMinutes` → numeric (blank stays blank — never filled with 0).
- Recompute each wait from the times: `(ConsultationTime − ArrivalTime)` minutes — in Excel `(E−D)*1440` with real Excel times. `DATEDIF` is deliberately avoided: it returns whole days and would return 0 for every same-day wait.
- Flag `Included_in_Average = Yes` iff Attended **and** numeric wait **and** wait ≥ 0.

**4. Calculate the two KPIs** exactly as defined in `Metric-definitions.md`:
- Total Scheduled Visits = count of VisitIDs = **6**.
- Average Attended Waiting Minutes = mean of the 4 valid attended waits (25, 45, 10, 30) = 110/4 = **27.5**.

**5. Department counts (scheduled basis).** COUNTIF per department over *all* rows: General 3, Cardiology 2, Pediatrics 1. Scheduled (not attended-only) counts are charted so the chart can reconcile to KPI 1 — attended counts are shown in the adjacent table for context. Shares are 1 d.p.

**6. Validate (never force a match).** Independent Python vs Excel agreement; department sum vs KPI reconciliation; supplied vs recomputed waits; missing/invalid wait audit; ordinary + boundary dummy-data tests. See `testing/TESTING.md`. Any failure stops packaging until understood — two genuine bugs were caught this way and fixed before delivery.

**7. Build outputs.** Workbook (Dashboard + Dept_Summary + Data_Cleaned + Original_Data + Definitions + QA_Checks), one-page PDF and PNG preview — all rendered *from the same computed values* (`analysis.py` is the single source of truth), so the three artefacts cannot drift apart.

**8. Visual QA.** Each rendering was opened and inspected; overlaps, clipping and a colour-scale bug (0–255 values passed to a 0–1 API, producing white-on-white PDF fills) were found and fixed. Details in TESTING.md.

## Key decisions & rationale

| Decision | Rationale |
|---|---|
| Chart **scheduled** visits by department | Requirement: chart must reconcile to Total Scheduled Visits. Attended-only bars (2/1/1) would sum to 4 and mislead. |
| Blank wait ≠ 0 wait | A no-show's wait is *not applicable*, not zero minutes. Treating blanks as 0 would drag the average to 18.3 and fabricate precision. (See TESTING.md.) |
| Zero wait **is** valid | An attended patient seen immediately waited 0 minutes — a real measurement at the boundary; only *negative* waits are invalid. |
| No valid waits → display `—` | Averaging zero values must never show 0.0 or `#DIV/0!`; the KPI guards with COUNTIF first (Excel) / `None` (Python). |
| `cases.csv` excluded | Separate teaching file with a different grain (cases, not visits). Documented everywhere to prevent silent substitution. |
| Live Excel formulas, not pasted values | A portfolio reviewer (and mentor) can trace every KPI to its precedents — the core professional skill this task evidences. |
| Supporting no-show KPI included; date filter omitted | No-show count explains the average's denominator (optional stretch). A date filter on a single-date dataset would be theatre, so it is honestly omitted and the omission explained. |

## Limitations

- Six fictional rows on one day: all figures are exact descriptions of those rows; percentages and department averages (n ≤ 2) carry no inferential weight and must not be quoted as clinic performance.
- Waiting is arrival→consultation only. Nothing in the data supports statements about care quality, outcomes, or medical need.
- Times are minute-resolution and same-day; overnight/cross-midnight waits are out of scope for this dataset (the recomputation would correctly go negative and be flagged rather than silently wrapped).

## Reproducibility checklist

`data/original/appointments.csv` (unmodified) → `python source/run_all.py` → cleaned CSVs in `data/cleaned/`, summaries in `output/`, workbook + PDF + PNG in `dashboard/`, 22/22 tests passing. Environment: see `source/requirements.txt`.
