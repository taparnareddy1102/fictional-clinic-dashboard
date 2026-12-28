# Testing & Validation — TASK-HPDA-04

> **Fictional and Educational Data – Not Real Patient Information.** Dummy data below exists **only** inside `source/test_dashboard_logic.py` — it is never written into the dashboard dataset, workbook data sheets, or cleaned CSVs.

**Automated suite:** `source/test_dashboard_logic.py` → **22/22 PASS** (captured verbatim in `testing/test-results.txt`). The Excel workbook additionally carries 9 live PASS/FAIL checks on its `QA_Checks` sheet, computed by Excel formulas at open time.

## A. Real supplied dataset — expected vs actual (Python)

| # | Check | Expected (derived independently) | Actual | Result |
|---|---|---|---|---|
| 1 | Records imported from `appointments.csv` | 6 data rows | 6 | ✅ PASS |
| 2 | Total Scheduled Visits (COUNT of VisitIDs) | 6 | 6 | ✅ PASS |
| 3 | Attended visits | 4 (V01, V02, V03, V05) | 4 | ✅ PASS |
| 4 | No-show visits | 2 (V04, V06) | 2 | ✅ PASS |
| 5 | Average Attended Waiting Minutes | 110 ÷ 4 = 27.5 | 27.5 | ✅ PASS |
| 6 | Valid waits: n and sum | n = 4, sum = 110 (25+45+10+30) | n = 4, sum = 110.0 | ✅ PASS |
| 7 | Department scheduled counts | General 3, Cardiology 2, Pediatrics 1 | 3 / 2 / 1 | ✅ PASS |
| 8 | **Reconciliation:** Σ departments = Total Scheduled | 6 = 6 | 6 = 6 | ✅ PASS |
| 9 | Supplied waits match recomputed `(Consultation−Arrival)` | 4 attended = Match; 2 no-shows = Both blank | 4 Match, 2 Both blank | ✅ PASS |
| 10 | Inclusion flags | 4 × `Yes`, 2 × `No` (no-shows) | 4 / 2 | ✅ PASS |

Missing/invalid audit on the supplied file: VisitID missing 0 · Department missing 0 · blank WaitMinutes 2 (exactly the no-shows) · negative waits 0 · non-numeric waits 0 · wait mismatches 0. **No results were manipulated to force totals to match** — checks 5, 7, 8 and 9 would each have failed loudly on any discrepancy.

## B. Ordinary dummy-data case (required test 1)

Synthetic frame (test file only): T01 Attended 10 min (General), T02 Attended 20 min (General), T03 Attended 60 min (Cardiology), T04 No-show, blank wait (Cardiology).

| Expectation | Result |
|---|---|
| Total scheduled = 4 | ✅ 4 |
| Average attended wait = (10+20+60)/3 = **30.0** | ✅ 30.0 |
| Department sum reconciles (General 2 + Cardiology 2 = 4) | ✅ PASS |

## C. Boundary / failure dummy-data cases (required test 2 — seven cases)

| Case | Scenario | Required behaviour | Result |
|---|---|---|---|
| C1 | **Zero valid waits** (1 no-show + 1 attended with blank wait) | Average = `None` → dashboard shows `—`; no divide-by-zero, never 0.0 | ✅ PASS |
| C1b | `average_attended_wait` on an empty frame | `None`, no crash | ✅ PASS |
| C2 | **Negative wait boundary**: waits −5, 0, 30 (all attended) | −5 excluded (invalid), 0 kept (valid boundary) → (0+30)/2 = **15.0**, n = 2 | ✅ PASS |
| C3 | **Failure mode:** no-show row carrying a stray wait of 99, plus attended 20 | No-show excluded *because of Attendance*, not because its wait is blank → **20.0** | ✅ PASS |
| C4 | Wait recomputation edges | 09:00→09:25 = 25.0 ✅ · blank arrival → None ✅ · invalid time `"9am"` → None ✅ · consultation *before* arrival → −30.0 (detectably negative, hence flagged/excluded by the ≥0 rule) ✅ | ✅ PASS |
| C5 | **Empty input** (0 rows) | Total = 0, average = None, department summary empty-safe, no crash | ✅ PASS |

Cases C1–C3 are the economically important ones: they prove the average's denominator is driven by the *inclusion rule* (Attended ∧ numeric ∧ ≥ 0), not by whatever happens to be non-blank in the column.

## D. Excel-side checks (workbook `QA_Checks` sheet, live formulas)

Nine checks mirror the Python suite inside Excel itself: record count = 6; KPI 1 = 6; KPI 2 = 27.5; valid waits n = 4; no-shows = 2; department reconciliation; 4/4 wait matches; 0 negative attended waits; 0 missing VisitID/Department. Each result cell contains an auditable formula and a PASS/FAIL status with conditional formatting. (Values were verified by recomputation in Python; open the workbook and click any result to see its formula.)

## E. Visual / rendering QA

Every deliverable was opened and inspected before packaging:
- **Excel:** sheet order/print fit checked (`Dashboard` first, print area set, chart linked to `Dept_Summary` — not pasted values).
- **PDF (first render):** found a real defect — colour tuples in 0–255 scale were passed to ReportLab's 0–1 API, so fills/text clamped to white (white-on-white). Fixed with an explicit `_01()` conversion; unsupported glyphs (★/✓ in Helvetica) replaced; over-long footer lines rewrapped so nothing clips.
- **PNG preview (first render):** found the chart subtitle colliding with the chart title and the footer band overlapping the axis labels. Fixed by placing title/subtitle/reconciliation as figure text in reserved space. KPI numbers were also nudged clear of their card strips.
- Final renders re-inspected: KPI cards, bar labels (3/2/1), department table (6/4/2, 100.0%) and all footnotes are legible with no overlaps.

## F. What I changed during testing (bugs found & fixed)

1. **Blank-wait cross-check bug (Python).** pandas stores `None` recomputed waits as `NaN` in a float column, so no-show rows were misclassified `CHECK — one value missing` instead of `Both blank (no-show)`, and the mismatch counter reported 2. Fixed by treating `None` and `NaN` uniformly as blank. After the fix: 4 Match / 2 Both blank / 0 CHECK.
2. **Empty-input crash (Python).** `calculate_kpis` raised `KeyError` on a 0-row frame instead of returning zeros/None. Added an explicit empty/missing-column guard (and the same guard to `department_summary`). The C5 boundary test now passes.
3. **PDF colour-scale + layout defects** (Section E) — fixed in the renderer, then re-rendered and re-inspected.

No changes were made to the supplied data at any point; all fixes were in derived-code/rendering logic.

## G. One thing learned

**In waiting-time (and any elapsed-time) averaging, "blank" and "zero" are different facts, and the denominator rule matters more than the arithmetic.** The supplied blanks belong to no-shows — patients who never arrived — so they must be *excluded by the attendance rule*, not averaged as 0 minutes and not dropped merely for being blank (an attended visit with a missing wait is a data-quality problem to flag, while a genuine 0-minute wait is valid data to keep). Test case C3 proves the implementation honours that distinction: even a no-show row *carrying* a wait value is excluded, and case C2 proves a boundary 0 is retained. Getting this one rule wrong in either direction silently corrupts the headline KPI — which is why it is implemented as an explicit per-row flag (`Included_in_Average`) that a reviewer can audit row by row, in both Excel and Python.

## How to re-run

```bash
python source/test_dashboard_logic.py     # 22 checks, exit 0 = all pass
python source/run_all.py                  # full rebuild incl. tests
```
