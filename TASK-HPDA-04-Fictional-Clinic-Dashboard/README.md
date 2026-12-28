# Fictional Clinic Operations Dashboard — TASK-HPDA-04

**Healthcare Data Analytics · Professional / Job-ready Portfolio Project · EdBytes TASK-HPDA-04**

> ⚠️ **Fictional and Educational Data – Not Real Patient Information.**
> All six records are synthetic teaching data supplied with the starter pack. No real patient information is used anywhere in this project, and **no medical inference is possible** from this dataset.

A one-page operations dashboard for a fictional clinic showing **Total Scheduled Visits**, **Average Attended Waiting Minutes**, and **Visits by Department** — with every number traceable to a live formula in the Excel workbook and independently recomputed in Python.

---

## Headline results (verified, reconciled)

| Metric | Value | How it is counted |
|---|---:|---|
| **Total Scheduled Visits** ★ | **6** | All records in `appointments.csv` (one row = one scheduled visit) |
| **Average Attended Waiting Minutes** ★ | **27.5 min** | Mean of valid attended waits only: (25 + 45 + 10 + 30) ÷ 4 |
| Visits by Department (scheduled) | General **3** · Cardiology **2** · Pediatrics **1** | 3 + 2 + 1 = **6** ✓ reconciles to Total Scheduled Visits |
| Attended visits (supporting) | 4 | V01, V02, V03, V05 |
| No-show visits (supporting) | 2 (33.3%) | V04, V06 — blank waits by design, excluded from the average |

Full definitions, formulas and exclusions: [`documentation/Metric-definitions.md`](documentation/Metric-definitions.md)

## Primary deliverable — start here

| File | Use it for |
|---|---|
| **`dashboard/Fictional-Clinic-Operations-Dashboard.xlsx`** | **Primary reviewable workbook.** Print-ready Dashboard sheet with live KPI formulas, a native Excel department chart linked to `Dept_Summary`, row-level audit data, definitions and 9 live PASS/FAIL QA checks. Submit this file (or the PDF) to EdBytes. |
| `dashboard/Fictional-Clinic-Operations-Dashboard.pdf` | One-page PDF rendering of the same dashboard — best for quick viewing / mentor review without opening Excel. |
| `dashboard/dashboard-preview.png` | Standalone preview image of the dashboard (for Portfolio/GitHub display). |

Every KPI in the workbook is a formula (click a KPI and use *Trace Precedents* to audit it) — nothing is hard-coded. The same values are recomputed independently in Python (`source/analysis.py`) and the two engines agree exactly.

## How to open / reproduce

**Just reviewing?** Open the `.xlsx` (Dashboard sheet) or the `.pdf`. No macros, no external links.

**Rebuilding from source** (Python 3.11+):

```bash
pip install -r source/requirements.txt
python source/run_all.py        # analyse → workbook → PDF/PNG → tests (22 checks)
python source/test_dashboard_logic.py   # tests only
```

## Folder map

```
TASK-HPDA-04-Fictional-Clinic-Dashboard/
├── README.md                          ← you are here
├── PASS-CHECKLIST-COMPLETED.md        ← 4 mandatory checks, ticked with evidence
├── dashboard/
│   ├── Fictional-Clinic-Operations-Dashboard.xlsx   ★ primary submission
│   ├── Fictional-Clinic-Operations-Dashboard.pdf    ★ submission alternative
│   └── dashboard-preview.png
├── data/
│   ├── original/    appointments.csv (supplied, UNMODIFIED) · cases.csv · practice.sql
│   └── cleaned/     appointments_cleaned.csv · department_summary.csv
├── source/          analysis.py · build_workbook.py · build_pdf_and_preview.py
│                    test_dashboard_logic.py · run_all.py · requirements.txt
├── documentation/   Metric-definitions.md · DATA-DICTIONARY.md · METHODOLOGY.md · STARTER-NOTES.md
├── testing/         TESTING.md · test-results.txt (22/22 PASS, captured run)
├── output/          KPI_summary.csv · department_summary.csv
└── starter-files-preserved/   verbatim copies of every supplied starter file
```

## Methodology in brief

1. **Import & profile** the supplied CSV with pandas — check columns, types and missing values before calculating anything (VisitID/Department complete; the only blanks are the two no-show waits, by design).
2. **Clean minimally**: type the wait column numerically, recompute waits from times as `(Consultation − Arrival) × 1440` (never `DATEDIF` for same-day minutes), and flag each row *Included in Average? Yes/No*. The original file is never altered.
3. **Calculate** the two KPIs and department counts in both Excel (live formulas) and Python; cross-check that they match to the minute.
4. **Validate**: department counts must sum to Total Scheduled Visits; supplied waits must match recomputed waits; test an ordinary dummy case and boundary/failure cases (see `testing/TESTING.md` — 22/22 pass).
5. **Build** the dashboard workbook (native chart, print-fit A4 landscape) plus matched PDF/PNG renderings from the same computed values.

Details: [`documentation/METHODOLOGY.md`](documentation/METHODOLOGY.md) · [`documentation/DATA-DICTIONARY.md`](documentation/DATA-DICTIONARY.md)

## A note on `cases.csv`

The starter pack also contains `cases.csv` (CaseID / AgeBand / Department) — a **separate teaching file**. It is preserved in `data/original/` but is **not** an input to this dashboard. Its department distribution (General 3, Cardiology 2, Pediatrics 1) coincidentally matches the appointments data, but conflating the two files would be a data-lineage error, so this project keeps them strictly apart and says so in every output.

## Limitations (stated honestly)

- **n = 6 fictional records on a single day (2026-01-05).** Percentages (e.g. 50.0% General) describe arithmetic shares of six rows — they are not estimates and support no operational or medical inference.
- Waiting time is measured arrival→consultation only; no treatment, outcome or quality-of-care claim is made or possible.
- Averages over ≤2 waits per department are shown for context only.

## Technology

Python · pandas · openpyxl (workbook + native chart) · matplotlib (preview) · ReportLab (PDF). Excel formulas use only `COUNTA`, `COUNTIF(S)`, `AVERAGEIF(S)`, `SUMPRODUCT`.

## Submission guidance (EdBytes TASK-HPDA-04)

Submit **one** dashboard link/file: `dashboard/Fictional-Clinic-Operations-Dashboard.xlsx` (or the identical `.pdf`). This ZIP is the companion source pack — link it in the submission note as supporting evidence. Verify view-only access in a private browser window before submitting.

*Starter materials © EdBytes (CC0 1.0 for the synthetic teaching assets, per `LICENSE.txt`). Analysis, workbook, PDF, code and documentation in this project folder were authored for TASK-HPDA-04.*
