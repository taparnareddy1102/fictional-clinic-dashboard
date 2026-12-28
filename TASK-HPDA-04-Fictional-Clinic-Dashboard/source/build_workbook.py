"""
TASK-HPDA-04 — Build the Excel workbook (primary reviewable deliverable).

Workbook structure
------------------
Dashboard        Print-ready dashboard: 2 mandatory KPI cards (live formulas),
                 native Excel Visits-by-Department chart (linked to Dept_Summary),
                 department table, metric definitions, source/calculation notes,
                 and the fictional-data label.
Data_Cleaned     One row per visit (6 rows) with live Excel formulas that
                 recompute waits from times and flag inclusion in the average.
Original_Data    Verbatim copy of data/original/appointments.csv (unmodified values).
Dept_Summary     COUNTIF / COUNTIFS / AVERAGEIFS table feeding the chart.
Definitions      Metric definitions, formulas and exclusions.
QA_Checks        Live reconciliation checks (PASS/FAIL) + Python cross-check values.

All KPI numbers on the Dashboard are formulas pointing at Data_Cleaned /
Dept_Summary — nothing is hard-coded, so a mentor can audit every value.
KPI_Calculations are documented in the Definitions sheet and in QA_Checks.
"""
from __future__ import annotations

import csv
from datetime import datetime, time
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

PROJECT_ROOT = Path(__file__).resolve().parents[1]
ORIGINAL_CSV = PROJECT_ROOT / "data" / "original" / "appointments.csv"
OUT_XLSX = PROJECT_ROOT / "dashboard" / "Fictional-Clinic-Operations-Dashboard.xlsx"

# Palette — modern healthcare (deep teal / navy, calm greys)
NAVY = "0F2A44"
TEAL = "0F766E"
TEAL_DARK = "0B5C56"
TEAL_LIGHT = "E6F2F0"
TEAL_MID = "CCE6E1"
SLATE = "475569"
LIGHT_GREY = "F1F5F9"
MID_GREY = "E2E8F0"
WHITE = "FFFFFF"
AMBER_BG = "FEF3C7"
AMBER_TX = "92400E"
GREEN = "15803D"

thin = Side(style="thin", color=MID_GREY)
border_all = Border(left=thin, right=thin, top=thin, bottom=thin)


def style_header_row(ws, row, cols, fill=NAVY, font_size=10):
    for c in range(1, cols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = PatternFill("solid", fgColor=fill)
        cell.font = Font(name="Calibri", size=font_size, bold=True, color=WHITE)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border_all


def parse_time(text: str):
    text = (text or "").strip()
    if not text:
        return None
    h, m = text.split(":")
    return time(int(h), int(m))


def read_original():
    with open(ORIGINAL_CSV, newline="", encoding="utf-8-sig") as fh:
        reader = csv.DictReader(fh)
        rows = list(reader)
        fields = reader.fieldnames
    return fields, rows


def build() -> Path:
    fields, rows = read_original()
    n = len(rows)  # 6

    wb = Workbook()

    # ------------------------------------------------------------------ DATA_CLEANED
    ws = wb.active
    ws.title = "Data_Cleaned"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    headers = fields + [
        "WaitMinutes_Recomputed",
        "WaitMinutes_Check",
        "Included_in_Average",
        "Wait_Valid_Flag",
    ]
    ws.append(headers)
    style_header_row(ws, 1, len(headers))
    ws.row_dimensions[1].height = 34

    for i, r in enumerate(rows, start=2):
        ws.cell(row=i, column=1, value=r["VisitID"])
        # AppointmentDate as a real date
        try:
            ws.cell(row=i, column=2, value=datetime.strptime(r["AppointmentDate"], "%Y-%m-%d").date())
            ws.cell(row=i, column=2).number_format = "YYYY-MM-DD"
        except ValueError:
            ws.cell(row=i, column=2, value=r["AppointmentDate"])
        ws.cell(row=i, column=3, value=r["Department"])
        arr = parse_time(r["ArrivalTime"])
        con = parse_time(r["ConsultationTime"])
        c_arr = ws.cell(row=i, column=4, value=arr)
        c_con = ws.cell(row=i, column=5, value=con)
        if arr:
            c_arr.number_format = "HH:MM"
        if con:
            c_con.number_format = "HH:MM"
        ws.cell(row=i, column=6, value=r["Attendance"])
        wait_raw = r["WaitMinutes"].strip()
        ws.cell(row=i, column=7, value=int(wait_raw) if wait_raw else None)
        # H: recomputed = (E-D)*1440  (DATEDIF is not used for minutes)
        ws.cell(row=i, column=8, value=f'=IF(OR(D{i}="",E{i}=""),"",(E{i}-D{i})*1440)')
        # I: cross-check supplied vs recomputed
        ws.cell(
            row=i, column=9,
            value=(
                f'=IF(AND(G{i}="",H{i}=""),"Both blank (no-show)",'
                f'IF(OR(G{i}="",H{i}=""),"CHECK - one value missing",'
                f'IF(ABS(G{i}-H{i})<0.5,"Match","CHECK - mismatch")))'
            ),
        )
        # J: included in average?
        ws.cell(
            row=i, column=10,
            value=f'=IF(AND(F{i}="Attended",ISNUMBER(G{i}),G{i}>=0),"Yes","No")',
        )
        # K: human-readable flag
        ws.cell(row=i, column=11, value=f'=IF(J{i}="Yes","Valid attended wait","Excluded from average")')

    last = 1 + n
    for r in range(2, last + 1):
        ws.row_dimensions[r].height = 18
        for c in range(1, len(headers) + 1):
            cell = ws.cell(row=r, column=c)
            cell.font = Font(name="Calibri", size=10, color="1E293B")
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = border_all
            if r % 2 == 0:
                cell.fill = PatternFill("solid", fgColor=WHITE)
            else:
                cell.fill = PatternFill("solid", fgColor=LIGHT_GREY)
        ws.cell(row=r, column=3).alignment = Alignment(horizontal="left", vertical="center")
        ws.cell(row=r, column=11).alignment = Alignment(horizontal="left", vertical="center")
        # Format recomputed waits to 0 dp (times are whole minutes in this dataset)
        ws.cell(row=r, column=8).number_format = '0'

    widths = [10, 15, 13, 13, 16, 12, 12, 19, 24, 18, 22]
    for idx, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{last}"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.print_title_rows = "1:1"

    # Note under table
    note_row = last + 2
    ws.merge_cells(start_row=note_row, start_column=1, end_row=note_row + 1, end_column=len(headers))
    nc = ws.cell(row=note_row, column=1,
                 value="Notes: One row = one scheduled visit (6 rows). ArrivalTime (D) and ConsultationTime (E) are Excel times; "
                       "recomputed wait = (E-D)*1440. No-show rows (V04, V06) have blank times and blank WaitMinutes by design and are excluded from the average. "
                       "Original values are preserved verbatim on the Original_Data sheet and in data/original/appointments.csv.")
    nc.font = Font(name="Calibri", size=9, italic=True, color=SLATE)
    nc.alignment = Alignment(wrap_text=True, vertical="top")

    # ------------------------------------------------------------------ ORIGINAL_DATA
    wo = wb.create_sheet("Original_Data")
    wo.append(fields)
    style_header_row(wo, 1, len(fields), fill=SLATE)
    for r in rows:
        wo.append([r[f] for f in fields])
    for col in wo.columns:
        wo.column_dimensions[col[0].column_letter].width = 16
    wo.column_dimensions["A"].width = 10
    wo.freeze_panes = "A2"
    wo.sheet_properties.pageSetUpPr.fitToPage = True
    wo.page_setup.orientation = "landscape"
    wo.page_setup.fitToWidth = 1
    wo.page_setup.fitToHeight = 1

    # ------------------------------------------------------------------ DEPT_SUMMARY
    wd = wb.create_sheet("Dept_Summary")
    wd.sheet_properties.pageSetUpPr.fitToPage = True
    d_headers = ["Department", "Scheduled_Visits", "Attended_Visits", "NoShow_Visits",
                 "Share_of_Scheduled", "Valid_Waits_n", "Avg_Attended_Wait_Minutes"]
    wd.append(d_headers)
    style_header_row(wd, 1, len(d_headers))
    wd.row_dimensions[1].height = 36
    departments = sorted({r["Department"] for r in rows})  # alphabetical source list; dashboard table re-sorted below
    # Order used on dashboard/chart is descending scheduled count (General 3, Cardiology 2, Pediatrics 1),
    # which is also the order produced by analysis.py. Keep Dept_Summary in that chart order:
    # derive order from counts in Python (display order only — values themselves are live formulas).
    from collections import Counter
    counts = Counter(r["Department"] for r in rows)
    departments = [d for d, _ in sorted(counts.items(), key=lambda kv: (-kv[1], kv[0]))]

    for i, dept in enumerate(departments, start=2):
        wd.cell(row=i, column=1, value=dept)
        wd.cell(row=i, column=2, value=f'=COUNTIF(Data_Cleaned!$C$2:$C${last},$A{i})')
        wd.cell(row=i, column=3, value=f'=COUNTIFS(Data_Cleaned!$C$2:$C${last},$A{i},Data_Cleaned!$F$2:$F${last},"Attended")')
        wd.cell(row=i, column=4, value=f'=B{i}-C{i}')
        wd.cell(row=i, column=5, value=f'=IF(SUM($B$2:$B${1+len(departments)})=0,"",B{i}/SUM($B$2:$B${1+len(departments)}))')
        wd.cell(row=i, column=6, value=f'=COUNTIFS(Data_Cleaned!$C$2:$C${last},$A{i},Data_Cleaned!$J$2:$J${last},"Yes")')
        wd.cell(row=i, column=7, value=f'=IF(F{i}=0,"",AVERAGEIFS(Data_Cleaned!$G$2:$G${last},Data_Cleaned!$C$2:$C${last},$A{i},Data_Cleaned!$J$2:$J${last},"Yes"))')
    tot_row = 2 + len(departments)
    wd.cell(row=tot_row, column=1, value="TOTAL (all departments)")
    wd.cell(row=tot_row, column=2, value=f"=SUM(B2:B{tot_row-1})")
    wd.cell(row=tot_row, column=3, value=f"=SUM(C2:C{tot_row-1})")
    wd.cell(row=tot_row, column=4, value=f"=SUM(D2:D{tot_row-1})")
    wd.cell(row=tot_row, column=5, value=f"=SUM(E2:E{tot_row-1})")
    wd.cell(row=tot_row, column=6, value=f"=SUM(F2:F{tot_row-1})")
    wd.cell(row=tot_row, column=7, value=f'=IF(F{tot_row}=0,"",AVERAGEIF(Data_Cleaned!$J$2:$J${last},"Yes",Data_Cleaned!$G$2:$G${last}))')

    for r in range(2, tot_row + 1):
        wd.row_dimensions[r].height = 19
        for c in range(1, len(d_headers) + 1):
            cell = wd.cell(row=r, column=c)
            cell.border = border_all
            cell.font = Font(name="Calibri", size=10, color="1E293B", bold=(r == tot_row))
            cell.alignment = Alignment(horizontal="center", vertical="center")
            if r == tot_row:
                cell.fill = PatternFill("solid", fgColor=TEAL_LIGHT)
        wd.cell(row=r, column=1).alignment = Alignment(horizontal="left", vertical="center")
        wd.cell(row=r, column=5).number_format = '0.0%'
        wd.cell(row=r, column=7).number_format = '0.0'
    for idx, w in enumerate([22, 17, 15, 14, 19, 14, 24], start=1):
        wd.column_dimensions[get_column_letter(idx)].width = w
    wd.freeze_panes = "A2"
    wd.page_setup.orientation = "landscape"
    wd.page_setup.fitToWidth = 1
    wd.page_setup.fitToHeight = 1

    # ------------------------------------------------------------------ DASHBOARD
    db = wb.create_sheet("Dashboard", 0)
    db.sheet_properties.pageSetUpPr.fitToPage = True
    db.page_setup.orientation = "landscape"
    db.page_setup.paperSize = db.PAPERSIZE_A4
    db.page_setup.fitToWidth = 1
    db.page_setup.fitToHeight = 1
    db.page_margins.left = db.page_margins.right = 0.35
    db.page_margins.top = db.page_margins.bottom = 0.35
    db.sheet_properties.pageSetUpPr.fitToPage = True
    db.print_title_rows = "1:3"
    # Column layout A:J
    col_widths = {"A": 3, "B": 20, "C": 20, "D": 20, "E": 20, "F": 20, "G": 20, "H": 20, "I": 20, "J": 3}
    for col, w in col_widths.items():
        db.column_dimensions[col].width = w

    def merged(row, c1, c2, value, font, fill=None, alignment=None, height=None):
        db.merge_cells(start_row=row, start_column=c1, end_row=row, end_column=c2)
        cell = db.cell(row=row, column=c1, value=value)
        cell.font = font
        if fill:
            cell.fill = PatternFill("solid", fgColor=fill)
        cell.alignment = alignment or Alignment(vertical="center", wrap_text=True)
        if height:
            db.row_dimensions[row].height = height
        return cell

    # Title block (teal/navy band B..I)
    merged(1, 2, 9, "Fictional Clinic Operations Dashboard",
           Font(name="Calibri", size=20, bold=True, color=WHITE), fill=TEAL_DARK, height=30)
    merged(2, 2, 9, "Scheduled visits  •  Attended waiting time  •  Visits by department     |     TASK-HPDA-04  •  Healthcare Data Analytics",
           Font(name="Calibri", size=10, color=WHITE), fill=TEAL_DARK, height=18)
    merged(3, 2, 9, "⚠  Fictional and Educational Data – Not Real Patient Information.   Source: supplied appointments.csv (6 records, 5 Jan 2026). No medical inference is possible from this dataset.",
           Font(name="Calibri", size=9, bold=True, color=AMBER_TX), fill=AMBER_BG, height=20)

    # KPI cards — row 4 labels, row 5 values, row 6 definitions
    # Card 1 (mandatory): B-C ; Card 2 (mandatory): D-E ; Supporting: F-G attended, H-I no-shows
    def kpi_card(c1, c2, label, formula, fmt, sublabel, fill):
        merged(4, c1, c2, label, Font(name="Calibri", size=10, bold=True, color=WHITE),
               fill=fill, alignment=Alignment(horizontal="center", vertical="center", wrap_text=True), height=28)
        db.merge_cells(start_row=5, start_column=c1, end_row=5, end_column=c2)
        val = db.cell(row=5, column=c1, value=formula)
        val.number_format = fmt
        val.font = Font(name="Calibri", size=26, bold=True, color=NAVY)
        val.alignment = Alignment(horizontal="center", vertical="center")
        val.fill = PatternFill("solid", fgColor=WHITE)
        val.border = border_all
        db.row_dimensions[5].height = 38
        merged(6, c1, c2, sublabel, Font(name="Calibri", size=9, color=SLATE),
               fill=WHITE, alignment=Alignment(horizontal="center", vertical="center", wrap_text=True), height=34)

    kpi_card(2, 3, "TOTAL SCHEDULED VISITS  ★ mandatory KPI",
             f"=COUNTA(Data_Cleaned!A2:A{last})", '0',
             "Count of all visit records\n(one row = one scheduled visit)", TEAL)
    kpi_card(4, 5, "AVERAGE ATTENDED WAITING MINUTES  ★ mandatory KPI",
             f'=IF(COUNTIF(Data_Cleaned!J2:J{last},"Yes")=0,"—",AVERAGEIF(Data_Cleaned!J2:J{last},"Yes",Data_Cleaned!G2:G{last}))', '0.0" min"',
             "Mean of valid waits for attended visits only\n(25, 45, 10, 30 → 110 ÷ 4 = 27.5)", TEAL)
    kpi_card(6, 7, "Attended visits (supporting)",
             f'=COUNTIF(Data_Cleaned!F2:F{last},"Attended")', '0',
             "Visits with Attendance = Attended", NAVY)
    kpi_card(8, 9, "No-show visits (supporting)",
             f'=COUNTIF(Data_Cleaned!F2:F{last},"No-show")', '0',
             "Excluded from the waiting-time average", NAVY)

    # Section headings row 7
    merged(7, 2, 6, "Visits by Department  —  scheduled visits (must reconcile to Total Scheduled Visits)",
           Font(name="Calibri", size=11, bold=True, color=NAVY), height=20)
    merged(7, 7, 9, "Department detail",
           Font(name="Calibri", size=11, bold=True, color=NAVY), height=20)

    # Department detail table G..I rows 8-12 (live formulas mirroring Dept_Summary)
    db.cell(row=8, column=7, value="Department")
    db.cell(row=8, column=8, value="Scheduled")
    db.cell(row=8, column=9, value="Share")
    style_header_row(db, 8, 9, fill=NAVY)  # styles B..I at row 8; re-style G-I below
    # clear B..F header styling spill (leave blank fill)
    for c in range(2, 7):
        cell = db.cell(row=8, column=c)
        cell.fill = PatternFill(fill_type=None)
        cell.border = Border()
    for c in range(7, 10):
        cell = db.cell(row=8, column=c)
        cell.fill = PatternFill("solid", fgColor=NAVY)
        cell.font = Font(name="Calibri", size=10, bold=True, color=WHITE)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border_all
    db.row_dimensions[8].height = 20

    for i, dept in enumerate(departments):
        r = 9 + i
        src = 2 + i  # Dept_Summary row
        db.cell(row=r, column=7, value=f"=Dept_Summary!A{src}")
        db.cell(row=r, column=8, value=f"=Dept_Summary!B{src}")
        db.cell(row=r, column=9, value=f"=Dept_Summary!E{src}")
        db.row_dimensions[r].height = 18
        for c in range(7, 10):
            cell = db.cell(row=r, column=c)
            cell.font = Font(name="Calibri", size=10, color="1E293B")
            cell.border = border_all
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.fill = PatternFill("solid", fgColor=LIGHT_GREY if i % 2 else WHITE)
        db.cell(row=r, column=7).alignment = Alignment(horizontal="left", vertical="center")
        db.cell(row=r, column=9).number_format = '0.0%'

    tr = 9 + len(departments)
    db.cell(row=tr, column=7, value="TOTAL")
    db.cell(row=tr, column=8, value=f"=SUM(H9:H{tr-1})")
    db.cell(row=tr, column=9, value=f"=SUM(I9:I{tr-1})")
    for c in range(7, 10):
        cell = db.cell(row=tr, column=c)
        cell.font = Font(name="Calibri", size=10, bold=True, color=NAVY)
        cell.fill = PatternFill("solid", fgColor=TEAL_LIGHT)
        cell.border = border_all
        cell.alignment = Alignment(horizontal="center", vertical="center")
    db.cell(row=tr, column=7).alignment = Alignment(horizontal="left", vertical="center")
    db.cell(row=tr, column=9).number_format = '0.0%'
    db.row_dimensions[tr].height = 19

    # Reconciliation line under table
    rec_row = tr + 1
    db.merge_cells(start_row=rec_row, start_column=7, end_row=rec_row, end_column=9)
    rc = db.cell(row=rec_row, column=7,
                 value=f'=IF(H{tr}=B5,"✓ RECONCILED: department total ("&H{tr}&") = Total Scheduled Visits ("&B5&")","✗ NOT RECONCILED — investigate")')
    rc.font = Font(name="Calibri", size=9, bold=True, color=GREEN)
    rc.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    db.row_dimensions[rec_row].height = 28

    # Native Excel chart: Visits by Department (column chart linked to Dept_Summary)
    chart = BarChart()
    chart.type = "col"
    chart.style = 2
    chart.title = "Scheduled Visits by Department"
    chart.y_axis.title = "Scheduled visits"
    chart.x_axis.title = "Department"
    chart.height = 7.4
    chart.width = 16.2
    chart.shape = 4
    chart.legend = None
    chart.y_axis.scaling.min = 0
    chart.y_axis.majorGridlines = None
    data_ref = Reference(wd, min_col=2, min_row=1, max_row=1 + len(departments))
    cats_ref = Reference(wd, min_col=1, min_row=2, max_row=1 + len(departments))
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)
    chart.dataLabels = DataLabelList()
    chart.dataLabels.showVal = True
    chart.dataLabels.showCatName = False
    # Style the single series teal
    from openpyxl.chart.marker import DataPoint
    from openpyxl.drawing.fill import PatternFillProperties, ColorChoice

    s = chart.series[0]
    s.graphicalProperties.solidFill = TEAL  # hex without alpha
    s.graphicalProperties.line.solidFill = TEAL_DARK
    s.dLbls = DataLabelList()
    s.dLbls.showVal = True
    db.add_chart(chart, "B8")

    # Footnote under chart area (chart floats over B8..F area; place text below chart rows)
    foot_row = 24
    merged(foot_row, 2, 9,
           "How to read: General accounts for 3 of the 6 scheduled visits (50.0%), Cardiology 2 (33.3%) and Pediatrics 1 (16.7%).  "
           "The chart counts SCHEDULED visits (attended + no-show) so it reconciles exactly to the Total Scheduled Visits KPI.",
           Font(name="Calibri", size=9, italic=True, color=SLATE), height=28)

    # Metric definitions + calculation notes
    def_row = foot_row + 2
    merged(def_row, 2, 9, "Metric definitions & calculation notes",
           Font(name="Calibri", size=11, bold=True, color=WHITE), fill=NAVY, height=20)
    notes = [
        "1  •  Total Scheduled Visits = COUNTA(VisitID) on Data_Cleaned  →  6.  One row in appointments.csv = one scheduled visit; every row counts, whether attended or no-show.",
        "2  •  Average Attended Waiting Minutes = AVERAGEIFS(WaitMinutes) where Attendance = “Attended” AND WaitMinutes is numeric AND ≥ 0  →  (25 + 45 + 10 + 30) ÷ 4 = 27.5 min.",
        "     Excluded from the average: 2 no-shows (V04, V06 — blank waits by design), any blank/non-numeric wait, and any negative (invalid) wait. Attended visits with a blank wait would also be excluded and flagged — none occur in this dataset.",
        "3  •  Visits by Department = COUNTIF(Department) for scheduled visits  →  General 3, Cardiology 2, Pediatrics 1;  sum = 6 = Total Scheduled Visits ✓.",
        "4  •  Wait cross-check: recomputed wait = (ConsultationTime − ArrivalTime) × 1440 on Data_Cleaned (col. H) matches the supplied WaitMinutes for all 4 attended visits (col. I = “Match”). DATEDIF is not used for same-day minutes.",
        "Source: data/original/appointments.csv (supplied, unmodified) → cleaned copy on Data_Cleaned.  cases.csv is a separate teaching file and is NOT used in this dashboard.",
        "Workbook guide:  Dashboard (this sheet)  •  Dept_Summary (chart source)  •  Data_Cleaned (row-level audit)  •  Original_Data (verbatim)  •  Definitions  •  QA_Checks.  All KPIs are live formulas — trace precedents to audit.",
    ]
    r = def_row + 1
    for text in notes:
        db.merge_cells(start_row=r, start_column=2, end_row=r, end_column=9)
        cell = db.cell(row=r, column=2, value=text)
        cell.font = Font(name="Calibri", size=9, color="334155")
        cell.alignment = Alignment(wrap_text=True, vertical="center")
        db.row_dimensions[r].height = 26 if len(text) > 150 else 18
        r += 1

    r += 0
    db.merge_cells(start_row=r, start_column=2, end_row=r, end_column=9)
    cell = db.cell(row=r, column=2,
                   value="Fictional and Educational Data – Not Real Patient Information.  •  TASK-HPDA-04  •  See README.md, Metric-definitions.md, DATA-DICTIONARY.md and TESTING.md in the project ZIP.")
    cell.font = Font(name="Calibri", size=9, bold=True, color=AMBER_TX)
    cell.fill = PatternFill("solid", fgColor=AMBER_BG)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    db.row_dimensions[r].height = 28

    db.sheet_properties.pageSetUpPr.fitToPage = True
    db.print_area = f"B1:I{r}"
    db.print_title_rows = "1:3"

    # ------------------------------------------------------------------ DEFINITIONS
    wf = wb.create_sheet("Definitions")
    wf.sheet_properties.pageSetUpPr.fitToPage = True
    wf.page_setup.orientation = "portrait"
    wf.page_setup.fitToWidth = 1
    wf.page_setup.fitToHeight = 1
    wf.column_dimensions["A"].width = 28
    wf.column_dimensions["B"].width = 95
    wf.append(["Metric / field", "Definition, formula, inclusions & exclusions"])
    style_header_row(wf, 1, 2)
    wf.row_dimensions[1].height = 22
    definition_rows = [
        ("Total Scheduled Visits ★", "Count of all scheduled visit records. Excel: =COUNTA(Data_Cleaned!A2:A7). Method: one row in appointments.csv = one scheduled visit; count non-blank VisitID. Includes attended AND no-show visits. Value: 6."),
        ("Average Attended Waiting Minutes ★", "Mean waiting time for ATTENDED visits only. Excel: =AVERAGEIFS(WaitMinutes, Attendance,\"Attended\", WaitMinutes,\">=0\") via the Included_in_Average flag (col. J). Arithmetic: (25+45+10+30)/4 = 110/4 = 27.5 minutes. Excludes no-shows, blank/non-numeric waits and negative waits."),
        ("Visits by Department (scheduled)", "COUNTIF(Department) per department over ALL scheduled rows. General 3, Cardiology 2, Pediatrics 1. Sum (6) must equal Total Scheduled Visits — reconciled on Dashboard and QA_Checks. This is the charted measure."),
        ("Attended Visits (supporting)", "COUNTIF(Attendance=\"Attended\") = 4 (V01, V02, V03, V05). Denominator for the waiting-time average (valid waits)."),
        ("No-show Visits / Rate (supporting, optional stretch)", "COUNTIF(Attendance=\"No-show\") = 2 (V04, V06); rate = 2/6 = 33.3%. Shown only as context; no-shows never enter the waiting average."),
        ("WaitMinutes_Recomputed", "(ConsultationTime − ArrivalTime) × 1440. In Excel: =(E−D)*1440 with times stored as Excel times. Cross-checks the supplied WaitMinutes; DATEDIF is not used for same-day minute differences."),
        ("Included_in_Average", "\"Yes\" only when Attendance=\"Attended\" AND WaitMinutes ISNUMBER AND WaitMinutes>=0. 4 Yes / 2 No in this dataset."),
        ("Excluded_From_Average_n", "Total Scheduled − Valid_Attended_Waits_n = 6 − 4 = 2 (the two no-shows)."),
        ("Share_of_Scheduled", "Department scheduled visits ÷ Total Scheduled Visits. General 50.0%, Cardiology 33.3%, Pediatrics 16.7% (sums to 100%)."),
        ("Data source", "data/original/appointments.csv — supplied fictional dataset, preserved unmodified (see starter-files-preserved/). cases.csv and practice.sql are separate starter teaching assets, NOT inputs to this dashboard."),
        ("Fictional-data label", "“Fictional and Educational Data – Not Real Patient Information” appears on the Dashboard, PDF and preview image. No real patient information is used anywhere in this project."),
    ]
    for a, b in definition_rows:
        wf.append([a, b])
    for r in range(2, 2 + len(definition_rows)):
        wf.row_dimensions[r].height = 44
        for c in range(1, 3):
            cell = wf.cell(row=r, column=c)
            cell.font = Font(name="Calibri", size=10, color="1E293B", bold=(c == 1))
            cell.alignment = Alignment(wrap_text=True, vertical="center")
            cell.border = border_all
            cell.fill = PatternFill("solid", fgColor=LIGHT_GREY if r % 2 == 0 else WHITE)

    # ------------------------------------------------------------------ QA_CHECKS
    wq = wb.create_sheet("QA_Checks")
    wq.sheet_properties.pageSetUpPr.fitToPage = True
    wq.page_setup.orientation = "portrait"
    wq.page_setup.fitToWidth = 1
    wq.page_setup.fitToHeight = 1
    wq.column_dimensions["A"].width = 8
    wq.column_dimensions["B"].width = 52
    wq.column_dimensions["C"].width = 30
    wq.column_dimensions["D"].width = 18
    wq.column_dimensions["E"].width = 42
    wq.append(["#", "Check", "Excel result (formula)", "Status", "Expected / evidence"])
    style_header_row(wq, 1, 5)
    wq.row_dimensions[1].height = 24

    checks = [
        ("Imported record count = rows in appointments.csv", f"=COUNTA(Data_Cleaned!A2:A{last})", f'=IF(C2=6,"PASS","FAIL")', "6 rows (V01–V06); Python pandas read = 6."),
        ("Total Scheduled Visits (Dashboard KPI)", f"=Dashboard!B5", f'=IF(C3=6,"PASS","FAIL")', "6. Formula: COUNTA(VisitID)."),
        ("Average Attended Waiting Minutes", f"=Dashboard!D5", f'=IF(ROUND(C4,1)=27.5,"PASS","FAIL")', "27.5 min = (25+45+10+30)/4; no-shows excluded."),
        ("Valid attended waits counted (n)", f'=COUNTIF(Data_Cleaned!J2:J{last},"Yes")', f'=IF(C5=4,"PASS","FAIL")', "4 (V01, V02, V03, V05)."),
        ("No-show count", f'=COUNTIF(Data_Cleaned!F2:F{last},"No-show")', f'=IF(C6=2,"PASS","FAIL")', "2 (V04, V06) — blank waits by design."),
        ("Department scheduled sum reconciles to KPI", f"=Dept_Summary!B{tot_row}", f'=IF(C7=Dashboard!B5,"PASS","FAIL")', "General 3 + Cardiology 2 + Pediatrics 1 = 6 = KPI."),
        ("Every attended supplied wait matches recomputed (E−D)*1440", f'=COUNTIF(Data_Cleaned!I2:I{last},"Match")', f'=IF(C8=4,"PASS","FAIL")', "4 Matches; 0 CHECK/mismatch rows."),
        ("No invalid (negative) waits among attended", f'=SUMPRODUCT((Data_Cleaned!F2:F{last}="Attended")*(Data_Cleaned!G2:G{last}<0))', f'=IF(C9=0,"PASS","FAIL")', "0 negative waits in supplied data."),
        ("Missing Department / VisitID", f'=COUNTBLANK(Data_Cleaned!A2:A{last})+COUNTBLANK(Data_Cleaned!C2:C{last})', f'=IF(C10=0,"PASS","FAIL")', "0 blanks — VisitID and Department complete."),
    ]
    for idx, (label, formula, status, evidence) in enumerate(checks, start=2):
        wq.cell(row=idx, column=1, value=idx - 1)
        wq.cell(row=idx, column=2, value=label)
        wq.cell(row=idx, column=3, value=formula)
        wq.cell(row=idx, column=4, value=status)
        wq.cell(row=idx, column=5, value=evidence)
        wq.row_dimensions[idx].height = 30
        for c in range(1, 6):
            cell = wq.cell(row=idx, column=c)
            cell.font = Font(name="Calibri", size=10, color="1E293B")
            cell.border = border_all
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.fill = PatternFill("solid", fgColor=LIGHT_GREY if idx % 2 == 0 else WHITE)
        wq.cell(row=idx, column=2).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        wq.cell(row=idx, column=5).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    wq.cell(row=4, column=3).number_format = '0.0'
    # PASS/FAIL conditional formatting on Status column
    wq.conditional_formatting.add(f"D2:D{1+len(checks)}",
                                  CellIsRule(operator="equal", formula=['"PASS"'],
                                             fill=PatternFill("solid", fgColor="DCFCE7"),
                                             font=Font(color=GREEN, bold=True)))
    wq.conditional_formatting.add(f"D2:D{1+len(checks)}",
                                  CellIsRule(operator="equal", formula=['"FAIL"'],
                                             fill=PatternFill("solid", fgColor="FEE2E2"),
                                             font=Font(color="B91C1C", bold=True)))
    qa_note = 2 + len(checks) + 1
    wq.merge_cells(start_row=qa_note, start_column=1, end_row=qa_note + 2, end_column=5)
    nc = wq.cell(row=qa_note, column=1,
                 value="How to audit: click any result in column C and read its formula. Python cross-checks (source/analysis.py) produce identical values: "
                       "Total Scheduled = 6, Avg Attended Wait = 27.5, General/Cardiology/Pediatrics = 3/2/1. "
                       "Boundary/failure tests with dummy data are documented in testing/TESTING.md and automated in source/test_dashboard_logic.py — dummy data is never added to Data_Cleaned.")
    nc.font = Font(name="Calibri", size=9, italic=True, color=SLATE)
    nc.alignment = Alignment(wrap_text=True, vertical="top")

    # Order + active sheet + print settings
    wb.active = wb["Dashboard"]
    for ws_ in wb.worksheets:
        ws_.sheet_properties.pageSetUpPr.fitToPage = True

    OUT_XLSX.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_XLSX)
    print(f"Wrote {OUT_XLSX}")
    return OUT_XLSX


if __name__ == "__main__":
    build()
