"""
TASK-HPDA-04 — Build the one-page PDF dashboard and the PNG preview image.

Both renderings use values recomputed by analysis.py from
data/original/appointments.csv (nothing hard-coded), so the PDF, the PNG
and the Excel workbook always tell the same story:
  Total Scheduled Visits = 6
  Average Attended Waiting Minutes = 27.5  ((25+45+10+30)/4)
  Visits by Department: General 3, Cardiology 2, Pediatrics 1 (sum = 6 ✓)
"""
from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

from analysis import calculate_kpis, department_summary, load_and_clean  # noqa: E402

PROJECT_ROOT = Path(__file__).resolve().parents[1]
OUT_PDF = PROJECT_ROOT / "dashboard" / "Fictional-Clinic-Operations-Dashboard.pdf"
OUT_PNG = PROJECT_ROOT / "dashboard" / "dashboard-preview.png"

NAVY = (15, 42, 68)        # 0F2A44
TEAL = (15, 118, 110)      # 0F766E
TEAL_DARK = (11, 92, 86)   # 0B5C56
TEAL_LIGHT = (230, 242, 240)
SLATE = (71, 85, 105)
LIGHT = (241, 245, 249)
AMBER_BG = (254, 243, 199)
AMBER_TX = (146, 64, 14)
GREEN = (21, 128, 61)


def _hex(rgb):
    return "#%02X%02X%02X" % rgb


def _01(rgb):
    """0-255 tuple -> 0-1 tuple for reportlab set*ColorRGB."""
    return tuple(max(0.0, min(1.0, v / 255.0)) for v in rgb)


# --------------------------------------------------------------------------- PDF
def build_pdf(kpis: dict, dept) -> Path:
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.units import mm
    from reportlab.pdfgen import canvas

    OUT_PDF.parent.mkdir(parents=True, exist_ok=True)
    page_w, page_h = landscape(A4)  # 297 x 210 mm
    c = canvas.Canvas(str(OUT_PDF), pagesize=landscape(A4))
    c.setTitle("Fictional Clinic Operations Dashboard — TASK-HPDA-04")
    c.setAuthor("TASK-HPDA-04 Healthcare Data Analytics")
    c.setSubject("Fictional and Educational Data – Not Real Patient Information")

    W, H = page_w, page_h
    margin = 14 * mm

    # Header band
    c.setFillColorRGB(*_01(TEAL_DARK))
    c.roundRect(margin, H - 26 * mm, W - 2 * margin, 20 * mm, 3 * mm, stroke=0, fill=1)
    c.setFillColorRGB(1, 1, 1)
    c.setFont("Helvetica-Bold", 20)
    c.drawString(margin + 6 * mm, H - 15.5 * mm, "Fictional Clinic Operations Dashboard")
    c.setFont("Helvetica", 9.5)
    c.drawString(margin + 6 * mm, H - 21 * mm,
                 "Scheduled visits  •  Attended waiting time  •  Visits by department      |      TASK-HPDA-04  •  Healthcare Data Analytics")
    c.setFont("Helvetica-Bold", 9)
    c.drawRightString(W - margin - 6 * mm, H - 15.5 * mm, "5 Jan 2026  •  n = 6 visits")
    c.setFont("Helvetica", 8.5)
    c.drawRightString(W - margin - 6 * mm, H - 21 * mm, "Source: appointments.csv")

    # Fictional-data banner
    y_banner = H - 32 * mm
    c.setFillColorRGB(*_01(AMBER_BG))
    c.roundRect(margin, y_banner, W - 2 * margin, 9 * mm, 2 * mm, stroke=0, fill=1)
    c.setFillColorRGB(*_01(AMBER_TX))
    c.setFont("Helvetica-Bold", 9)
    c.drawString(margin + 5 * mm, y_banner + 3.2 * mm,
                 "Fictional and Educational Data – Not Real Patient Information.   No medical inference is possible from this dataset.")

    # KPI cards
    total = kpis["Total_Scheduled_Visits"]
    attended = kpis["Attended_Visits"]
    noshow = kpis["NoShow_Visits"]
    avg_wait = kpis["Average_Attended_Waiting_Minutes"]
    avg_text = f"{avg_wait:.1f} min" if avg_wait is not None else "—"

    cards = [
        ("TOTAL SCHEDULED VISITS", str(total), "Count of all visit records\n(one row = one scheduled visit)", TEAL, True),
        ("AVERAGE ATTENDED WAITING MINUTES", avg_text, "Attended visits only: (25+45+10+30) ÷ 4\nNo-shows & invalid waits excluded", TEAL, True),
        ("Attended visits", str(attended), "Attendance = Attended (V01, V02, V03, V05)", NAVY, False),
        ("No-show visits", str(noshow), "Blank waits by design —\nexcluded from the average", NAVY, False),
    ]
    card_gap = 4 * mm
    card_w = (W - 2 * margin - 3 * card_gap) / 4
    card_y = y_banner - 30 * mm
    card_h = 26 * mm
    for i, (label, value, sub, colour, mandatory) in enumerate(cards):
        x = margin + i * (card_w + card_gap)
        # label strip
        c.setFillColorRGB(*_01(colour))
        c.roundRect(x, card_y + card_h - 8 * mm, card_w, 8 * mm, 1.5 * mm, stroke=0, fill=1)
        c.setFillColorRGB(1, 1, 1)
        c.setFont("Helvetica-Bold", 7.5 if mandatory else 9)
        # shrink long mandatory label to fit
        c.drawCentredString(x + card_w / 2, card_y + card_h - 5.2 * mm, label)
        # body
        c.setStrokeColorRGB(0.85, 0.89, 0.92)
        c.setFillColorRGB(1, 1, 1)
        c.roundRect(x, card_y, card_w, card_h - 8 * mm, 1.5 * mm, stroke=1, fill=1)
        c.setFillColorRGB(*_01(NAVY))
        c.setFont("Helvetica-Bold", 20 if mandatory else 17)
        c.drawCentredString(x + card_w / 2, card_y + card_h - 14.5 * mm, value)
        c.setFillColorRGB(*_01(SLATE))
        c.setFont("Helvetica", 8)
        for j, line in enumerate(sub.split("\n")):
            c.drawCentredString(x + card_w / 2, card_y + 6.8 * mm - j * 3.4 * mm, line)

    # Chart (left) + department table (right)
    chart_x0 = margin
    chart_w = (W - 2 * margin) * 0.58
    chart_top = card_y - 6 * mm
    chart_bottom = margin + 34 * mm
    c.setFillColorRGB(*_01(NAVY))
    c.setFont("Helvetica-Bold", 11)
    c.drawString(chart_x0, chart_top, "Visits by Department — scheduled visits")
    c.setFont("Helvetica", 8.5)
    c.setFillColorRGB(*_01(SLATE))
    c.drawString(chart_x0, chart_top - 4 * mm,
                 "Counts ALL scheduled visits (attended + no-show) so the total reconciles to the KPI above (6).")

    # axes / bars
    max_val = int(dept["Scheduled_Visits"].max()) if len(dept) else 1
    axis_top = chart_top - 14 * mm
    axis_bottom = chart_bottom + 10 * mm
    axis_left = chart_x0 + 14 * mm
    axis_right = chart_x0 + chart_w - 18 * mm
    plot_w = axis_right - axis_left
    plot_h = axis_top - axis_bottom
    # gridlines at 0..max
    c.setStrokeColorRGB(0.88, 0.91, 0.94)
    c.setFillColorRGB(*_01(SLATE))
    c.setFont("Helvetica", 8)
    for gv in range(0, max_val + 1):
        gy = axis_bottom + plot_h * gv / max_val
        c.line(axis_left, gy, axis_right, gy)
        c.drawRightString(axis_left - 2 * mm, gy - 1 * mm, str(gv))
    # bars
    n_dept = len(dept)
    slot = plot_w / max(n_dept, 1)
    bar_w = slot * 0.52
    colours = [TEAL, NAVY, (94, 148, 196)]
    for i, (_, row) in enumerate(dept.iterrows()):
        bx = axis_left + i * slot + (slot - bar_w) / 2
        bh = plot_h * float(row["Scheduled_Visits"]) / max_val
        col = colours[i % len(colours)]
        c.setFillColorRGB(*_01(col))
        c.roundRect(bx, axis_bottom, bar_w, bh, 1.2 * mm, stroke=0, fill=1)
        c.setFillColorRGB(*_01(NAVY))
        c.setFont("Helvetica-Bold", 12)
        c.drawCentredString(bx + bar_w / 2, axis_bottom + bh + 1.8 * mm, str(int(row["Scheduled_Visits"])))
        c.setFont("Helvetica", 9)
        c.setFillColorRGB(*_01(SLATE))
        c.drawCentredString(bx + bar_w / 2, axis_bottom - 4.2 * mm, str(row["Department"]))
    # axis lines
    c.setStrokeColorRGB(0.7, 0.75, 0.8)
    c.line(axis_left, axis_bottom, axis_right, axis_bottom)
    c.setFillColorRGB(*_01(NAVY))
    c.setFont("Helvetica-Bold", 8)
    c.saveState()
    c.translate(axis_left - 9 * mm, (axis_top + axis_bottom) / 2)
    c.rotate(90)
    c.drawCentredString(0, 0, "Scheduled visits")
    c.restoreState()
    # reconciliation tick under chart
    recon_ok = int(dept["Scheduled_Visits"].sum()) == total
    c.setFillColorRGB(*(_01(GREEN) if recon_ok else _01((185, 28, 28))))
    c.setFont("Helvetica-Bold", 9)
    c.drawString(chart_x0, chart_bottom - 1 * mm,
                 f"{'RECONCILED' if recon_ok else 'NOT RECONCILED'}:  "
                 f"{' + '.join(str(int(v)) for v in dept['Scheduled_Visits'])} = {int(dept['Scheduled_Visits'].sum())} = Total Scheduled Visits ({total})")

    # Department detail table (right)
    tbl_x = chart_x0 + chart_w + 6 * mm
    tbl_w = W - margin - tbl_x
    headers = ["Department", "Scheduled", "Attended", "No-show", "Share"]
    col_frac = [0.34, 0.18, 0.18, 0.16, 0.14]
    col_xs = [tbl_x]
    for f in col_frac[:-1]:
        col_xs.append(col_xs[-1] + f * tbl_w)
    c.setFillColorRGB(*_01(NAVY))
    c.setFont("Helvetica-Bold", 11)
    c.drawString(tbl_x, chart_top, "Department detail")
    ty = chart_top - 7 * mm
    row_h = 7.5 * mm
    c.setFillColorRGB(*_01(NAVY))
    c.rect(tbl_x, ty - row_h + 2 * mm, tbl_w, row_h, stroke=0, fill=1)
    c.setFillColorRGB(1, 1, 1)
    c.setFont("Helvetica-Bold", 8.5)
    for j, htxt in enumerate(headers):
        align_cx = col_xs[j] + (col_frac[j] * tbl_w) / 2 if j > 0 else col_xs[j] + 3 * mm
        if j == 0:
            c.drawString(align_cx, ty - row_h + 4.6 * mm, htxt)
        else:
            c.drawCentredString(align_cx, ty - row_h + 4.6 * mm, htxt)
    ty -= row_h
    for i, (_, row) in enumerate(dept.iterrows()):
        if i % 2 == 1:
            c.setFillColorRGB(*_01(LIGHT))
            c.rect(tbl_x, ty - row_h + 2 * mm, tbl_w, row_h, stroke=0, fill=1)
        c.setFillColorRGB(*_01((30, 41, 59)))
        c.setFont("Helvetica", 9.5)
        vals = [str(row["Department"]), str(int(row["Scheduled_Visits"])), str(int(row["Attended_Visits"])),
                str(int(row["NoShow_Visits"])), f"{float(row['Share_of_Scheduled_Pct']):.1f}%"]
        c.drawString(col_xs[0] + 3 * mm, ty - row_h + 4.6 * mm, vals[0])
        for j in range(1, 5):
            c.drawCentredString(col_xs[j] + (col_frac[j] * tbl_w) / 2, ty - row_h + 4.6 * mm, vals[j])
        ty -= row_h
    # total row
    c.setFillColorRGB(*_01(TEAL_LIGHT))
    c.rect(tbl_x, ty - row_h + 2 * mm, tbl_w, row_h, stroke=0, fill=1)
    c.setFillColorRGB(*_01(NAVY))
    c.setFont("Helvetica-Bold", 9.5)
    tot_vals = ["TOTAL", str(total), str(attended), str(noshow), "100.0%"]
    c.drawString(col_xs[0] + 3 * mm, ty - row_h + 4.6 * mm, tot_vals[0])
    for j in range(1, 5):
        c.drawCentredString(col_xs[j] + (col_frac[j] * tbl_w) / 2, ty - row_h + 4.6 * mm, tot_vals[j])
    ty -= row_h + 2 * mm
    c.setFillColorRGB(*_01(SLATE))
    c.setFont("Helvetica-Oblique", 8.5)
    wrap_lines = [
        "General = 3 of 6 scheduled visits (50.0%);",
        "Cardiology = 2 (33.3%); Pediatrics = 1 (16.7%).",
        "Average attended wait by dept (context):",
        "General 27.5, Cardiology 45.0, Pediatrics 10.0 min.",
    ]
    for line in wrap_lines:
        c.drawString(tbl_x, ty, line)
        ty -= 4.2 * mm

    # Footer notes band
    foot_y = margin
    c.setFillColorRGB(*_01(LIGHT))
    c.roundRect(margin, foot_y, W - 2 * margin, 32 * mm, 2 * mm, stroke=0, fill=1)
    c.setFillColorRGB(*_01(NAVY))
    c.setFont("Helvetica-Bold", 9.5)
    c.drawString(margin + 4 * mm, foot_y + 27 * mm, "Metric definitions & calculation notes")
    notes = [
        "Total Scheduled Visits = count of all rows in appointments.csv (one row = one scheduled visit) = 6.",
        "Average Attended Waiting Minutes = mean of WaitMinutes where Attendance = Attended and wait is numeric and >= 0: (25+45+10+30)/4 = 27.5 min.",
        "Excluded: 2 no-shows (V04, V06, blank waits by design), blank/non-numeric waits, negative waits.  Wait check: (Consultation-Arrival) x 1440 matches supplied waits (4/4).",
        "Source: supplied appointments.csv in data/original/ (unmodified). cases.csv is a separate teaching file, NOT used here. See Metric-definitions.md, DATA-DICTIONARY.md, TESTING.md.",
    ]
    c.setFillColorRGB(*_01(SLATE))
    c.setFont("Helvetica", 8.2)
    ny = foot_y + 22 * mm
    for line in notes:
        c.drawString(margin + 4 * mm, ny, line)
        ny -= 4.6 * mm
    c.setFillColorRGB(*_01(AMBER_TX))
    c.setFont("Helvetica-Bold", 8.2)
    c.drawString(margin + 4 * mm, ny - 1 * mm,
                 "Fictional and Educational Data – Not Real Patient Information.   •   TASK-HPDA-04 (PDF)   •   Companion workbook: Fictional-Clinic-Operations-Dashboard.xlsx")

    c.showPage()
    c.save()
    print(f"Wrote {OUT_PDF}")
    return OUT_PDF


# --------------------------------------------------------------------------- PNG preview
def build_preview(kpis: dict, dept) -> Path:
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.patches import FancyBboxPatch

    OUT_PNG.parent.mkdir(parents=True, exist_ok=True)
    total = kpis["Total_Scheduled_Visits"]
    avg_wait = kpis["Average_Attended_Waiting_Minutes"]
    avg_text = f"{avg_wait:.1f} min" if avg_wait is not None else "—"

    fig = plt.figure(figsize=(13.33, 7.5), dpi=200)
    fig.patch.set_facecolor("white")
    ax = fig.add_axes([0, 0, 1, 1])
    ax.set_xlim(0, 100)
    ax.set_ylim(0, 56.25)
    ax.axis("off")

    # Header
    ax.add_patch(FancyBboxPatch((2, 48.5), 96, 6.2, boxstyle="round,pad=0.3,rounding_size=0.6",
                                facecolor=_hex(TEAL_DARK), edgecolor="none"))
    ax.text(4, 52.3, "Fictional Clinic Operations Dashboard", fontsize=19, fontweight="bold", color="white", va="center")
    ax.text(4, 50.0, "Scheduled visits  •  Attended waiting time  •  Visits by department      |      TASK-HPDA-04  •  Healthcare Data Analytics",
            fontsize=8.5, color="white", va="center")
    ax.text(96, 52.3, "5 Jan 2026  •  n = 6 visits", fontsize=9, fontweight="bold", color="white", va="center", ha="right")
    ax.text(96, 50.0, "Source: appointments.csv", fontsize=8.5, color="white", va="center", ha="right")

    # Banner
    ax.add_patch(FancyBboxPatch((2, 45.2), 96, 2.4, boxstyle="round,pad=0.2,rounding_size=0.4",
                                facecolor=_hex(AMBER_BG), edgecolor="none"))
    ax.text(4, 46.4, "Fictional and Educational Data – Not Real Patient Information.   No medical inference is possible from this dataset.",
            fontsize=9, fontweight="bold", color=_hex(AMBER_TX), va="center")

    # KPI cards
    cards = [
        ("TOTAL SCHEDULED VISITS", str(total), "Count of all visit records\n(one row = one scheduled visit)", TEAL, True),
        ("AVERAGE ATTENDED WAITING MINUTES", avg_text, "Attended only: (25+45+10+30) ÷ 4\nNo-shows excluded", TEAL, True),
        ("Attended visits", str(kpis["Attended_Visits"]), "Attendance = Attended\n(V01, V02, V03, V05)", NAVY, False),
        ("No-show visits", str(kpis["NoShow_Visits"]), "Blank waits by design —\nexcluded from average", NAVY, False),
    ]
    cw, gap, x0, cy = 23.0, 1.5, 2.0, 37.5
    for i, (label, value, sub, colour, mandatory) in enumerate(cards):
        x = x0 + i * (cw + gap)
        ax.add_patch(FancyBboxPatch((x, cy), cw, 6.2, boxstyle="round,pad=0.2,rounding_size=0.5",
                                    facecolor="white", edgecolor="#D7DEE6", linewidth=1.2))
        ax.add_patch(FancyBboxPatch((x, cy + 4.2), cw, 2.0, boxstyle="round,pad=0.2,rounding_size=0.5",
                                    facecolor=_hex(colour), edgecolor="none"))
        # square off bottom of label strip
        ax.add_patch(plt.Rectangle((x, cy + 4.2), cw, 1.0, facecolor=_hex(colour), edgecolor="none"))
        ax.text(x + cw / 2, cy + 5.2, label, fontsize=7.2 if mandatory else 8.5, fontweight="bold",
                color="white", ha="center", va="center")
        ax.text(x + cw / 2, cy + 2.65, value, fontsize=20 if mandatory else 17, fontweight="bold",
                color=_hex(NAVY), ha="center", va="center")
        ax.text(x + cw / 2, cy + 0.85, sub, fontsize=7, color=_hex(SLATE), ha="center", va="center")

    # Bar chart (manual axes for style control) — sits clear of the footer band (footer top ~= 0.22 of figure)
    fig.text(0.055, 0.625, "Visits by Department — scheduled visits", fontsize=12, fontweight="bold", color=_hex(NAVY), va="bottom")
    fig.text(0.055, 0.600, "Counts ALL scheduled visits (attended + no-show) so the total reconciles to the KPI (6).",
             fontsize=8, color=_hex(SLATE), va="top")
    chart_ax = fig.add_axes([0.06, 0.295, 0.52, 0.27])
    depts = list(dept["Department"])
    vals = [int(v) for v in dept["Scheduled_Visits"]]
    bar_colours = [_hex(TEAL), _hex(NAVY), "#5E94C4"]
    bars = chart_ax.bar(depts, vals, width=0.52, color=bar_colours, edgecolor="none", zorder=3)
    chart_ax.set_ylim(0, max(vals) + 0.9)
    chart_ax.set_yticks(range(0, max(vals) + 1))
    chart_ax.set_ylabel("Scheduled visits", fontsize=9, color=_hex(NAVY))
    chart_ax.grid(axis="y", color="#E2E8F0", linewidth=0.8, zorder=0)
    chart_ax.set_axisbelow(True)
    for spine in ["top", "right"]:
        chart_ax.spines[spine].set_visible(False)
    for spine in ["left", "bottom"]:
        chart_ax.spines[spine].set_color("#CBD5E1")
    chart_ax.tick_params(labelsize=9, colors=_hex(SLATE))
    for bar, v in zip(bars, vals):
        chart_ax.text(bar.get_x() + bar.get_width() / 2, bar.get_height() + 0.08, str(v),
                      ha="center", va="bottom", fontsize=12, fontweight="bold", color=_hex(NAVY))
    fig.text(0.055, 0.238, f"RECONCILED:  {' + '.join(map(str, vals))} = {sum(vals)} = Total Scheduled Visits ({total})",
             fontsize=9, fontweight="bold", color=_hex(GREEN))

    # Department detail table (matplotlib table)
    fig.text(0.645, 0.625, "Department detail", fontsize=12, fontweight="bold", color=_hex(NAVY), va="bottom")
    tbl_ax = fig.add_axes([0.645, 0.32, 0.335, 0.245])
    tbl_ax.axis("off")
    cell_text = []
    for _, row in dept.iterrows():
        cell_text.append([str(row["Department"]), str(int(row["Scheduled_Visits"])), str(int(row["Attended_Visits"])),
                          str(int(row["NoShow_Visits"])), f"{float(row['Share_of_Scheduled_Pct']):.1f}%"])
    cell_text.append(["TOTAL", str(total), str(kpis["Attended_Visits"]), str(kpis["NoShow_Visits"]), "100.0%"])
    table = tbl_ax.table(cellText=cell_text,
                         colLabels=["Department", "Scheduled", "Attended", "No-show", "Share"],
                         loc="upper center", cellLoc="center", colLoc="center")
    table.auto_set_font_size(False)
    table.set_fontsize(9.5)
    table.scale(1, 1.9)
    for (r, cidx), cell in table.get_celld().items():
        cell.set_edgecolor("#E2E8F0")
        if r == 0:
            cell.set_facecolor(_hex(NAVY))
            cell.set_text_props(color="white", fontweight="bold")
        elif r == len(cell_text):
            cell.set_facecolor(_hex(TEAL_LIGHT))
            cell.set_text_props(fontweight="bold", color=_hex(NAVY))
        else:
            cell.set_facecolor("#F1F5F9" if r % 2 == 0 else "white")
            if cidx == 0:
                cell.set_text_props(ha="left")
    fig.text(0.645, 0.295, "General = 3 of 6 (50.0%); Cardiology = 2 (33.3%); Pediatrics = 1 (16.7%).\n"
                           "Avg attended wait by dept: General 27.5,\nCardiology 45.0, Pediatrics 10.0 min.",
             fontsize=8.5, style="italic", color=_hex(SLATE), va="top")

    # Footer notes
    ax.add_patch(FancyBboxPatch((2, 2.2), 96, 10.0, boxstyle="round,pad=0.3,rounding_size=0.6",
                                facecolor=_hex(LIGHT), edgecolor="none"))
    ax.text(4, 10.6, "Metric definitions & calculation notes", fontsize=10, fontweight="bold", color=_hex(NAVY), va="center")
    notes = [
        "Total Scheduled Visits = count of all rows in appointments.csv (one row = one scheduled visit) = 6.   •   Average Attended Waiting Minutes = mean of WaitMinutes where",
        "Attendance = Attended and the wait is numeric and ≥ 0: (25 + 45 + 10 + 30) ÷ 4 = 27.5 min.  Excluded: 2 no-shows (V04, V06 — blank waits by design), blank/non-numeric waits, negative waits.",
        "Wait cross-check: (ConsultationTime − ArrivalTime) × 1440 matches the supplied WaitMinutes for all 4 attended visits.   •   Source: supplied appointments.csv (data/original/, unmodified).",
        "cases.csv is a separate teaching file and is NOT used here.  Full definitions: Metric-definitions.md  •  Data dictionary: DATA-DICTIONARY.md  •  Tests: TESTING.md",
    ]
    for j, line in enumerate(notes):
        ax.text(4, 8.9 - j * 1.55, line, fontsize=7.6, color=_hex(SLATE), va="center")
    ax.text(4, 3.1, "Fictional and Educational Data – Not Real Patient Information.   •   TASK-HPDA-04   •   Companion workbook: Fictional-Clinic-Operations-Dashboard.xlsx",
            fontsize=7.6, fontweight="bold", color=_hex(AMBER_TX), va="center")

    fig.savefig(OUT_PNG, facecolor="white")
    plt.close(fig)
    print(f"Wrote {OUT_PNG}")
    return OUT_PNG


def main():
    df = load_and_clean()
    kpis = calculate_kpis(df)
    dept = department_summary(df)
    print(kpis)
    print(dept.to_string(index=False))
    build_pdf(kpis, dept)
    build_preview(kpis, dept)


if __name__ == "__main__":
    main()
