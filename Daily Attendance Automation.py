#!/usr/bin/env python3
"""
ME Attendance - daily report generator
Usage (easiest - auto-detects the two downloaded files in the current folder):
    python "Daily Attendance Automation.py"
Or give names yourself:
    python "Daily Attendance Automation.py" <attendance.xlsx> <mtd.xlsx> [output_folder]
Change OUTPUT_DIRECTORY below to set the default output parent folder.

Input 1 : daily frontend download  (Checked In list, only people who checked in)
Input 2 : MTD download             (all MEs with MTD / vacant days / Agency)
Output  : in output_folder/<report date YYYY-MM-DD>
    1. ME_Attendance_Report_<d>_<Month>_<yyyy>.xlsx          (Report + Summary sheets)
    2. IMS_ME_Attendance_Report_<d>th_<Month>_<yyyy>.xlsx
    3. Asiatic_ME_Attendance_Report_<d>th_<Month>_<yyyy>.xlsx
    4. 3 screenshots (PNG) of the Summary tables (Circle-wise, IMS, Asiatic)

Needs:  pip install pandas openpyxl matplotlib
"""
import sys, os
from datetime import datetime
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# Change this to the parent folder where reports should be saved.
OUTPUT_DIRECTORY = r"E:/GP/Report/Daily Attendance Automation/Report"

DARK, LIGHT = "66695C", "B2BEB5"
thin = Side(style="thin")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
CENTER = Alignment(horizontal="center", vertical="center")

def ordinal(n):
    return f"{n}{'th' if 10 <= n % 100 <= 20 else {1:'st',2:'nd',3:'rd'}.get(n % 10,'th')}"

def write_table(ws, df, body_size=12, pattern=None):
    cols = list(df.columns)
    for j, name in enumerate(cols, 1):
        c = ws.cell(row=1, column=j, value=name)
        colour = (pattern[j-1] if pattern else (DARK if j % 2 else LIGHT))
        c.fill = PatternFill("solid", fgColor=colour)
        c.font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
        c.alignment = CENTER; c.border = BORDER
    ws.row_dimensions[1].height = 18.5
    for i, row in enumerate(df.itertuples(index=False), 2):
        for j, v in enumerate(row, 1):
            c = ws.cell(row=i, column=j, value=v)
            c.font = Font(name="Calibri", size=body_size)
            c.alignment = CENTER; c.border = BORDER
    for j, name in enumerate(cols, 1):
        w = max([len(str(name)) * 1.5] + [len(str(x)) for x in df[name].head(500)]) + 3
        ws.column_dimensions[get_column_letter(j)].width = min(max(w, 10), 72)

def style_cell(c, bold=False, fill=None, align=None):
    c.font = Font(name="Calibri", size=12, bold=bold)
    c.border = BORDER
    if fill: c.fill = PatternFill("solid", fgColor=fill)
    if align: c.alignment = Alignment(horizontal=align, vertical="center")

# ---------------------------------------------------------------- screenshots
def save_table_png(path, header, rows, title=None, col_widths=None):
    """header: list[str]; rows: list[list]; last row is treated as the Total row."""
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt

    ncol = len(header)
    widths = col_widths or [max(len(str(header[j])), *(len(str(r[j])) for r in rows)) + 4 for j in range(ncol)]
    total_w = sum(widths)
    row_h = 0.42
    n_rows = len(rows) + 1 + (1 if title else 0)
    fig_w = max(total_w * 0.115, 4)
    fig_h = n_rows * row_h + 0.2
    fig = plt.figure(figsize=(fig_w, fig_h), dpi=200)
    ax = fig.add_axes([0.005, 0.01, 0.99, 0.98]); ax.axis("off")
    ax.set_xlim(0, total_w); ax.set_ylim(0, n_rows)

    def cell(x, y, w, text, fill=None, bold=False, color="black", ha="center"):
        from matplotlib.patches import Rectangle
        ax.add_patch(Rectangle((x, y), w, 1, facecolor=fill or "white", edgecolor="black", linewidth=0.8))
        tx = x + w / 2 if ha == "center" else x + 0.8
        ax.text(tx, y + 0.5, str(text), ha=ha, va="center", fontsize=10,
                fontweight="bold" if bold else "normal", color=color)

    y = n_rows
    if title:
        y -= 1
        cell(0, y, total_w, title, fill="#" + DARK, bold=True, color="white")
    y -= 1
    x = 0
    for j, h in enumerate(header):
        cell(x, y, widths[j], h, fill="#" + LIGHT, bold=True); x += widths[j]
    for i, r in enumerate(rows):
        y -= 1; x = 0
        is_total = (i == len(rows) - 1)
        for j, v in enumerate(r):
            cell(x, y, widths[j], v, fill=("#" + LIGHT) if is_total else None,
                 bold=is_total, ha="left" if j == 0 else "center")
            x += widths[j]
    fig.savefig(path, dpi=200)
    plt.close(fig)

def summary_numbers(df, circles):
    rows = []
    for c in circles:
        d = df[df["Circle"] == c]
        rows.append([c, len(d), int((d["Checked In"] == "Yes").sum()),
                     int((d["Checked In After 9 AM"] == "Yes").sum()),
                     int((d["Checked In"] == "No").sum())] +
                    [int((d[b] == "Yes").sum()) for b in VD_COLS])
    return rows

def add_total(rows):
    return rows + [["Total"] + [sum(r[j] for r in rows) for j in range(1, len(rows[0]))]]

VD_COLS = ["Vacant Days (VD<3)", "Vacant Days (VD<3-5)", "Vacant Days (VD<5-7)",
           "Vacant Days (VD<7-10)", "Vacant Days (VD>10+)"]
BASE_HEAD = ["Circle", "Total Allocated ME", "Checked In", "Late Checked In", "Absent"]

# ---------------------------------------------------------------- main build
def build(att_path, mtd_path, outdir):
    att = pd.read_excel(att_path, dtype=str)
    mtd = pd.read_excel(mtd_path, dtype=str)
    for c in ["MTD Working Days", "MTD Served Days", "Vacant Days (total)"]:
        mtd[c] = pd.to_numeric(mtd[c])

    gen_time = att["Report Generate Time"].iloc[0]
    dt = datetime.strptime(gen_time, "%Y-%m-%d %I:%M:%S %p")
    d_plain, d_ord = f"{dt.day}_{dt:%B}_{dt.year}", f"{ordinal(dt.day)}_{dt:%B}_{dt.year}"
    outdir = os.path.join(outdir, dt.strftime("%Y-%m-%d"))

    # merge: MTD (master, keeps its order) + today's attendance
    a = att[["ME Code", "Checked In", "Checked In After 9 AM", "Checkin Time"]].drop_duplicates("ME Code")
    m = mtd.merge(a, on="ME Code", how="left")
    m["Checked In"] = m["Checked In"].fillna("No")
    m["Checked In After 9 AM"] = m["Checked In After 9 AM"].fillna("No")
    m["Checkin Time"] = m["Checkin Time"].fillna("Not Checked In")
    m.insert(0, "Report Generate Time", gen_time)

    cols = ["Report Generate Time", "Circle","Region","Cluster Name","Territory","House","DH Code","ME Code",
            "MTD Working Days","MTD Served Days","Vacant Days (total)",
            "Checked In","Checked In After 9 AM","Checkin Time"] + VD_COLS + ["Agency"]
    rep = m[cols]
    n = len(rep)
    L = {name: get_column_letter(i + 1) for i, name in enumerate(cols)}   # column letters, used in formulas
    CIRC, CI, LATE, AG = L["Circle"], L["Checked In"], L["Checked In After 9 AM"], L["Agency"]

    # ---- File 1: Report + Summary ----
    wb = Workbook(); ws = wb.active; ws.title = "Report"
    pattern = [DARK] + ([DARK, LIGHT]*7 + [DARK] + [DARK, LIGHT]*2 + [DARK, LIGHT])[2:21]
    write_table(ws, rep, pattern=pattern)

    sm = wb.create_sheet("Summary")
    sm.sheet_view.showGridLines = False
    circles = sorted(rep["Circle"].unique())
    heads = BASE_HEAD + VD_COLS
    for j, h in enumerate(heads):
        style_cell(sm.cell(row=5, column=3+j, value=h), True, LIGHT, "center")
    r0 = 6
    for i, circ in enumerate(circles):
        r = r0 + i
        sm.cell(row=r, column=3, value=circ)
        sm.cell(row=r, column=4, value=f"=COUNTIFS(Report!{CIRC}:{CIRC},Summary!C{r})")
        sm.cell(row=r, column=5, value=f'=COUNTIFS(Report!{CIRC}:{CIRC},Summary!C{r},Report!{CI}:{CI},"Yes")')
        sm.cell(row=r, column=6, value=f'=COUNTIFS(Report!{CIRC}:{CIRC},Summary!C{r},Report!{LATE}:{LATE},"Yes")')
        sm.cell(row=r, column=7, value=f'=COUNTIFS(Report!{CIRC}:{CIRC},Summary!C{r},Report!{CI}:{CI},"No")')
        for k, b in enumerate(VD_COLS):
            bl = L[b]
            sm.cell(row=r, column=8+k, value=f'=COUNTIFS(Report!{CIRC}:{CIRC},Summary!C{r},Report!{bl}:{bl},"Yes")')
        for j in range(3, 13): style_cell(sm.cell(row=r, column=j), align="left" if j == 3 else "center")
    rt = r0 + len(circles)
    sm.cell(row=rt, column=3, value="Total")
    for j in range(4, 13):
        cl = get_column_letter(j); sm.cell(row=rt, column=j, value=f"=SUM({cl}{r0}:{cl}{rt-1})")
    for j in range(3, 13): style_cell(sm.cell(row=rt, column=j), True, LIGHT, "left" if j == 3 else "center")

    # Agency-wise blocks (IMS left, Asiatic right)
    top = rt + 4
    for agency, c0 in [("IMS", 3), ("Asiatic", 9)]:
        sm.merge_cells(start_row=top, start_column=c0, end_row=top, end_column=c0+4)
        c = sm.cell(row=top, column=c0, value=agency); style_cell(c, True, DARK, "center")
        c.font = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
        for j in range(c0, c0+5): sm.cell(row=top, column=j).border = BORDER
        for k, h in enumerate(BASE_HEAD):
            style_cell(sm.cell(row=top+1, column=c0+k, value=h), True, LIGHT, "center")
        ag_c = sorted(rep.loc[rep["Agency"] == agency, "Circle"].unique())
        C0 = get_column_letter(c0)
        for i, circ in enumerate(ag_c):
            r = top + 2 + i
            sm.cell(row=r, column=c0, value=circ)
            base = f'Report!{CIRC}:{CIRC},{C0}{r},Report!{AG}:{AG},"{agency}"'
            sm.cell(row=r, column=c0+1, value=f"=COUNTIFS({base})")
            sm.cell(row=r, column=c0+2, value=f'=COUNTIFS({base},Report!{CI}:{CI},"Yes")')
            sm.cell(row=r, column=c0+3, value=f'=COUNTIFS({base},Report!{LATE}:{LATE},"Yes")')
            sm.cell(row=r, column=c0+4, value=f'=COUNTIFS({base},Report!{CI}:{CI},"No")')
            for j in range(c0, c0+5): style_cell(sm.cell(row=r, column=j), align="left" if j == c0 else "center")
        r = top + 2 + len(ag_c)
        sm.cell(row=r, column=c0, value="Total")
        for j in range(c0+1, c0+5):
            cl = get_column_letter(j); sm.cell(row=r, column=j, value=f"=SUM({cl}{top+2}:{cl}{r-1})")
        for j in range(c0, c0+5): style_cell(sm.cell(row=r, column=j), True, LIGHT, "left" if j == c0 else "center")
    for col, w in zip("CDEFGHIJKL", [14,20,12,16,10,20,22,22,22,22]):
        sm.column_dimensions[col].width = w

    os.makedirs(outdir, exist_ok=True)
    f1 = os.path.join(outdir, f"ME_Attendance_Report_{d_plain}.xlsx"); wb.save(f1)
    out = [f1]

    # ---- Files 2 & 3: agency-wise ----
    split_cols = ["Circle","Region","Cluster Name","Territory","House","DH Code","ME Code",
                  "Checked In","Checked In After 9 AM","Checkin Time","Agency"]
    for agency in ["IMS", "Asiatic"]:
        d = m[m["Agency"] == agency][["Report Generate Time"] + split_cols].copy()
        w2 = Workbook(); s2 = w2.active; s2.title = "Sheet1"
        write_table(s2, d, body_size=11, pattern=[DARK, DARK, LIGHT, DARK, LIGHT, DARK, LIGHT, DARK, DARK, LIGHT, DARK, LIGHT])
        f = os.path.join(outdir, f"{agency}_ME_Attendance_Report_{d_ord}.xlsx"); w2.save(f); out.append(f)

    # ---- Screenshots of the 3 summary tables ----
    try:
        rows_all = add_total(summary_numbers(rep, circles))
        p1 = os.path.join(outdir, f"Summary_Circle_wise_{d_plain}.png")
        save_table_png(p1, heads, rows_all); out.append(p1)
        for agency in ["IMS", "Asiatic"]:
            sub = rep[rep["Agency"] == agency]
            rws = add_total([r[:5] for r in summary_numbers(sub, sorted(sub["Circle"].unique()))])
            p = os.path.join(outdir, f"Summary_{agency}_{d_plain}.png")
            save_table_png(p, BASE_HEAD, rws, title=agency); out.append(p)
    except ImportError:
        print("NOTE: screenshots skipped - run:  pip install matplotlib")

    print(f"Report time: {gen_time} | MTD MEs: {n} | Checked in: {(rep['Checked In']=='Yes').sum()} | "
          f"Absent: {(rep['Checked In']=='No').sum()}")
    unmatched = set(att["ME Code"]) - set(mtd["ME Code"])
    if unmatched:
        print("WARNING: ME codes in attendance but missing in MTD:", sorted(unmatched))
    for f in out: print("Created:", f)
    return out

def find_inputs(folder="."):
    """Pick the two downloaded files by their column headers (file names do not matter).
    If several match, the most recently modified one is used."""
    import glob
    att, mtd = [], []
    for f in glob.glob(os.path.join(folder, "*.xlsx")):
        if os.path.basename(f).startswith("~$"):
            continue
        try:
            cols = set(pd.read_excel(f, nrows=0).columns)
        except Exception:
            continue
        if "MTD Working Days" in cols and "Checkin Time" not in cols:
            mtd.append(f)
        elif "Checkin Time" in cols and "MTD Working Days" not in cols and "Agency" not in cols:
            att.append(f)
    newest = lambda L: max(L, key=os.path.getmtime) if L else None
    return newest(att), newest(mtd)

if __name__ == "__main__":
    if len(sys.argv) >= 3:
        a, m_, out = sys.argv[1], sys.argv[2], (
            sys.argv[3] if len(sys.argv) > 3 else OUTPUT_DIRECTORY
        )
    else:
        a, m_ = find_inputs(".")
        out = sys.argv[1] if len(sys.argv) == 2 else OUTPUT_DIRECTORY
        if not a or not m_:
            print("Could not find both downloaded files in this folder.")
            print("  Attendance file found:", a)
            print("  MTD file found       :", m_)
            sys.exit(1)
        print("Attendance file:", a)
        print("MTD file       :", m_)
    build(a, m_, out)