#!/usr/bin/env python3
"""
ME Attendance - daily report generator (refactored)

Usage:
    python daily_attendance_automation.py                      # auto-detect the two downloads in the current folder
    python daily_attendance_automation.py ATT.xlsx MTD.xlsx    # explicit files
    python daily_attendance_automation.py -o D:/Reports        # custom output parent folder
    python daily_attendance_automation.py --group-by circlewise # select circle-wise detail files
    python daily_attendance_automation.py --recalc             # also cache formula values via LibreOffice + cross-check
If --group-by is omitted, an interactive run asks whether to create agency-wise or circle-wise detail files.
Non-interactive runs default to agency-wise; use --group-by to choose explicitly.

Output parent folder, in order of priority:
    1. -o / --output
    2. environment variable ATTENDANCE_OUTPUT_DIR
    3. OUTPUT_DIRECTORY below

Input 1 : daily frontend download  (Checked In list, only people who checked in)
Input 2 : MTD download             (all MEs with MTD / vacant days / Agency)
Output  : <output>/<report date YYYY-MM-DD>/
    1. National_ME_MTD_Attendance_Report_<d>_<Month>_<yyyy>.xlsx (Report + Summary sheets)
    2. Selected detail files: one per agency (IMS, Asiatic) or one per circle
    3. Summary PNG screenshots for the selected grouping (including User Changed Count)
       (per-circle files and screenshots are stored in Circle_wise/)
The Excel "Report Generate Time" uses the input report date and the script's local run time.

E-mail (sent automatically after the files are created):
    * One e-mail per selected agency or circle -> its Excel file attached + summary screenshot in the body.
    * One NATIONAL e-mail    -> master workbook (National_ME_MTD_Attendance_Report_<d>_<Month>_<yyyy>.xlsx) attached,
                                1 national summary screenshot in the body.
    Recipients come from the Excel list (one sheet per circle, IMS and Asiatic sheets, and a NATIONAL sheet;
    columns "To" and "Cc").
    The sender password is read from ATTENDANCE_EMAIL_PASSWORD when set; otherwise
    the script prompts for it securely in the terminal.
    --no-email            create the files only, send nothing
    --test-to ADDRESS     send every e-mail ONLY to this address (subject starts with [TEST])
    --email-list FILE     use another recipient list

Needs:  pip install pandas openpyxl matplotlib
"""
from __future__ import annotations

import argparse
import getpass
import logging
import os
import re
import shutil
import smtplib
import subprocess
import sys
import tempfile

sys.dont_write_bytecode = True

from dataclasses import dataclass, field
from datetime import datetime
from email import encoders
from email.mime.base import MIMEBase
from email.mime.image import MIMEImage
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from html import escape
from pathlib import Path

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

log = logging.getLogger("attendance")

# --------------------------------------------------------------------------- config
# Change this path to choose where generated reports are saved by default.
OUTPUT_DIRECTORY = Path(r"E:/GP/Report/Daily Attendance Automation/Report")
DEFAULT_OUTPUT_DIR = Path(os.environ.get("ATTENDANCE_OUTPUT_DIR", OUTPUT_DIRECTORY))

# ---- e-mail settings -------------------------------------------------------
# Recipient list: one sheet per circle, one for each agency (IMS and Asiatic), and one NATIONAL sheet.
# Each sheet has the columns "To" and "Cc". Change the path here (or use --email-list).
EMAIL_LIST_FILE = Path(r"E:/GP/Report/Daily Attendance Automation/Daily Attendance Automation/Report_Email_list.xlsx")
NATIONAL_SHEET = "NATIONAL"
# NATIONAL e-mail: the national master workbook is always attached.
# Set True to also attach the IMS and Asiatic files.
NATIONAL_ATTACH_AGENCY_FILES = False
SMTP_HOST, SMTP_PORT = "smtp.gmail.com", 587
FROM_EMAIL = "shadman.sayeid@v2.ltd"          # SMTP login
GROUP_MAIL = "cockpit.glm@v2.ltd"             # shown as the sender
EMAIL_PASSWORD_ENV = "ATTENDANCE_EMAIL_PASSWORD"
MAX_ATTACHMENT_MB = 20                        # Gmail rejects messages above ~25 MB
DISCLAIMER = ("Disclaimer: The information in this document and attachments is confidential and may also be "
              "legally privileged. It is intended only for the use of the named recipient. Internet "
              "communications are not secure and therefore, Madly Ltd. does not accept legal responsibility "
              "for the contents of this message. If you are not the intended recipient, please notify us "
              "immediately and then delete this document. Do not disclose the contents of this document to "
              "any other person, nor take any copies. Violation of this notice may be unlawful.")

DARK, LIGHT = "66695C", "B2BEB5"
thin = Side(style="thin")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
CENTER = Alignment(horizontal="center", vertical="center")

VD_COLS = ["Absent Days (AD<3)", "Vacant Days (VD<3-5)", "Vacant Days (VD<5-7)",
           "Vacant Days (VD<7-10)", "Vacant Days (VD>10+)"]
BASE_HEAD = [
    "Circle",
    "Total Allocated ME",
    "Checked In",
    "(9:00 AM) Late",
    "Checked In (TIME)",
    "Absent (Not Checked In)",
    "User Changed Count",
]
SCREENSHOT_BASE_HEAD = BASE_HEAD
AGENCIES = ["IMS", "Asiatic"]

ATT_REQUIRED = ["Report Generate Time", "ME Code", "Checked In", "Checked In After 9 AM", "Checkin Time"]
MTD_REQUIRED = ["ME Code", "Circle", "Region", "Cluster Name", "Territory", "House", "DH Code",
                "MTD Working Days", "MTD Served Days", "Vacant Days (total)", "Agency"] + VD_COLS

REPORT_COLS = ["Report Generate Time", "Circle", "Region", "Cluster Name", "Territory", "House", "DH Code",
               "ME Code", "MTD Working Days", "MTD Served Days", "Vacant Days (total)",
               "User Changed Count", "Checked In", "Checked In After 9 AM", "Checkin Time"] + VD_COLS + ["Agency"]
AGENCY_COLS = ["Report Generate Time", "Circle", "Region", "Cluster Name", "Territory", "House", "DH Code",
               "ME Code", "User Changed Count", "Checked In", "Checked In After 9 AM", "Checkin Time", "Agency"]

# Header colour per column NAME (replaces the old positional list slicing).
COLUMN_COLOURS = {
    "Report Generate Time": DARK, "Circle": DARK, "Region": LIGHT, "Cluster Name": DARK,
    "Territory": LIGHT, "House": DARK, "DH Code": LIGHT, "ME Code": DARK,
    "MTD Working Days": LIGHT, "MTD Served Days": DARK, "Vacant Days (total)": LIGHT,
    "User Changed Count": DARK,
    "Checked In": DARK, "Checked In After 9 AM": LIGHT, "Checkin Time": DARK,
    "Absent Days (AD<3)": DARK, "Vacant Days (VD<3-5)": LIGHT, "Vacant Days (VD<5-7)": DARK,
    "Vacant Days (VD<7-10)": LIGHT, "Vacant Days (VD>10+)": DARK, "Agency": LIGHT,
}

TIME_FORMATS = ["%Y-%m-%d %I:%M:%S %p", "%Y-%m-%d %H:%M:%S", "%d-%m-%Y %I:%M:%S %p", "%d/%m/%Y %I:%M:%S %p"]

# Summary sheet layout (kept as named constants instead of magic numbers)
SUMMARY_FIRST_COL = 3          # column C
SUMMARY_HEADER_ROW = 5
SUMMARY_FIRST_ROW = 6
AGENCY_BLOCK_GAP = 4
AGENCY_BLOCK_START_COL = {"IMS": 3, "Asiatic": 16}


class ValidationError(Exception):
    """Raised when an input file is unusable."""


# --------------------------------------------------------------------------- helpers
def ordinal(n: int) -> str:
    return f"{n}{'th' if 10 <= n % 100 <= 20 else {1: 'st', 2: 'nd', 3: 'rd'}.get(n % 10, 'th')}"


def safe_name(text: str) -> str:
    """Make a circle name safe to use in a file name."""
    return "".join(ch if ch.isalnum() or ch in "-_ " else "_" for ch in str(text)).strip().replace(" ", "_")


def save_workbook(wb: Workbook, path: Path, retries: int = 3) -> None:
    """Save; if the file is open in Excel, ask the user to close it and retry."""
    for attempt in range(1, retries + 1):
        try:
            wb.save(path)
            return
        except PermissionError:
            msg = f"Cannot write '{path.name}' - it is probably open in Excel. Close it and try again."
            if attempt == retries or not sys.stdin.isatty():
                raise PermissionError(msg) from None
            input(f"{msg}\nPress Enter to retry ({attempt}/{retries})...")


def write_table(ws, df: pd.DataFrame, body_size: int = 12) -> None:
    cols = list(df.columns)
    for j, name in enumerate(cols, 1):
        c = ws.cell(row=1, column=j, value=name)
        colour = COLUMN_COLOURS.get(name, DARK if j % 2 else LIGHT)
        c.fill = PatternFill("solid", fgColor=colour)
        c.font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
        c.alignment = CENTER
        c.border = BORDER
    ws.row_dimensions[1].height = 18.5
    for i, row in enumerate(df.itertuples(index=False), 2):
        for j, v in enumerate(row, 1):
            c = ws.cell(row=i, column=j, value=v)
            c.font = Font(name="Calibri", size=body_size)
            c.alignment = CENTER
            c.border = BORDER
    for j, name in enumerate(cols, 1):
        w = max([len(str(name)) * 1.5] + [len(str(x)) for x in df[name].head(500)]) + 3
        ws.column_dimensions[get_column_letter(j)].width = min(max(w, 10), 72)


def style_cell(c, bold=False, fill=None, align=None, font_colour=None):
    c.font = Font(name="Calibri", size=12, bold=bold, color=font_colour)
    c.border = BORDER
    if fill:
        c.fill = PatternFill("solid", fgColor=fill)
    if align:
        c.alignment = Alignment(horizontal=align, vertical="center")


# --------------------------------------------------------------------------- 1. load + validate
def load_inputs(att_path: Path, mtd_path: Path) -> tuple[pd.DataFrame, pd.DataFrame]:
    att = pd.read_excel(att_path, dtype=str)
    mtd = pd.read_excel(mtd_path, dtype=str)
    validate_inputs(att, mtd)
    for c in ["MTD Working Days", "MTD Served Days", "Vacant Days (total)"]:
        mtd[c] = pd.to_numeric(mtd[c], errors="coerce")
        if mtd[c].isna().any():
            log.warning("Column '%s' has %d non-numeric/blank values in the MTD file.", c, mtd[c].isna().sum())
    return att, mtd


def validate_inputs(att: pd.DataFrame, mtd: pd.DataFrame) -> None:
    """Fail early with one clear message listing everything that is wrong."""
    problems = []
    miss_att = [c for c in ATT_REQUIRED if c not in att.columns]
    miss_mtd = [c for c in MTD_REQUIRED if c not in mtd.columns]
    if miss_att:
        problems.append(f"Attendance file is missing columns: {miss_att}")
    if miss_mtd:
        problems.append(f"MTD file is missing columns: {miss_mtd}")
    if not problems:
        if att.empty:
            problems.append("Attendance file has no rows.")
        if mtd.empty:
            problems.append("MTD file has no rows.")
    if not problems:
        try:
            parse_report_time(att["Report Generate Time"].iloc[0])
        except ValueError as e:
            problems.append(str(e))
        for c in VD_COLS:
            bad = set(mtd[c].dropna().unique()) - {"Yes", "No"}
            if bad:
                problems.append(f"'{c}' should only contain Yes/No but has: {sorted(bad)[:5]}")
    if problems:
        raise ValidationError("\n  - " + "\n  - ".join(problems))


def parse_report_time(text: str) -> datetime:
    for fmt in TIME_FORMATS:
        try:
            return datetime.strptime(str(text).strip(), fmt)
        except ValueError:
            continue
    raise ValueError(f"Cannot parse 'Report Generate Time' value {text!r}. Tried: {TIME_FORMATS}")


def format_report_generated_time(report_date: datetime, script_run_time: datetime) -> str:
    return f"{report_date:%Y-%m-%d} {script_run_time:%I:%M:%S %p}"


# --------------------------------------------------------------------------- 2. merge + sanity checks
def clean_attendance(att: pd.DataFrame) -> pd.DataFrame:
    dup = att[att.duplicated("ME Code", keep=False)]
    if not dup.empty:
        log.warning("%d ME code(s) appear more than once in attendance (first row kept): %s",
                    dup["ME Code"].nunique(), sorted(dup["ME Code"].unique())[:10])
    return att[["ME Code", "Checked In", "Checked In After 9 AM", "Checkin Time"]].drop_duplicates("ME Code")


def merge_data(att: pd.DataFrame, mtd: pd.DataFrame) -> pd.DataFrame:
    """MTD is the master roster (keeps its order); today's attendance is left-joined on."""
    if "User Changed Count" not in mtd.columns:
        if "User Change Count" in mtd.columns:
            mtd = mtd.rename(columns={"User Change Count": "User Changed Count"})
        else:
            log.warning("MTD file has no 'User Changed Count' column; leaving it blank in the report.")
            mtd = mtd.copy()
            mtd["User Changed Count"] = pd.NA

    dup = mtd[mtd.duplicated("ME Code", keep=False)]
    if not dup.empty:
        log.warning("%d duplicated ME code(s) in MTD (first row kept): %s",
                    dup["ME Code"].nunique(), sorted(dup["ME Code"].unique())[:10])
        mtd = mtd.drop_duplicates("ME Code")

    m = mtd.merge(clean_attendance(att), on="ME Code", how="left")
    m["Checked In"] = m["Checked In"].fillna("No")
    m["Checked In After 9 AM"] = m["Checked In After 9 AM"].fillna("No")
    m["Checkin Time"] = m["Checkin Time"].fillna("Not Checked In")
    m.insert(0, "Report Generate Time", att["Report Generate Time"].iloc[0])

    unmatched = set(att["ME Code"]) - set(mtd["ME Code"])
    if unmatched:
        log.warning("ME codes in attendance but missing in MTD: %s", sorted(unmatched))
    late_not_in = m[(m["Checked In After 9 AM"] == "Yes") & (m["Checked In"] != "Yes")]
    if not late_not_in.empty:
        log.warning("%d ME(s) flagged late but NOT checked in: %s",
                    len(late_not_in), sorted(late_not_in["ME Code"])[:10])
    return m


# --------------------------------------------------------------------------- 3. single source of truth for numbers
def summary_numbers(df: pd.DataFrame, keys, by: str = "Circle") -> list[list]:
    rows = []
    for c in keys:
        d = df[df[by] == c]
        checked_in = int((d["Checked In"] == "Yes").sum())
        late_count = int((d["Checked In After 9 AM"] == "Yes").sum())
        not_checked_in = int((d["Checked In"] == "No").sum())
        changed_count = int(pd.to_numeric(d["User Changed Count"], errors="coerce").fillna(0).sum())
        rows.append([c, len(d), checked_in, late_count, late_count,
                     not_checked_in, changed_count] +
                    [int((d[b] == "Yes").sum()) for b in VD_COLS])
    return rows


def add_total(rows: list[list]) -> list[list]:
    return rows + [["Total"] + [sum(r[j] for r in rows) for j in range(1, len(rows[0]))]]


def screenshot_summary_rows(rows: list[list]) -> list[list]:
    return [list(row) for row in rows]


# --------------------------------------------------------------------------- 4. workbooks
def write_master(rep: pd.DataFrame, path: Path) -> None:
    rep = rep.sort_values("ME Code", kind="stable").reset_index(drop=True)
    L = {name: get_column_letter(i + 1) for i, name in enumerate(REPORT_COLS)}
    CIRC, CI, LATE, AG = L["Circle"], L["Checked In"], L["Checked In After 9 AM"], L["Agency"]
    CHANGED = L["User Changed Count"]

    wb = Workbook()
    ws = wb.active
    ws.title = "Report"
    write_table(ws, rep)

    sm = wb.create_sheet("Summary")
    sm.sheet_view.showGridLines = False
    circles = sorted(rep["Circle"].unique())
    heads = BASE_HEAD + VD_COLS
    c0 = SUMMARY_FIRST_COL
    summary_col = {name: c0 + i for i, name in enumerate(heads)}
    for j, h in enumerate(heads):
        style_cell(sm.cell(row=SUMMARY_HEADER_ROW, column=c0 + j, value=h), True, LIGHT, "center")

    r0 = SUMMARY_FIRST_ROW
    for i, circ in enumerate(circles):
        r = r0 + i
        sm.cell(row=r, column=c0, value=circ)
        summary_circle = f"Summary!{get_column_letter(c0)}{r}"
        sm.cell(row=r, column=summary_col["Total Allocated ME"],
                value=f"=COUNTIFS(Report!{CIRC}:{CIRC},{summary_circle})")
        sm.cell(row=r, column=summary_col["Checked In"],
                value=f'=COUNTIFS(Report!{CIRC}:{CIRC},{summary_circle},Report!{CI}:{CI},"Yes")')
        sm.cell(row=r, column=summary_col["(9:00 AM) Late"],
                value=f'=COUNTIFS(Report!{CIRC}:{CIRC},{summary_circle},Report!{LATE}:{LATE},"Yes")')
        sm.cell(row=r, column=summary_col["Checked In (TIME)"],
                value=f'=COUNTIFS(Report!{CIRC}:{CIRC},{summary_circle},Report!{LATE}:{LATE},"Yes")')
        sm.cell(row=r, column=summary_col["Absent (Not Checked In)"],
                value=f'=COUNTIFS(Report!{CIRC}:{CIRC},{summary_circle},Report!{CI}:{CI},"No")')
        sm.cell(row=r, column=summary_col["User Changed Count"],
                value=f'=SUMIFS(Report!{CHANGED}:{CHANGED},'
                      f'Report!{CIRC}:{CIRC},{summary_circle})')
        for k, b in enumerate(VD_COLS):
            bl = L[b]
            sm.cell(row=r, column=summary_col[b],
                    value=f'=COUNTIFS(Report!{CIRC}:{CIRC},{summary_circle},Report!{bl}:{bl},"Yes")')
        for j in range(c0, c0 + len(heads)):
            style_cell(sm.cell(row=r, column=j), align="left" if j == c0 else "center")
    rt = r0 + len(circles)
    sm.cell(row=rt, column=c0, value="Total")
    for j in range(c0 + 1, c0 + len(heads)):
        cl = get_column_letter(j)
        sm.cell(row=rt, column=j, value=f"=SUM({cl}{r0}:{cl}{rt - 1})")
    for j in range(c0, c0 + len(heads)):
        style_cell(sm.cell(row=rt, column=j), True, LIGHT, "left" if j == c0 else "center")

    top = rt + AGENCY_BLOCK_GAP
    for agency in AGENCIES:
        a0 = AGENCY_BLOCK_START_COL[agency]
        agency_heads = BASE_HEAD + VD_COLS
        block_width = len(agency_heads)
        sm.merge_cells(start_row=top, start_column=a0, end_row=top, end_column=a0 + block_width - 1)
        style_cell(sm.cell(row=top, column=a0, value=agency), True, DARK, "center", font_colour="FFFFFF")
        for j in range(a0, a0 + block_width):
            sm.cell(row=top, column=j).border = BORDER
        for k, h in enumerate(agency_heads):
            style_cell(sm.cell(row=top + 1, column=a0 + k, value=h), True, LIGHT, "center")
        ag_c = sorted(rep.loc[rep["Agency"] == agency, "Circle"].unique())
        A0 = get_column_letter(a0)
        for i, circ in enumerate(ag_c):
            r = top + 2 + i
            sm.cell(row=r, column=a0, value=circ)
            base = f'Report!{CIRC}:{CIRC},{A0}{r},Report!{AG}:{AG},"{agency}"'
            sm.cell(row=r, column=a0 + 1, value=f"=COUNTIFS({base})")
            sm.cell(row=r, column=a0 + 2, value=f'=COUNTIFS({base},Report!{CI}:{CI},"Yes")')
            sm.cell(row=r, column=a0 + 3, value=f'=COUNTIFS({base},Report!{LATE}:{LATE},"Yes")')
            sm.cell(row=r, column=a0 + 4, value=f'=COUNTIFS({base},Report!{LATE}:{LATE},"Yes")')
            sm.cell(row=r, column=a0 + 5, value=f'=COUNTIFS({base},Report!{CI}:{CI},"No")')
            sm.cell(row=r, column=a0 + 6,
                    value=f'=SUMIFS(Report!{CHANGED}:{CHANGED},{base})')
            for k, b in enumerate(VD_COLS, start=7):
                bl = L[b]
                sm.cell(row=r, column=a0 + k,
                        value=f'=COUNTIFS({base},Report!{bl}:{bl},"Yes")')
            for j in range(a0, a0 + block_width):
                style_cell(sm.cell(row=r, column=j), align="left" if j == a0 else "center")
        r = top + 2 + len(ag_c)
        sm.cell(row=r, column=a0, value="Total")
        for j in range(a0 + 1, a0 + block_width):
            cl = get_column_letter(j)
            sm.cell(row=r, column=j, value=f"=SUM({cl}{top + 2}:{cl}{r - 1})")
        for j in range(a0, a0 + block_width):
            style_cell(sm.cell(row=r, column=j), True, LIGHT, "left" if j == a0 else "center")
    for col, w in zip("CDEFGHIJKLMNOPQRSTU", [14, 20, 18, 12, 16, 10, 20, 22, 22, 22, 22, 22, 22, 22, 22, 22, 22, 22]):
        sm.column_dimensions[col].width = w

    save_workbook(wb, path)


def write_agency_file(m: pd.DataFrame, agency: str, path: Path) -> None:
    write_filtered_file(m[m["Agency"] == agency], path)


def write_filtered_file(sub: pd.DataFrame, path: Path) -> None:
    """Same layout as the agency files, for any subset of rows (agency, circle, ...)."""
    d = sub[AGENCY_COLS].copy().sort_values("ME Code", kind="stable").reset_index(drop=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    write_table(ws, d, body_size=11)
    save_workbook(wb, path)


def recalc_and_verify(path: Path, expected_rows: list[list]) -> None:
    """Open the workbook in headless LibreOffice so formula results are cached,
    then compare the circle-wise Summary against the pandas numbers."""
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        log.warning("--recalc requested but LibreOffice was not found; skipped.")
        return
    with tempfile.TemporaryDirectory() as tmp:
        subprocess.run([soffice, "--headless", "--convert-to", "xlsx", "--outdir", tmp, str(path)],
                       check=True, capture_output=True, timeout=180)
        shutil.copyfile(Path(tmp) / path.name, path)
    ws = load_workbook(path, data_only=True)["Summary"]
    mismatches = []
    for i, exp in enumerate(expected_rows):
        for j, e in enumerate(exp[1:], start=1):
            got = ws.cell(row=SUMMARY_FIRST_ROW + i, column=SUMMARY_FIRST_COL + j).value
            if got != e:
                mismatches.append((exp[0], heads_for(j), e, got))
    if mismatches:
        log.error("Excel summary differs from pandas numbers: %s", mismatches[:5])
    else:
        log.info("Cross-check OK: Excel Summary matches pandas numbers.")


def heads_for(j: int) -> str:
    return (BASE_HEAD + VD_COLS)[j]


# --------------------------------------------------------------------------- 5. screenshots
def save_table_png(path: Path, header, rows, title=None, col_widths=None) -> None:
    """header: list[str]; rows: list[list]; last row is treated as the Total row."""
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.patches import Rectangle

    ncol = len(header)
    widths = col_widths or [max(len(str(header[j])), *(len(str(r[j])) for r in rows)) + 4 for j in range(ncol)]
    total_w = sum(widths)
    row_h = 0.42
    n_rows = len(rows) + 1 + (1 if title else 0)
    fig = plt.figure(figsize=(max(total_w * 0.115, 4), n_rows * row_h + 0.2), dpi=200)
    ax = fig.add_axes([0.005, 0.01, 0.99, 0.98])
    ax.axis("off")
    ax.set_xlim(0, total_w)
    ax.set_ylim(0, n_rows)

    def cell(x, y, w, text, fill=None, bold=False, color="black", ha="center"):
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
        cell(x, y, widths[j], h, fill="#" + LIGHT, bold=True)
        x += widths[j]
    for i, r in enumerate(rows):
        y -= 1
        x = 0
        is_total = i == len(rows) - 1
        for j, v in enumerate(r):
            cell(x, y, widths[j], v, fill=("#" + LIGHT) if is_total else None,
                 bold=is_total, ha="left" if j == 0 else "center")
            x += widths[j]
    fig.savefig(path, dpi=200)
    plt.close(fig)


def write_circle_screenshots(rep: pd.DataFrame, outdir: Path, d_plain: str) -> dict[str, Path]:
    """Write one per-circle screenshot with rows grouped by Region."""
    try:
        import matplotlib  # noqa: F401
    except ImportError:
        return {}
    head = ["Region"] + SCREENSHOT_BASE_HEAD[1:] + VD_COLS
    out = {}
    for circle in sorted(rep["Circle"].unique()):
        sub = rep[rep["Circle"] == circle]
        rows = add_total(screenshot_summary_rows(summary_numbers(
            sub, sorted(sub["Region"].unique()), by="Region")))
        p = outdir / f"Summary_{safe_name(circle)}_{d_plain}.png"
        save_table_png(p, head, rows, title=circle)
        out[circle] = p
    return out


def write_screenshots(rep: pd.DataFrame, outdir: Path, d_plain: str,
                      grouping: str) -> list[Path]:
    try:
        import matplotlib  # noqa: F401  (only this import is guarded, not the drawing code)
    except ImportError:
        log.warning("Screenshots skipped - run: pip install matplotlib")
        return []
    out = []
    if grouping == "circlewise":
        circles = sorted(rep["Circle"].unique())
        p = outdir / f"Summary_Circle_wise_{d_plain}.png"
        save_table_png(p, SCREENSHOT_BASE_HEAD + VD_COLS,
                       add_total(screenshot_summary_rows(summary_numbers(rep, circles))),
                       title="National")
        out.append(p)
    else:
        for agency in AGENCIES:
            sub = rep[rep["Agency"] == agency]
            rows = add_total(screenshot_summary_rows(summary_numbers(
                sub, sorted(sub["Circle"].unique()))))
            p = outdir / f"Summary_{agency}_{d_plain}.png"
            save_table_png(p, SCREENSHOT_BASE_HEAD + VD_COLS, rows, title=agency)
            out.append(p)
        circles = sorted(rep["Circle"].unique())
        p = outdir / f"Summary_National_{d_plain}.png"
        save_table_png(p, SCREENSHOT_BASE_HEAD + VD_COLS,
                       add_total(screenshot_summary_rows(summary_numbers(rep, circles))),
                       title="National")
        out.append(p)
    return out


# --------------------------------------------------------------------------- 6. orchestration
@dataclass
class BuildResult:
    """Everything the e-mail step needs to know about what was created."""
    report_dt: datetime
    grouping: str = "agencywise"
    files: list = field(default_factory=list)            # every file created
    master: Path | None = None
    agency_files: list = field(default_factory=list)
    summary_pngs: list = field(default_factory=list)     # screenshots for the selected grouping
    national_summary_png: Path | None = None
    circle_outputs: dict = field(default_factory=dict)   # circle -> {"xlsx": Path, "png": Path | None}


COMBINED_REQUIRED = ["To Date", "Circle", "Region", "Cluster Name", "Territory", "House", "DH Code",
                     "ME Code", "MTD Working Days", "MTD Served Days", "MTD Vacant Days",
                     "Checked In", "Checked In After 9 AM", "Checkin Time", "Agency"]


def load_combined_report(path: Path, script_run_time: datetime | None = None) -> tuple[pd.DataFrame, datetime]:
    df = pd.read_excel(path, sheet_name="Report", dtype=str)
    if "User Changed Count" not in df.columns and "User Change Count" in df.columns:
        df["User Changed Count"] = df["User Change Count"]
    if "User Changed Count" not in df.columns:
        raise ValidationError("Combined report is missing the 'User Changed Count' column.")
    missing = [c for c in COMBINED_REQUIRED if c not in df.columns]
    if missing:
        raise ValidationError("Combined report is missing columns: " + ", ".join(missing))
    if df.empty:
        raise ValidationError("Combined report has no rows.")
    if df.duplicated("ME Code").any():
        df = df.drop_duplicates("ME Code")

    report_date = pd.to_datetime(df["To Date"].iloc[0], errors="coerce")
    if pd.isna(report_date):
        raise ValidationError(f"Cannot determine report date from 'To Date': {df['To Date'].iloc[0]!r}")
    dt = report_date.to_pydatetime()

    for c in ["MTD Working Days", "MTD Served Days", "MTD Vacant Days"]:
        df[c] = pd.to_numeric(df[c], errors="coerce")
    df["Vacant Days (total)"] = df["MTD Vacant Days"].fillna(0)
    vacant = df["MTD Vacant Days"].fillna(0)
    df["Absent Days (AD<3)"] = vacant.lt(3).map({True: "Yes", False: "No"})
    df["Vacant Days (VD<3-5)"] = vacant.ge(3).mul(vacant.lt(5)).map({True: "Yes", False: "No"})
    df["Vacant Days (VD<5-7)"] = vacant.ge(5).mul(vacant.lt(7)).map({True: "Yes", False: "No"})
    df["Vacant Days (VD<7-10)"] = vacant.ge(7).mul(vacant.lt(10)).map({True: "Yes", False: "No"})
    df["Vacant Days (VD>10+)"] = vacant.ge(10).map({True: "Yes", False: "No"})
    df["User Changed Count"] = pd.to_numeric(df["User Changed Count"], errors="coerce").fillna(0)
    df["Checked In"] = df["Checked In"].fillna("No")
    df["Checked In After 9 AM"] = df["Checked In After 9 AM"].fillna("No")
    df["Checkin Time"] = df["Checkin Time"].fillna("Not Checked In")
    df.insert(0, "Report Generate Time", format_report_generated_time(
        dt, script_run_time or datetime.now()))
    return df[REPORT_COLS], dt


def write_grouped_outputs(rep: pd.DataFrame, outdir: Path, d_ord: str, d_plain: str,
                          result: BuildResult) -> list[Path]:
    """Create only the selected agency-wise or circle-wise detail files."""
    out = []
    if result.grouping == "agencywise":
        for agency in AGENCIES:
            p = outdir / f"{agency}_ME_Attendance_Report_{d_ord}.xlsx"
            write_agency_file(rep, agency, p)
            out.append(p)
            result.agency_files.append(p)
    else:
        circle_dir = outdir / "Circle_wise"
        circle_dir.mkdir(exist_ok=True)
        for circle in sorted(rep["Circle"].unique()):
            p = circle_dir / f"{safe_name(circle)}_ME_Attendance_Report_{d_ord}.xlsx"
            write_filtered_file(rep[rep["Circle"] == circle], p)
            out.append(p)
            result.circle_outputs[circle] = {"xlsx": p, "png": None}
        circle_pngs = write_circle_screenshots(rep, circle_dir, d_plain)
        for circle, png in circle_pngs.items():
            result.circle_outputs[circle]["png"] = png
        out += list(circle_pngs.values())
    return out


def build(att_path: Path, mtd_path: Path, out_parent: Path, recalc: bool = False,
          grouping: str = "agencywise", script_run_time: datetime | None = None) -> BuildResult:
    att, mtd = load_inputs(att_path, mtd_path)
    dt = parse_report_time(att["Report Generate Time"].iloc[0])
    script_run_time = script_run_time or datetime.now()
    d_plain = f"{dt.day}_{dt:%B}_{dt.year}"
    d_ord = f"{ordinal(dt.day)}_{dt:%B}_{dt.year}"
    outdir = Path(out_parent) / dt.strftime("%Y-%m-%d")
    outdir.mkdir(parents=True, exist_ok=True)

    m = merge_data(att, mtd)
    m["Report Generate Time"] = format_report_generated_time(dt, script_run_time)
    rep = m[REPORT_COLS]

    out = []
    result = BuildResult(report_dt=dt, grouping=grouping)
    master = outdir / f"National_ME_MTD_Attendance_Report_{d_plain}.xlsx"
    write_master(rep, master)
    out.append(master)
    result.master = master
    if recalc:
        recalc_and_verify(master, summary_numbers(rep, sorted(rep["Circle"].unique())))

    out += write_grouped_outputs(rep, outdir, d_ord, d_plain, result)
    result.summary_pngs = write_screenshots(rep, outdir, d_plain, grouping)
    out += result.summary_pngs
    if grouping == "circlewise":
        result.national_summary_png = next(
            (p for p in result.summary_pngs if p.name.startswith("Summary_Circle_wise_")), None)
    else:
        result.national_summary_png = next(
            (p for p in result.summary_pngs if p.name.startswith("Summary_National_")), None)

    log.info("Report time: %s | MTD MEs: %d | Checked in: %d | Absent: %d",
             att["Report Generate Time"].iloc[0], len(rep),
             (rep["Checked In"] == "Yes").sum(), (rep["Checked In"] == "No").sum())
    for f in out:
        log.info("Created: %s", f)
    result.files = out
    return result


# --------------------------------------------------------------------------- 7. e-mail
EMAIL_RE = re.compile(r"^[^@\s,;]+@[^@\s,;]+\.[^@\s,;]+$")


def _clean_addresses(series: pd.Series, sheet: str) -> list[str]:
    """Split cells, trim, drop blanks / invalid / duplicate addresses (with a warning for invalid ones)."""
    seen, out = set(), []
    for cell in series.dropna():
        for addr in re.split(r"[;,\s]+", str(cell)):
            addr = addr.strip()
            if not addr:
                continue
            if not EMAIL_RE.match(addr):
                log.warning("Sheet '%s': ignoring invalid e-mail address %r", sheet, addr)
                continue
            if addr.lower() not in seen:
                seen.add(addr.lower())
                out.append(addr)
    return out


def load_email_lists(path: Path) -> dict[str, dict[str, list[str]]]:
    """{SHEET NAME IN CAPITALS: {"to": [...], "cc": [...]}} - blank rows are ignored."""
    path = Path(path)
    if not path.exists():
        raise FileNotFoundError(f"E-mail list not found: {path}")
    lists = {}
    for name, df in pd.read_excel(path, sheet_name=None, dtype=str).items():
        cols = {str(c).strip().lower(): c for c in df.columns}
        if "to" not in cols:
            log.warning("Sheet '%s' has no 'To' column - ignored.", name)
            continue
        to = _clean_addresses(df[cols["to"]], name)
        cc = _clean_addresses(df[cols["cc"]], name) if "cc" in cols else []
        to_lower = {a.lower() for a in to}
        lists[name.strip().upper()] = {"to": to, "cc": [a for a in cc if a.lower() not in to_lower]}
    return lists


def build_message(subject: str, html: str, to: list[str], cc: list[str],
                  attachments: list[Path], inline_images: list[Path]) -> MIMEMultipart:
    msg = MIMEMultipart("related")
    msg["From"] = GROUP_MAIL
    msg["Subject"] = subject
    msg["To"] = ", ".join(to)
    if cc:
        msg["Cc"] = ", ".join(cc)
    alt = MIMEMultipart("alternative")
    msg.attach(alt)
    alt.attach(MIMEText(html, "html"))
    for i, img_path in enumerate(inline_images):        # referenced in the HTML as cid:img0, cid:img1 ...
        img = MIMEImage(Path(img_path).read_bytes())
        img.add_header("Content-ID", f"<img{i}>")
        img.add_header("Content-Disposition", "inline", filename=Path(img_path).name)
        msg.attach(img)
    for path in attachments:
        part = MIMEBase("application", "octet-stream")
        part.set_payload(Path(path).read_bytes())
        encoders.encode_base64(part)
        part.add_header("Content-Disposition", "attachment", filename=Path(path).name)
        msg.attach(part)
    return msg


def email_html(intro: str, n_images: int, test_banner: str = "") -> str:
    images = "".join(f'<p><img src="cid:img{i}" style="max-width:100%;"></p>' for i in range(n_images))
    banner = (f'<p style="background:#fff3cd;border:1px solid #e0c36a;padding:8px;">{test_banner}</p>'
              if test_banner else "")
    return f"""<html>
<body style="font-family:Segoe UI,Arial,sans-serif;font-size:14px;line-height:1.6;color:#1f2d3d;">
    {banner}
    <p>{intro}</p>
    {images}
    <p>Please note, this is an automated email report. Please do not reply to this email or mark it as spam.</p>
    <p>Regards,<br><b>Cockpit GLM System</b></p>
    <p>----------------------------------</p>
    <p style="color:gray; font-size:12px;">{escape(DISCLAIMER)}</p>
</body>
</html>
"""


def smtp_send(msg: MIMEMultipart, recipients: list[str], password: str) -> None:
    stage = "connecting"
    server = None
    try:
        server = smtplib.SMTP(SMTP_HOST, SMTP_PORT, timeout=60)
        stage = "starting TLS"
        server.starttls()
        stage = "authenticating"
        server.login(FROM_EMAIL, password)
        stage = "submitting message"
        server.sendmail(GROUP_MAIL, recipients, msg.as_string())
    except smtplib.SMTPServerDisconnected as e:
        raise smtplib.SMTPServerDisconnected(
            f"Connection unexpectedly closed while {stage}: {e}"
        ) from e
    finally:
        if server is not None:
            server.close()


def get_smtp_password() -> str | None:
    password = os.environ.get(EMAIL_PASSWORD_ENV, "").replace(" ", "").strip()
    if password:
        return password
    try:
        return getpass.getpass(f"SMTP password for {FROM_EMAIL}: ").replace(" ", "").strip() or None
    except (EOFError, OSError) as e:
        log.error("Could not prompt for SMTP password (%s). Set %s or run from a terminal.",
                  e, EMAIL_PASSWORD_ENV)
        return None


def send_reports(result: BuildResult, email_list: Path, password: str, test_to: str | None = None) -> dict:
    """Send one e-mail per circle, agency, and NATIONAL. One failure never stops the others."""
    lists = load_email_lists(email_list)
    dt = result.report_dt
    date_txt = f"{ordinal(dt.day)} {dt:%B} {dt.year}"
    stats = {"sent": [], "failed": [], "skipped": []}

    jobs = []   # (label, sheet key, subject, intro text, attachments, inline images)
    if result.grouping == "circlewise":
        for circle, f in sorted(result.circle_outputs.items()):
            inline = [f["png"]] if f.get("png") else []
            subject = f"ME Attendance Report - {circle} Circle Till [{date_txt}]"
            intro = (f"Please find the <b>{escape(subject)}</b> attached herewith this email. "
                     "The circle summary screenshot is included below.")
            jobs.append((circle, circle.strip().upper(), subject,
                         intro, [f["xlsx"]], inline))
    else:
        for agency, report_file in zip(AGENCIES, result.agency_files):
            inline = [p for p in result.summary_pngs if p.name.startswith(f"Summary_{agency}_")]
            subject = f"ME Attendance Report - {agency} Agency Till [{date_txt}]"
            intro = (f"Please find the <b>{escape(subject)}</b> attached herewith this email. "
                     "The agency summary screenshot is included below.")
            jobs.append((agency, agency.upper(), subject,
                         intro, [report_file], inline))
    subject = f"National ME MTD Attendance Report Till [{date_txt}]"
    intro = (f"Please find the <b>{escape(subject)}</b> attached herewith this email. "
             "The national summary screenshot is included below.")
    jobs.append(("National", NATIONAL_SHEET, subject,
                 intro, [result.master] + (list(result.agency_files) if NATIONAL_ATTACH_AGENCY_FILES else []),
                 [result.national_summary_png] if result.national_summary_png else []))

    unused = set(lists) - {j[1] for j in jobs}
    if unused:
        log.warning("Recipient sheets with no matching circle (nothing sent for them): %s", sorted(unused))

    for label, key, subject, intro, attachments, inline in jobs:
        entry = lists.get(key)
        if not entry or not entry["to"]:
            reason = "no sheet in the e-mail list" if not entry else "no 'To' address on its sheet"
            log.warning("%s: not sent - %s.", label, reason)
            stats["skipped"].append(label)
            continue
        to, cc = entry["to"], entry["cc"]
        banner = ""
        if test_to:
            banner = (f"<b>TEST MODE</b> - the real recipients would have been:<br>"
                      f"To: {escape(', '.join(to))}<br>Cc: {escape(', '.join(cc) or '-')}")
            subject, to, cc = f"[TEST] {subject}", [test_to], []
        html = email_html(intro, len(inline), banner)
        size_mb = sum(Path(p).stat().st_size for p in attachments) / 1_048_576
        if size_mb > MAX_ATTACHMENT_MB:
            log.error("%s: not sent - attachments are %.1f MB (limit %d MB).", label, size_mb, MAX_ATTACHMENT_MB)
            stats["failed"].append(label)
            continue
        try:
            msg = build_message(subject, html, to, cc, attachments, inline)
            smtp_send(msg, to + cc, password)
            log.info("E-mail sent: %s -> To: %s | Cc: %s", label, ", ".join(to), ", ".join(cc) or "-")
            stats["sent"].append(label)
        except smtplib.SMTPAuthenticationError as e:
            log.error("%s: e-mail FAILED - SMTP server rejected login for %s (%s). Check the SMTP password; "
                      "Google accounts with 2-Step Verification may require an app password.",
                      label, FROM_EMAIL, e.smtp_code)
            stats["failed"].append(label)
        except Exception as e:      # keep going with the remaining circles
            log.error("%s: e-mail FAILED - %s", label, e)
            stats["failed"].append(label)
    log.info("E-mail summary: sent=%d, failed=%d, skipped=%d  %s",
             len(stats["sent"]), len(stats["failed"]), len(stats["skipped"]),
             {k: v for k, v in stats.items() if v and k != "sent"} or "")
    return stats


def find_inputs(folder: Path = Path(".")) -> tuple[Path | None, Path | None]:
    """Pick the two downloads by their column headers (file names do not matter).
    If several match, the most recently modified one is used."""
    att, mtd = [], []
    for f in Path(folder).glob("*.xlsx"):
        if f.name.startswith("~$"):
            continue
        try:
            cols = set(pd.read_excel(f, nrows=0).columns)
        except Exception:
            continue
        if {"MTD Working Days", "Agency"} <= cols and "Checkin Time" not in cols:
            mtd.append(f)
        elif "Checkin Time" in cols and "MTD Working Days" not in cols:
            att.append(f)
    newest = lambda files: max(files, key=lambda p: p.stat().st_mtime) if files else None
    return newest(att), newest(mtd)


def find_combined_input(folder: Path) -> Path | None:
    candidates = []
    for f in Path(folder).glob("*.xlsx"):
        if f.name.startswith("~$"):
            continue
        try:
            wb = load_workbook(f, read_only=True, data_only=True)
            if "Report" not in wb.sheetnames:
                continue
            cols = set(pd.read_excel(f, sheet_name="Report", nrows=0).columns)
            if "User Changed Count" in cols or "User Change Count" in cols:
                candidates.append(f)
        except Exception:
            continue
    return max(candidates, key=lambda p: p.stat().st_mtime) if candidates else None


def parse_args(argv=None) -> argparse.Namespace:
    p = argparse.ArgumentParser(description="Generate the daily ME attendance reports.")
    p.add_argument("files", nargs="*", type=Path,
                   help="ATTENDANCE.xlsx MTD.xlsx, or one combined report (omit to auto-detect)")
    p.add_argument("-o", "--output", type=Path, default=DEFAULT_OUTPUT_DIR,
                   help=f"output parent folder (default: {DEFAULT_OUTPUT_DIR})")
    p.add_argument("--folder", type=Path, default=Path("."), help="where to auto-detect the downloads")
    p.add_argument("--recalc", action="store_true",
                   help="recalculate formulas with LibreOffice and cross-check against pandas")
    p.add_argument("--group-by", choices=("agencywise", "circlewise"),
                   help="create detail files agency-wise or circle-wise (prompts when omitted)")
    p.add_argument("--no-email", action="store_true", help="create the files but do not send any e-mail")
    p.add_argument("--test-to", metavar="ADDRESS",
                   help="send every e-mail only to this address (subject gets [TEST]) instead of the real lists")
    p.add_argument("--email-list", type=Path, default=EMAIL_LIST_FILE,
                   help=f"recipient list workbook (default: {EMAIL_LIST_FILE})")
    p.add_argument("-v", "--verbose", action="store_true")
    return p.parse_args(argv)


def choose_grouping(grouping: str | None) -> str:
    if grouping:
        return grouping
    if not sys.stdin.isatty():
        log.info("No interactive terminal; using agencywise output. Use --group-by to select another mode.")
        return "agencywise"
    while True:
        choice = input("Create detail files agencywise or circlewise? [1=agencywise, 2=circlewise]: ")
        normalized = choice.strip().lower()
        if normalized in {"1", "agency", "agencywise"}:
            return "agencywise"
        if normalized in {"2", "circle", "circlewise"}:
            return "circlewise"
        print("Please enter 1 (agencywise) or 2 (circlewise).")


def main(argv=None) -> int:
    args = parse_args(argv)
    logging.basicConfig(level=logging.DEBUG if args.verbose else logging.INFO,
                        format="%(levelname)s: %(message)s")
    grouping = choose_grouping(args.group_by)
    log.info("Creating %s reports.", grouping)
    combined_path: Path | None = None
    if len(args.files) == 2:
        att_path, mtd_path = args.files
    elif len(args.files) == 1:
        combined_path = args.files[0]
    elif not args.files:
        combined_path = find_combined_input(args.folder)
        if combined_path:
            log.info("Combined report: %s", combined_path)
        else:
            att_path, mtd_path = find_inputs(args.folder)
            if not att_path or not mtd_path:
                log.error("Could not find one combined report or both downloaded files in %s",
                          args.folder.resolve())
                return 1
            log.info("Attendance file: %s", att_path)
            log.info("MTD file       : %s", mtd_path)
    else:
        log.error("Give one combined report, both files (attendance then MTD), or none for auto-detect.")
        return 2
    script_run_time = datetime.now()
    try:
        if combined_path is not None:
            rep, dt = load_combined_report(combined_path, script_run_time)
            d_plain = f"{dt.day}_{dt:%B}_{dt.year}"
            d_ord = f"{ordinal(dt.day)}_{dt:%B}_{dt.year}"
            outdir = args.output / dt.strftime("%Y-%m-%d")
            outdir.mkdir(parents=True, exist_ok=True)
            out = []
            result = BuildResult(report_dt=dt, grouping=grouping)
            master = outdir / f"National_ME_MTD_Attendance_Report_{d_plain}.xlsx"
            write_master(rep, master)
            out.append(master)
            result.master = master
            out += write_grouped_outputs(rep, outdir, d_ord, d_plain, result)
            result.summary_pngs = write_screenshots(rep, outdir, d_plain, grouping)
            out += result.summary_pngs
            if grouping == "circlewise":
                result.national_summary_png = next(
                    (p for p in result.summary_pngs if p.name.startswith("Summary_Circle_wise_")), None)
            else:
                result.national_summary_png = next(
                    (p for p in result.summary_pngs if p.name.startswith("Summary_National_")), None)
            log.info("Report date: %s | MTD MEs: %d | Checked in: %d | Absent: %d",
                     dt.strftime("%Y-%m-%d"), len(rep),
                     (rep["Checked In"] == "Yes").sum(), (rep["Checked In"] == "No").sum())
            for f in out:
                log.info("Created: %s", f)
            result.files = out
            if args.recalc:
                recalc_and_verify(master, summary_numbers(rep, sorted(rep["Circle"].unique())))
        else:
            result = build(att_path, mtd_path, args.output, recalc=args.recalc,
                           grouping=grouping, script_run_time=script_run_time)
    except ValidationError as e:
        log.error("Input validation failed:%s", e)
        return 1
    except PermissionError as e:
        log.error("%s", e)
        return 1

    if args.no_email:
        log.info("E-mail skipped (--no-email).")
        return 0
    password = get_smtp_password()
    if not password:
        log.error("Files created, but e-mails NOT sent: no SMTP password was provided.")
        return 1
    try:
        stats = send_reports(result, args.email_list, password, test_to=args.test_to)
    except Exception as e:
        log.error("Files created, but e-mails NOT sent: %s", e)
        return 1
    return 1 if stats["failed"] else 0


if __name__ == "__main__":
    sys.exit(main())
