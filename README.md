# Daily Attendance Automation

This project generates daily Management Executive (ME) attendance reports from Excel attendance and MTD roster data. It combines the inputs by ME Code and creates a national report, agency-wise and circle-wise reports, and summary images. The goal is to automate the daily reporting and distribution process.

## Requirements

- Python 3.10 or later
- pandas
- openpyxl
- matplotlib (optional; required for summary PNG images)

Install the Python dependencies:

```powershell
python -m pip install pandas openpyxl matplotlib
```

## Input files

The script accepts either:

1. **Two Excel files**: the daily attendance download and the MTD roster download.
2. **One combined Excel report**: a workbook with a `Report` sheet.

The attendance download should include `Report Generate Time`, `ME Code`, `Checked In`, `Checked In After 9 AM`, and `Checkin Time`.

The MTD roster should include `ME Code`, `Circle`, `Region`, `Cluster Name`, `Territory`, `House`, `DH Code`, `MTD Working Days`, `MTD Served Days`, `Vacant Days (total)`, `Agency`, and the vacant-day category columns.

The combined workbook must have a `Report` sheet and the columns used by the script, including `To Date`, the circle and roster fields, `MTD Vacant Days`, attendance status/time fields, and `Agency`. For the changed-count field, either `User Changed Count` or `User Change Count` is accepted.

When auto-detecting files, place the input `.xlsx` files in the folder being searched. The script selects the most recently modified matching attendance and MTD files, or a matching combined report.

## Run the script

Run commands from the project folder.

Auto-detect the inputs in the current folder:

```powershell
python updated_daily_attendance_automation_circlewise.py
```

Pass the two downloads explicitly:

```powershell
python updated_daily_attendance_automation_circlewise.py "Attendance.xlsx" "MTD.xlsx"
```

Pass a combined report:

```powershell
python updated_daily_attendance_automation_circlewise.py "Combined_Report.xlsx"
```

Select an input folder or a different output folder:

```powershell
python updated_daily_attendance_automation_circlewise.py --folder "C:\Reports\Input" --output "C:\Reports\Output"
```

Both **agency-wise** and **circle-wise** reports are always created. The legacy `--group-by` option is accepted for compatibility but does not limit the output.

Useful options:

| Option | Description |
| --- | --- |
| `--folder PATH` | Folder used for automatic input detection (default: current folder). |
| `-o PATH`, `--output PATH` | Output parent directory. |
| `--email-list PATH` | Recipient workbook (defaults to `Report_Email_list.xlsx` beside the script). |
| `--no-email` | Generate reports without sending email. |
| `--test-to ADDRESS` | Route every generated email to one test address instead of the real recipients. |
| `--recalc` | Recalculate workbook formulas with LibreOffice, if installed, and compare the summary totals. |
| `-v`, `--verbose` | Enable verbose logging. |

## Generated files

Files are written under `<output>/<report date YYYY-MM-DD>/`:

- `National_ME_MTD_Attendance_Report_<date>.xlsx` — detailed `Report` sheet and national/circle summary plus agency summaries.
- `IMS_ME_Attendance_Report_<date>.xlsx` and `Asiatic_ME_Attendance_Report_<date>.xlsx`.
- `Circle_wise/` — one detail workbook and one summary PNG for each circle.
- National, IMS, and Asiatic summary PNG images.

ME Codes in the master and detail workbooks are sorted A–Z. Summary tables show Total Allocated ME, Total Checked In, Checked In On Time (Within 9 AM), Checked In Late (After 9 AM), absent/not-checked-in count, and User Changed Count. On-time and late counts are based on the attendance file's `Checked In After 9 AM` flag and only include MEs whose `Checked In` value is `Yes`. The Excel Summary sheet and national summary PNG also include the absent/vacant-day (AD/VD) categories; agency-wise and circle-wise summary PNGs show the attendance and User Changed Count fields.

## Version history

### v1.1.0 — 2026-12-14

- Updated the national, agency, and circle summary layouts to show the required attendance and User Changed Count fields.
- Kept absent/vacant-day (AD/VD) logic in the Excel Summary sheet and national summary PNG.
- Removed AD/VD logic columns from agency-wise and individual circle-wise summary PNGs.

### v1.1.1 — 2026-12-14

- Made the checked-in summary heading use the report's `Report Generate Time`, displaying hours and minutes without seconds.

### v1.1.2 — 2026-12-14

- Added a Total Checked In count and split attendance summaries into on-time (within 9 AM) and late (after 9 AM) counts.
- Updated the national, agency, circle, and screenshot summaries to use the new attendance columns.

## Email setup

Email is sent automatically after report generation unless `--no-email` is used. The script sends a national email plus one email per agency and circle.

Recipients are read from the configured recipient workbook. It should have a sheet for each circle, `IMS`, `Asiatic`, and `NATIONAL`. Each sheet needs a `To` column and may also have a `Cc` column. Cells may contain multiple addresses separated by commas or semicolons.

Agency-wise and circle-wise emails use the following format:

- Subject: `<Agency or Circle> ME Daily Attendance Report (<day> <month> - <year>)`
- Opening: `Dear Concern,`
- Body: `Please find attached the ME Daily Attendance Report (<day> <month> - <year>) for your respective agency/circle.`
- The appropriate agency or circle summary screenshot is embedded below the body.
- The email body includes `Please note, This is an automated email report. Please do not reply to this email or mark it as spam.`, followed by `Regards` and `Cockpit GLM System`.

Examples:

- `IMS ME Daily Attendance Report (15th December - 2026)`
- `CHITTAGONG ME Daily Attendance Report (15th December - 2026)`

The script uses Gmail SMTP with STARTTLS. It authenticates as the configured sender account and displays the configured group mailbox as the sender. Provide an authorized Gmail App Password through the `ATTENDANCE_EMAIL_PASSWORD` environment variable; the script does not prompt for or store the password.

For the current PowerShell session:

```powershell
$env:ATTENDANCE_EMAIL_PASSWORD = "YOUR_NEW_GMAIL_APP_PASSWORD"
python updated_daily_attendance_automation_circlewise.py "Combined_Report.xlsx"
```

Remove the variable from the current PowerShell session when finished:

```powershell
Remove-Item Env:ATTENDANCE_EMAIL_PASSWORD
```

Never put an App Password in the source code, recipient workbook, or Git repository. If a password has been exposed, revoke it and generate a replacement. `--test-to` is recommended before sending to the full recipient list.

## Configuration

Default output, recipient workbook, sender account, group mailbox, and SMTP settings are defined near the top of `updated_daily_attendance_automation_circlewise.py`. Prefer environment variables or a private recipient workbook for sensitive values; do not commit credentials.
