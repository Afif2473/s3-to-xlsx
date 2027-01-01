# Offline daily import

Milestone 1 creates one new local XLSX per trial. Use a separate empty output
folder on a local filesystem supporting hard links (e.g. NTFS). Keep existing
reports and templates elsewhere. There is no Excel, C# or AWS dependency.

## Try the synthetic example

From the repository root with standard Python 3.12 and approved packages,
run these PowerShell commands. Copy the configuration only on first use.

```powershell
Set-Location python-cli
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
if (-not (Test-Path -LiteralPath .\config.json)) {
    Copy-Item -LiteralPath .\config.example.json -Destination .\config.json
}
.\.venv\Scripts\python.exe -m unittest discover -s tests -v
.\.venv\Scripts\python.exe s3_to_excel.py --csv samples/day.csv --date 2026-12-20 --check
.\.venv\Scripts\python.exe s3_to_excel.py --csv samples/day.csv --date 2026-12-20
```

1. Expect CHECKED, 2 rows and RevenueMYR=400.00 with no report created.
2. Expect SAVED. Open reports\December 2026.xlsx in Excel. On tab 20,
   check that B2 shows 00008 and the status bar sum for C2:C3 is 400.00.
   Row 1 should be frozen with filters.
3. Close without saving and repeat the last command. Expect CONFLICT
   and exit 5. Keep the original. Use another empty output directory for a new trial.

## Input and safety

Use --config to select another JSON file. Relative output paths start at
that file's directory. CSV paths start at the working directory. Supported
workbook patterns are {MMMM} {yyyy}.xlsx and Sales-{yyyy}-{MM}.xlsx.
Choose {dd} or {d} for day tabs. Keep one naming convention per directory.

Supply a UTF-8 CSV with unique headers and an explicit YYYY-MM-DD date.
All configured fields are required. Every date must match exactly.
Amounts allow an optional minus, 1 to 13 integer digits and up to two
fractional digits. Confirm this provisional policy before production.
Other fields remain literal text and empty optional cells remain blank.
Limits are 64 MiB, 256 columns, 4 million data cells and 1,048,573 data rows.

Check mode validates input and checks for an existing target or Excel owner
file. It does not test write permissions. Import verifies the temporary file
before creating the target atomically. Exit codes are 0 success, 2 usage or
config, 3 unreadable source, 4 invalid data, 5 conflict and 6 save or verification
failure. No corrections, merging, live editing or macro support yet.

## Handover

Next is milestone 2, verifying ownership and edits before reruns, adding days
and handling corrections with backups. For milestone 3 the analyst workflow
uses a fixed S3 folder per the maintainer. Configure the prefix locally and
derive the exact key from the confirmed naming rule. The supplied macro file
was empty during implementation. Confirm the actual layout before connecting.
Keep credentials outside this project.
