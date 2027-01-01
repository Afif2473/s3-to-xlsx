# Offline daily import

Milestone 2 updates one closed XLSX per month. Use a separate empty output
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
3. Close without saving and repeat the last command. Expect UNCHANGED
   and identical file bytes. For a milestone 1 report, run its original CSV
   first. Expect one SAVED to upgrade checksums and a backup, then UNCHANGED.

## Test corrections on synthetic data

From python-cli with the sample December report closed, run the following.
Use a fresh test directory for each trial. The commands create temporary CSVs
inside a new folder in the Windows temporary directory.

```powershell
$python = ".\.venv\Scripts\python.exe"
$trial = New-Item -ItemType Directory -Path (Join-Path $env:TEMP ([guid]::NewGuid().ToString()))
$sample = Get-Content samples/day.csv
$sample -replace '2026-12-20','2026-12-17' | Set-Content "$trial\17.csv" -Encoding ascii
$sample[0..1] | Set-Content "$trial\short.csv" -Encoding ascii
& $python s3_to_excel.py --csv "$trial\17.csv" --date 2026-12-17
& $python s3_to_excel.py --csv "$trial\short.csv" --date 2026-12-20
& $python s3_to_excel.py --csv "$trial\short.csv" --date 2026-12-20 --replace --check
& $python s3_to_excel.py --csv "$trial\short.csv" --date 2026-12-20 --replace
```

Expect SAVED, CONFLICT, CHECKED and SAVED. Open the report. Tabs should be
17 then 20. Day 17 retains both records and day 20 has only 00008 and 150.00.
With Excel open, repeat the last command and expect CONFLICT. On a disposable
trial, edit B2, save and close. Even with --replace the import should stop.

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

Check mode validates the CSV and report without taking a write lock or testing
write permissions. Any source byte change requires --replace for an existing
day. It cannot override a managed cell change. Keep the column settings stable.
Only plain reports created here are supported. Extra sheets, templates,
macros and live editing are unsupported. Checksums detect accidental changes.

Close Excel before importing. Writers lock both supported names, verify every
managed day after staging and recheck the original before atomic publication.
Use a private folder. Each update retains a read-only *.bak.xlsx copy of the
prior report. Keep backups under the same access controls as sales data.
To recover, close Excel, preserve the current file separately, copy the desired
backup to the original filename, remove the read-only attribute from the copy
and verify with --check using the corresponding CSV. After a crash, confirm no
import is running before clearing any leftover .xlsx.lock files.

Exit codes are 0 success, 2 usage or config, 3 unreadable source, 4 invalid
data, 5 conflict and 6 save or verification failure.

## Handover

Milestone 3 adds S3 with stubbed requests first. The analyst macro uses fixed
prefixes with date partitions and multiple hourly downloads. Confirm which
export supplies the daily CSV and its exact key before live testing. Keep
credentials in the approved AWS provider outside this project.
