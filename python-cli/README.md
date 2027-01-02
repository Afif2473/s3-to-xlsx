# Sales imports from S3 or local CSVs

For the 17-file analyst package, follow the [seven-step setup guide](SETUP.md).
For the full Windows pilot package, follow the [deployment guide](DEPLOYMENT.md).
For hourly sales, dipping and receiving, see the [hourly workflow](HOURLY.md).
For unattended Windows runs, see [automation setup and testing](AUTOMATION.md).
Use the [manual acceptance checklist](MANUAL_TESTS.md) to test Excel, recovery
and live S3 delivery without changing recurring tasks.
Use --hourly for separate snapshots. The daily and monthly commands below
continue to require complete daily exports.

The CLI updates one XLSX per month. Closed-file mode is the default.
Windows users can opt into [live daily updates](AUTOMATION.md#live-daily-updates).
Use a separate empty output
folder on a local filesystem supporting hard links (e.g. NTFS). Keep existing
reports and templates elsewhere. Offline tests need no AWS account or Excel.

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

### Outlet sales

Use `automation.py init --outlet` for compact job settings. The importer also
recognizes the exact 20-column outlet header with existing full configurations.
No manual column mapping is needed. Keep the original complete daily export
separate from the hourly files. A known hourly filename is rejected as daily.

| Columns | Rules |
| --- | --- |
| outlet_id, site_id, station | Literal text. Only outlet_id must be populated. |
| start_date, end_date | Ordered local YYYY-MM-DD HH:MM:SS values within the requested day and, for hourly imports, hour. Daily also accepts paired YYYY-MM-DD values at midnight. Both may be empty only when every activity field is zero. |
| txn_ron95, txn_ron97, txn_dd, txn_de, txn_cstore, qty_cstore | Whole numbers up to 15 digits |
| amt_ron95, amt_ron97, amt_dd, amt_de, amt_cstore | Amounts with up to two decimal places |
| vol_ron95, vol_ron97, vol_dd, vol_de | Volumes with up to three decimal places and 12 integer digits |

All 20 columns are required. Order is preserved. Missing numeric values,
overprecision and malformed timestamps stop the batch. Dates are Excel date/time
cells. Only the five amounts contribute to the displayed monetary totals.
Keep a separate workbook for each schema. Changing to compact settings starts
a separate recovery history. Resolve outstanding old periods before switching.

### Generic sales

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

Close the report for corrections, month backfill and normal closed-file imports.
Closed-file writers lock both supported names, verify every
managed day after staging and recheck the original before atomic publication.
On Windows, generate the report under the account that will open it in Excel.
Files staged by a sandbox or separate runner can retain private permissions.
If Excel reports an invalid file format, try Get-FileHash on the exact path
in PowerShell under your Excel account. An access denial indicates a permissions
problem. Check access before attempting workbook repair.
Use a private folder. Each update retains a read-only *.bak.xlsx copy of the
prior report. Keep backups under the same access controls as sales data.
To recover, close Excel, preserve the current file separately, copy the desired
backup to the original filename, remove the read-only attribute from the copy
and verify with --check using the corresponding CSV. After a crash, confirm no
import is running before clearing any leftover .xlsx.lock files.

Exit codes are 0 success, 2 usage or config, 3 unreadable source, 4 invalid
data, 5 conflict and 6 save or verification failure.

## Test S3 with a synthetic daily object

From python-cli, update the existing virtual environment and run the offline
tests. The S3 tests use unsigned stubbed responses with network connections blocked.

```powershell
$python = ".\.venv\Scripts\python.exe"
& $python -m pip install -r requirements.txt
& $python -m unittest discover -s tests -v
if (-not (Test-Path .\config.s3.json)) {
    Copy-Item config.example.json config.s3.json
}
```

1. Use an authorized test bucket with the synthetic December 20 CSV already
   present. With the demo layout the exact object key is
   `1/csv/daily-sales/day/year=2026/month=12/dailysales_2026-12-20_2026-12-20.csv`.
   The CLI only calls GetObject. It never uploads or lists objects.
2. Edit the ignored config.s3.json. Set bucket (name only), region and
   output_dir (use reports-s3 to isolate the test). Set aws_profile to an
   approved local profile name or leave null for the default credential chain.
   Sign in through the approved provider before running. Keep keys and session
   tokens out of JSON, commands and workbooks. The example bucket is blocked.
3. Keep the fixed prefix ending in / or use an empty prefix for the root.
   The key pattern accepts {yyyy}, {MM}, {dd} and {date} (YYYY-MM-DD).
   Run the first command alone. Expect CHECKED with the correct date, tab and
   totals and no file written. For the full generator fixture the reference is
   2,676 rows and RM 245,632.37. For samples/day.csv expect 2 rows and RM 400.
4. Once checked, run the second command twice. Expect SAVED then UNCHANGED.

```powershell
& $python s3_to_excel.py --config config.s3.json --date 2026-12-20 --check
& $python s3_to_excel.py --config config.s3.json --date 2026-12-20
```

### Interactive IAM user keys

For a one-time sign-in, run this in an interactive PowerShell terminal.

```powershell
.\.venv\Scripts\python.exe s3_to_excel.py --config config.s3.json --prompt-aws --date 2026-12-20 --check
```

Enter the access key ID, then the secret access key. Input stays hidden.
Press Enter at the token prompt for IAM user keys. For temporary credentials,
enter the matching session token. This option overrides the profile for one
run and keeps credentials in memory. Never enter keys on the command line
or in config files. Remove --check to import after checking the totals.
Each invocation prompts again. Use --prompt-aws only for S3.

Omit --date for yesterday in the configured timezone. Omit --config to use
config.json beside the script. Existing offline configs still support --csv.
S3 checks download and validate the entire object in memory. Both declared and
streamed sizes must fit max_bytes (up to 64 MiB). Transient downloads get up
to three attempts. Exit 3 covers missing objects, denied access, expired
sessions and download failures. A denial cannot confirm whether a key exists.

## Compare the synthetic December reports

From python-cli, run the milestone 4 comparison offline with the repository's
generator. It generates three days in a temporary directory, imports 20, 17,
19 and 20 again, and compares every reopened row with its source. Expect OK.
The repeat must leave the workbook byte-for-byte unchanged.

```powershell
.\.venv\Scripts\python.exe -m unittest discover -s tests -p test_demo.py -v
```

For a manual Excel check, use the existing local quarter fixtures under
aws-demo/sales-q4-2026. Use a new folder name if demo-validation already exists.

```powershell
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory demo-validation | Out-Null
Copy-Item config.example.json demo-validation/config.json
$folder = '../aws-demo/sales-q4-2026/1/csv/daily-sales/day/year=2026/month=12'
foreach ($day in '20','17','19','20') {
    $date = "2026-12-$day"
    $csv = "$folder/dailysales_${date}_${date}.csv"
    .\.venv\Scripts\python.exe s3_to_excel.py --config demo-validation/config.json --csv $csv --date $date
    if ($LASTEXITCODE -ne 0) { throw "Import failed for $date" }
}
Invoke-Item '.\demo-validation\reports\December 2026.xlsx'
```

Expect three SAVED messages followed by UNCHANGED. Check the visible tabs
in this order. Select the indicated revenue cells and check Count and Sum
in Excel's status bar. StationID in column D should retain five digits.

| Tab | Revenue range | Count | Sum (MYR) |
| --- | --- | ---: | ---: |
| 17 | J2:J2669 | 2,668 | 249,120.96 |
| 19 | J2:J2667 | 2,666 | 249,591.38 |
| 20 | J2:J2677 | 2,676 | 245,632.37 |

## Backfill a complete past month

Run from python-cli. Use the same local config.s3.json and authorized account
as for a single day. Check the output directory first. Keep demo reports
separate from business reports. For a profile, omit --prompt-aws.

```powershell
$python = ".\.venv\Scripts\python.exe"
& $python s3_to_excel.py --config config.s3.json --month 2026-12 --prompt-aws --check
& $python s3_to_excel.py --config config.s3.json --month 2026-12 --prompt-aws
```

Run the check first. It fetches each exact key, including days already in
the report. Each invocation has one sign-in and downloads the month anew.
For December expect 31 daily files. Review the count, total and destination
before running the write command. An identical rerun returns UNCHANGED.
Missing dates are listed on exit 3. Check permissions separately if access
is denied. Fix invalid CSVs at the source or in an authorized staging area.
Retry the full month after resolving the issue.

The configured timezone determines whether the month has ended. Every calendar
day needs a nonempty daily CSV with the same ordered headers. The four million
data cell limit applies to the combined batch. Each file is limited to 64 MiB.
All dates are validated before the report is loaded. A successful update
saves once, verifies every managed day and publishes one workbook. A failed
month cannot roll back a different month already published.

If a previous day's export changed, review it with --date and --check.
Prefer a single authorized --date correction with --replace, then rerun
the month. Monthly --replace authorizes **all changed sources** for that
month. Preview with --replace --check first. Manual edits still block writes.
To restore a prior report, follow the backup steps under Input and safety.

### Repeat the quarter test without AWS

Use the repository's synthetic quarter. If fixtures are absent, run
`& .\.venv\Scripts\python.exe ..\aws-demo\generate_sales.py` first.
Choose a fresh folder for a first run. Reuse the same folder to test repeats.

```powershell
$python = ".\.venv\Scripts\python.exe"
if (-not (Test-Path quarter-validation)) {
    New-Item -ItemType Directory quarter-validation | Out-Null
    Copy-Item config.example.json quarter-validation/config.json
}
foreach ($month in '10','11','12') {
    $folder = "../aws-demo/sales-q4-2026/1/csv/daily-sales/day/year=2026/month=$month"
    & $python s3_to_excel.py --month "2026-$month" --csv-dir $folder --config quarter-validation/config.json
    if ($LASTEXITCODE -ne 0) { throw "Import stopped in month $month" }
}
```

Local --csv-dir expects dailysales_YYYY-MM-DD_YYYY-MM-DD.csv with the same
date twice. Open the three files in quarter-validation/reports. Check visible
tabs run from 01 to the month's last day, in order. On December tab 20,
select J2:J2677 and check the Excel status bar sum of RM 245,632.37.
Close the workbooks without saving before rerunning.

| 2026 month | Days | Transactions | Revenue (MYR) |
| --- | ---: | ---: | ---: |
| October | 31 | 82,856 | 7,633,385.17 |
| November | 30 | 80,146 | 7,365,054.66 |
| December | 31 | 82,877 | 7,626,779.43 |
| Quarter | 92 | 245,879 | 22,625,219.26 |

## Handover

Never substitute an individual hour for a daily file.
The maintainer verified the live AWS demo check. Milestone 4 passed offline
with 8,010 transactions and RM 744,344.71 across the three dates. Milestone 5
passed all 30 tests. Desktop Excel opened all three local quarter reports
read-only and confirmed tab order, numeric revenue counts and the totals above.
The December Python process reached about 422 MiB of resident memory during
the fresh import. Larger inputs and updates to populated months may need more.
The hourly pilot passed the expanded 36-test suite. Desktop Excel verified the
22-hour synthetic snapshot. Synthetic S3 trials covered scheduled daily and
hourly retrieval, live daily Excel insertion and delayed receiving recovery.
An hourly outlet CSV passed an in-memory workbook round trip. Daily outlet
files and live Excel insertion were tested with synthetic data. Company daily
and fuel files, company S3 access, full-month S3 backfill and templates remain
unverified.
