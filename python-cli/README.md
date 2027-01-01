# Daily CSV import from S3 or a local file

The CLI updates one closed XLSX per month. Use a separate empty output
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

## Handover

Milestone 3 implements a single daily export. The analyst macro uses several
hourly exports with different partitions. Confirm a complete daily object
exists before production use. Never substitute an individual hour for a day.
Live AWS permissions require a separate test. Milestone 4 compares against
the repository's generated sales fixtures.
