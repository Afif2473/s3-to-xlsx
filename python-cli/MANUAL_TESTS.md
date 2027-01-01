# Manual acceptance checklist

Use Windows PowerShell from C:\s3-to-xlsx\python-cli. Run one block at a
time in the same window. Use the existing [virtual environment](README.md).
Start with sections 1-5 offline. Only sections 6-9 use S3. Mark a case passed
only after confirming its expected result. If an unexpected write occurs,
stop and keep the files for inspection.

## 1. Start a clean trial

Close any other December 2026.xlsx workbook. Do not close unrelated unsaved
work. A unique directory keeps existing reports and the recovery database
out of the test. Do not switch on the regular jobs for these tests.

```powershell
Set-Location C:\s3-to-xlsx\python-cli
$py = ".\.venv\Scripts\python.exe"
$case = Join-Path $PWD ("manual-" + [guid]::NewGuid().ToString('N').Substring(0,8))
New-Item -ItemType Directory -Path $case -ErrorAction Stop | Out-Null
$cfg = Join-Path $case "config.json"
Copy-Item config.example.json $cfg
$book = Join-Path $case "reports\December 2026.xlsx"
$sample = Get-Content samples/day.csv
$day = @('s3_to_excel.py','--config',$cfg,'--date','2026-12-20','--csv')
$case
& $py automation.py status
```

- [ ] Record the folder and both task states. Already enabled jobs may still
  run against their usual sources. The checks below use separate paths.
- [ ] Optional baseline: run `& $py -m unittest discover -s tests -v`.
  Expect OK. These are automated checks, separate from the Excel tests.

## 2. Daily report, data types and duplicates

```powershell
& $py @day samples/day.csv --check
Test-Path $book
```

- [ ] CHECKED, 2 rows, RM 400.00. Test-Path returns False.

```powershell
& $py @day samples/day.csv
$hash = (Get-FileHash $book).Hash
& $py @day samples/day.csv
(Get-FileHash $book).Hash -eq $hash
Invoke-Item $book
```

- [ ] SAVED, UNCHANGED, True. Excel opens without a repair warning. Tab 20
  shows 00008 in B2. Select C2:C3. The status bar sum is 400. The header
  is frozen and has filter arrows.
- [ ] With the workbook still open, run `& $py @day samples/day.csv`.
  Expect CONFLICT (exit 5). Close Excel without saving. Repeat and expect
  UNCHANGED. Check `$LASTEXITCODE` immediately after a Python command.

### Optional live daily test

The lock check above uses the default closed-only mode. For a separate live
trial, close any other January 2027.xlsx. In the same PowerShell window run:

```powershell
& $py live_demo.py --interval 15
```

- [ ] Excel opens a new synthetic January report under live-demo. Look for 01,
  select B2 without editing, return to PowerShell and press Enter. Switch back
  to Excel and keep it open. No S3 connection or scheduler changes are needed.
- [ ] After about 15 seconds tab 02 appears, then 03 after another interval.
  The selected tab stays active. The final repeat prints UNCHANGED.
  Expect three visible tabs with totals 400, 500 and 600 in column C.
  Close and reopen the file from the path printed by the demo. All tabs persist.
- [ ] For a separate protection trial, rerun the demo, change an unused cell
  on 01 before pressing Enter and leave the edit unsaved. Expect CONFLICT,
  no new tab and your edit still present. Close the demo without saving.
  The demo stops on conflict. Scheduled runs use the [retry queue](AUTOMATION.md).

## 3. Bad input, backdated arrival and formula protection

```powershell
$bad = Join-Path $case "bad.csv"
$sample -replace '250.00','NaN' | Set-Content $bad -Encoding ascii
& $py @day $bad --replace
$LASTEXITCODE
@($sample[0],$sample[1],$sample[2].Replace('12-20','12-19')) | Set-Content $bad -Encoding ascii
& $py @day $bad --replace
$LASTEXITCODE
(Get-FileHash $book).Hash -eq $hash
```

- [ ] Both commands reject the batch with exit 4. The hash comparison is True.

```powershell
@('SaleDate,StationID,RevenueMYR,Note','2026-12-17,00008,150.00,=1+1','2026-12-17,12345678901234567890,250.00,"East, West"') | Set-Content "$case\17.csv" -Encoding ascii
& $py s3_to_excel.py --config $cfg --date 2026-12-17 --csv "$case\17.csv"
Invoke-Item $book
```

- [ ] Tabs are 17 then 20. On 17, D2 displays literal =1+1, not 2.
  D3 contains East, West in one cell and B3 retains all 20 digits.
  Day 20 still totals 400. Close without saving.

## 4. Corrections, backups and manual edits

```powershell
$short = Join-Path $case "short.csv"
$sample[0..1] | Set-Content $short -Encoding ascii
$before = (Get-FileHash $book).Hash
& $py @day $short
& $py @day $short --replace --check
(Get-FileHash $book).Hash -eq $before
& $py @day $short --replace
$backup = Get-ChildItem "$case\reports" -Filter '*.bak.xlsx' | Where-Object { (Get-FileHash $_.FullName).Hash -eq $before }
$backup.Name
Invoke-Item $book
```

- [ ] Expect CONFLICT, CHECKED, True, SAVED and one matching backup.
  Day 20 now has one transaction for 150. Row 3 is blank. Day 17 is intact.
- [ ] **Only in this disposable workbook**, change B2 on 20 to EDITED, save
  and close. Keep the Excel file format as XLSX.

```powershell
$edited = (Get-FileHash $book).Hash
& $py @day samples/day.csv --replace
(Get-FileHash $book).Hash -eq $edited
Copy-Item -LiteralPath $backup.FullName -Destination "$case\restore-test.xlsx"
Invoke-Item "$case\restore-test.xlsx"
```

- [ ] CONFLICT and True. The independent restore copy opens with the two
  original transactions on day 20. Close without saving. Some Excel versions
  add unsupported workbook parts on save. Refusal protects the file in either case.

## 5. Local hourly and monthly integrity

```powershell
$inputFolder = Join-Path $case "hours"
& $py demo_hourly.py $inputFolder
$hours = @('s3_to_excel.py','--config',$cfg,'--hourly','--date','2026-12-20','--csv-dir',$inputFolder)
& $py @hours --through-hour 21
& $py @hours --through-hour 21
& $py @hours --through-hour 23
Test-Path "$case\reports\hourly\2026-12-20_23"
Invoke-Item "$case\reports\hourly\2026-12-20_21"
```

- [ ] Uses the [synthetic quarter fixture](README.md). Expect SAVED,
  UNCHANGED, rejection of empty hour 22, then False. The 21 folder has
  22 sales CSVs, one dipping CSV, one receiving CSV and one XLSX.
  Open the XLSX. Tabs 0 through 21 contain only the matching hour in B.
  Expect 2,676 sales totaling RM 245,632.37 in the CLI. Close it.

```powershell
$month = Join-Path $case "feb"
New-Item -ItemType Directory $month | Out-Null
foreach ($i in 1..27) {
    $date = '2026-02-{0:D2}' -f $i
    $sample -replace '2026-12-20',$date | Set-Content "$month\dailysales_${date}_${date}.csv" -Encoding ascii
}
$feb = @('s3_to_excel.py','--config',$cfg,'--month','2026-02','--csv-dir',$month)
& $py @feb
Test-Path "$case\reports\February 2026.xlsx"
$sample -replace '2026-12-20','2026-02-28' | Set-Content "$month\dailysales_2026-02-28_2026-02-28.csv" -Encoding ascii
& $py @feb
& $py @feb
```

- [ ] First run lists February 28 as missing and Test-Path returns False.
  Then SAVED and UNCHANGED. Open February 2026.xlsx in the trial reports.
  Verify 28 ordered tabs 01-28, 56 transactions and RM 11,200 in the CLI.

### Exercise Windows and hard-to-reproduce failures offline

```powershell
& $py automation.py test
& $py -m unittest discover -s tests -p test_recovery.py -v
```

- [ ] Windows launches two temporary offline tasks. Both pass and are removed.
  The recovery tests simulate midnight, downtime, interruption, blocked files,
  network errors, retry exhaustion and changed sources. Expect OK. Do not
  deliberately cut the PC network, alter its clock or terminate live jobs.

## 6. Live S3 trial with receiving deliberately withheld

Use only your private test bucket, an authorized uploader and the dedicated
read-only credentials described in [automation setup](AUTOMATION.md). No
credentials belong in PowerShell commands. The simulator inherits the bucket
and provider from automation/daily.json. Verify that bucket is your test bucket.
Run sections 6-9 on the same reporting date. Keep the PC awake and signed in.
Each S3 check performs real object reads. Never delete an existing object to
simulate a missing input.

```powershell
$trial = Join-Path $case "live"
& $py vendor_simulator.py prepare --folder $trial
$live = Join-Path $trial "config.json"
$settings = Get-Content $live -Raw | ConvertFrom-Json
$settings | Select-Object bucket,region,timezone,credential_provider
$settings | Add-Member -NotePropertyName retry_minutes -NotePropertyValue 3 -Force
$settings | ConvertTo-Json -Depth 6 | Set-Content $live -Encoding UTF8
$tree = Get-ChildItem "$trial\upload" -Directory | Select-Object -First 1
$first = Join-Path "$trial\first" $tree.Name
New-Item -ItemType Directory "$first\1\csv" -Force | Out-Null
Copy-Item "$($tree.FullName)\1\csv\daily-sales" "$first\1\csv" -Recurse
Copy-Item "$($tree.FullName)\1\csv\fuel-dipping" "$first\1\csv" -Recurse
(Get-ChildItem $first -Recurse -File).Count
Invoke-Item "$trial\first"
```

- [ ] Expect **98 files**. In the S3 console at the test bucket root choose
  Upload, Add folder. Select the **vendor-trial-... folder inside first**.
  Upload that folder only. Confirm the new path is vendor-trial-.../1/csv/.
  There should be daily-sales and fuel-dipping, with no fuel-receiving yet.

```powershell
& $py vendor_simulator.py check --folder $trial
Test-Path "$trial\reports"
```

- [ ] Daily CHECKED with 48 rows and RM 9,600. Hourly reports missing
  fuelreceiving, exit 3. No reports folder. If you see ACCESS or S3 access
  denied, stop here. A private bucket may give 403 for an absent key. That
  is a review case, not proof of a missing file. Do not broaden permissions
  just to make this test pass. Upload the remaining folder as below and
  continue with section 8, recording the missing-object test as inconclusive.

## 7. Prove a delayed file is retried without pressing Run again

Prepare the S3 console **before** starting the next command. Navigate into
your new **vendor-trial-.../1/csv/** prefix. Choose Upload and Add folder.
Select the fuel-receiving folder inside the following local directory.
Wait before clicking the final Upload button.

```powershell
Invoke-Item "$($tree.FullName)\1\csv"
```

The regular one-time simulator checks all files before scheduling, so it
cannot exercise a missing-file retry. This command invokes the actual
recovery runner directly against the isolated trial config. It uses neither
the recurring job database nor its output folder.

```powershell
$recover = "import sys, scheduled; from pathlib import Path; sys.exit(scheduled.run('hourly', Path(sys.argv[1]).resolve(), recover=True))"
& $py -u -c $recover $live
```

1. Wait for MISSING and the fuelreceiving hour. Do not rerun the command.
2. During the three-minute wait, check in Explorer that there is no completed
   hourly snapshot. Click Upload in S3. Expect **48 receiving files** and
   paths ending in /1/csv/fuel-receiving/hour/year=.../month=.../day=.../.
3. Wait for SAVED for the original period. If upload is slow there is a
   third attempt. If all attempts fail, inspect the actual prefix and history.

```powershell
& $py scheduled.py hourly --config $live --history
Get-Content "$trial\hourly.jsonl" -Tail 3
```

- [ ] The same period shows DONE and two attempts (three if delivery was
  slower). The log shows MISSING then SAVED. Only one complete snapshot
  exists for that period. A clean first-attempt success alone does not
  demonstrate recovery.

## 8. Prove Windows fires both jobs automatically

Close the trial workbooks first. Keep the terminal open for the full test.

```powershell
& $py vendor_simulator.py check --folder $trial
& $py vendor_simulator.py run --folder $trial
Get-Content "$trial\daily.jsonl" -Tail 1
Get-Content "$trial\hourly.jsonl" -Tail 1
Invoke-Item "$trial\reports"
```

- [ ] The first command verifies both feeds. The second prints a time about
  one minute ahead. Do not click Run in Task Scheduler. Both jobs must finish
  with code 0, demo false and check false. Expect daily SAVED and hourly
  UNCHANGED if section 7 already saved that hour. A new hour should be SAVED.
- [ ] Yesterday's workbook has the correct month and day, 48 records and
  RM 9,600. If the hourly cutoff is H, expect H+1 sales tabs, two transactions
  and RM 400 per tab, and exactly one dipping and receiving file each for H.
  At midnight use yesterday through hour 23. Check the workbook and close it.
- [ ] Repeat the run in the same hour. Expect UNCHANGED for both. Compare
  `& $py automation.py status` with step 1. The recurring states must match.

### Optional scheduled S3 test with an open report

Follow the [combined desktop test](AUTOMATION.md#verify-a-scheduled-s3-import-with-excel-open).
Set `$env:S3_EXCEL_VENDOR_TRIAL = $trial` for the folder created in section 6.
Expect the new tab to appear without changing the selected cell. The repeated
import must leave the saved workbook byte-for-byte identical.

### Optional live lock recovery

Open yesterday's trial workbook in Excel and leave it open. Use this command
only after section 8 has saved the daily file. The time-trigger test does
not create a daily recovery checkpoint.

```powershell
$dailyRecovery = "import sys, scheduled; from pathlib import Path; sys.exit(scheduled.run('daily', Path(sys.argv[1]).resolve(), recover=True))"
& $py -u -c $dailyRecovery $live
```

- [ ] Expect LOCKED. Close the workbook without saving before the three-minute
  wait ends. Expect UNCHANGED on retry. Verify DONE and two attempts with
  `& $py scheduled.py daily --config $live --history`. If the workbook was
  saved or edited, expect a conflict requiring review. Never use --replace
  to bypass a manual edit.

## 9. Optional live catch-up across missed hours

Use this only after section 7 has established a DONE checkpoint. Wait until
at least two more clock hours have completed on the same reporting date.
Do not run the isolated recovery command during that interval. The permanent
tasks can keep their own schedules. The time-trigger test in section 8 does
not advance the isolated recovery database.

```powershell
& $py -u -c $recover $live
& $py scheduled.py hourly --config $live --history
Invoke-Item "$trial\reports\hourly"
```

- [ ] Expect DONE for each elapsed period. Inspect each recovered folder for
  both matching fuel files and its workbook. One launch handles at most six
  periods. Repeat to drain PENDING items if needed. A repeat with no outstanding
  work can exit silently. Confirm exit 0 and no duplicate folders.

## Record the result

For each section record the reporting date, expected result, actual result
and pass/fail. A rejected input is a pass only if the old report stays intact
or the new output remains absent. For a failure, save the section number,
exit code, relevant sanitized status and local time. Keep credentials, raw
business records and private screenshots out of the repository. Retain the
trial folder and unique test prefix until review. Follow the test account's
retention policy for cleanup. No production data or scheduler changes are
required.
