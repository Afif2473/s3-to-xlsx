# Scheduled imports on Windows

Use the Python virtual environment from the [setup guide](README.md).
Run PowerShell in python-cli as the Windows account that will open the reports.
The PC must be running with that account signed in. A locked session is fine.
No console prompt or open Excel session is needed. Close reports before updates
unless using live daily updates below.

## Live daily updates

Install the pinned requirements in the project virtual environment. On Windows,
pywin32 connects to the running desktop Excel application. Set
`"live_daily": true` in automation/daily.json for the scheduled daily job.
No scheduler reinstallation is required. For manual imports set the flag in
the JSON file selected by --config. Omit it or use false for closed-only mode.
Changing the flag does not enable a disabled task or reset recovery history.

Only a new day in a saved, writable Python-generated local XLSX can be inserted
live. Use a single visible workbook window in the same Windows session, leave
one tab selected and turn AutoSave off. Finish typing and save pending edits
before the job runs. Unsaved edits or a busy report defer the import to the
normal retry queue. Existing managed edits and changed CSVs stop for review.
Close the report for --replace, --month or a legacy metadata upgrade.

The importer checks the exact path, backs up the original file, temporarily
pauses Excel interaction and events, inserts the day in order, verifies an
Excel preview and saves through Excel. It checks the saved file before
reporting success. The selected tab stays selected. Live Excel saves cannot
use the closed-file atomic replacement procedure. Rollback is best effort.
After a save or verification failure, inspect the open report and backup
before saving further edits. Excel automation can clear Undo history.
An inaccessible running instance or a modal dialog can delay the job.

At a month boundary the CLI creates the new month's file on disk. It does not
open it automatically. Hourly snapshots are unaffected. A previous cutoff can
stay open while the next one is created. Close an open snapshot if rechecking
that same cutoff.

To run the separate desktop integration test, close any other January 2027.xlsx
and run from python-cli. This uses synthetic data and closes its own Excel instance.

```powershell
$env:S3_EXCEL_LIVE_TEST = '1'
try {
    & .\.venv\Scripts\python.exe -m unittest discover -s tests -p test_live.py -v
} finally {
    Remove-Item Env:S3_EXCEL_LIVE_TEST
}
```

## First setup on another PC

```powershell
$python = ".\.venv\Scripts\python.exe"
& $python automation.py init
& $python automation.py test
```

For the [20-column outlet format](README.md#outlet-sales), use
`automation.py init --outlet` instead of plain init on a new installation.
Init creates missing local settings only. Test briefly registers two uniquely
named tasks, launches both with synthetic local inputs, checks each workbook
was saved and removes the temporary tasks. Expect two passed messages.

## Authenticate once

Use a dedicated read-only test account. In Windows Credential Manager choose
Windows Credentials, Add a generic credential. Use these fields.

| Windows field | Value |
| --- | --- |
| Internet or network address | S3ExcelPython/Automation |
| User name | IAM access key ID |
| Password | Matching IAM secret access key |

This is a separate persistent credential for the current Windows account.
Both jobs use it when credential_provider is windows and aws_profile is null.
Only use this option for IAM user keys. Edit or remove this entry in Credential
Manager when rotating or retiring keys. The C# credential is separate.
The interactive --prompt-aws option does not save anything.

Alternatively, set credential_provider to aws and aws_profile to an approved
named profile that can refresh without prompting. A profile requiring manual
sign-in will stop working when the session expires. Never put secrets in JSON,
task arguments, logs or the repository.

## Verify the sources

Edit automation/daily.json and automation/hourly.json separately. Set the
bucket, region, prefixes, timezone and private output folder. Only generic
sales exports require column configuration.
Relative output paths start in automation. Keep the [hourly](HOURLY.md)
prefixes separate from the daily prefix. On a fresh install, replace the
example bucket. For the prior synthetic S3 test use the hourly-pilot/ prefix
before each of the three hourly paths.

With the December demo objects present, run without --prompt-aws.

```powershell
$python = ".\.venv\Scripts\python.exe"
& $python s3_to_excel.py --config automation/daily.json --date 2026-12-20 --check
& $python s3_to_excel.py --config automation/hourly.json --hourly --date 2026-12-20 --through-hour 21 --check
```

Both should show 2,676 rows and RM 245,632.37. These checks do not write
workbooks. Historical demo objects alone cannot support recurring live jobs.
Before enabling each job, test the current reporting window under its actual
configuration. These commands log outcomes in automation.

```powershell
& $python scheduled.py daily --config automation/daily.json --check
& $python scheduled.py hourly --config automation/hourly.json --check
```

## One-time live vendor trial

From python-cli, use a private test bucket and the daily automation settings
for its region, bucket, reporting timezone and credential provider. The simulator
uses the example sales schema and its own unique prefixes for all four feeds.
Prepare once per reporting date. If the folder is already prepared, skip this step.

```powershell
.\.venv\Scripts\python.exe vendor_simulator.py prepare
Invoke-Item .\vendor-trial\upload
```

Upload only the vendor-trial-* subfolder to the test bucket root, keeping its
name and hierarchy. There should be 146 synthetic CSVs for yesterday and today.
The fixture pre-generates all 24 hours to allow time for testing. Each hour has
two transactions worth RM 400 combined. Do not upload the trial config.
Use an authorized uploader. The retrieval account only needs object reads.

```powershell
.\.venv\Scripts\python.exe vendor_simulator.py check
.\.venv\Scripts\python.exe vendor_simulator.py run
Invoke-Item .\vendor-trial\reports
```

Check fetches current inputs without saving reports. Expect 48 rows and RM 9,600
for yesterday, plus RM 400 per completed sales hour for the hourly job. At
midnight the hourly job covers all 24 hours of yesterday. Run repeats the
checks and registers two one-time Windows tasks for about one minute later.
Stay signed in and keep the PC awake and terminal open. Expect SAVED for both
on a first run. Repeats can return UNCHANGED. Review daily.jsonl and hourly.jsonl
in vendor-trial. Temporary tasks are removed when the command finishes.
The recurring tasks are independent and do not need enabling for this test.

For a later date use a fresh directory by adding the same --folder argument
to prepare, check and run. Only upload new test prefixes. Follow your test
bucket retention policy for cleanup. The simulator does not upload or delete
S3 objects.

### Verify a scheduled S3 import with Excel open

Run this optional test after uploading the full synthetic trial above. The
trial must include yesterday in its configured timezone. Use the same folder
name as for prepare. Close other Excel workbooks with the same monthly filename.

```powershell
$env:S3_EXCEL_VENDOR_TRIAL = 'vendor-trial'
try {
    & .\.venv\Scripts\python.exe -m unittest discover -s tests -p test_live.py -k ScheduledS3Excel -v
} finally {
    Remove-Item Env:S3_EXCEL_VENDOR_TRIAL
}
```

Leave the test window open and do not edit it. The test seeds a disposable
report with a neighboring day in the same month. A one-time Windows trigger
fires after about 20 seconds. The scheduled process reads yesterday's CSV
from S3 and inserts a new tab in the open report. The test invokes the same
task again to check duplicate protection. Expect SAVED, UNCHANGED and OK.
The test checks 48 rows, RM 9,600, the selected cell, the backup and the
reopened file. It closes its Excel instance and removes the temporary task
and files. It does not enable recurring jobs or advance their recovery queues.
Unset the trial variable outside this test to keep normal test discovery offline.

### Rehearse a late receiving file

With the uploaded synthetic trial and its local upload folder still available,
run this optional read-only check. A missing key may return access denied if the
test account cannot distinguish absent keys. Keep production permissions unchanged.

```powershell
$env:S3_EXCEL_RECOVERY_TRIAL = 'vendor-trial'
try {
    & .\.venv\Scripts\python.exe -m unittest discover -s tests -p test_recovery.py -k LiveRecovery -v
} finally {
    Remove-Item Env:S3_EXCEL_RECOVERY_TRIAL
}
```

The first receiving request uses a deliberately absent key. After one minute
the retry uses the existing trial key. Expect SOURCE then SAVED and OK.
The test verifies no early publication, three matching CSVs, a workbook and
DONE after two attempts in temporary storage. No bucket changes are made.

## Install and control

Install once per checkout. Skip install if status already lists both tasks.
Each task starts disabled. Enable only after configuring a regularly updated
source. All commands except init accept --job daily or --job hourly.

```powershell
& $python automation.py install
& $python automation.py status
& $python automation.py enable --job daily
& $python automation.py enable --job hourly
```

Edit automation/schedule.json line 2 for hourly_minute (0 through 59) and
line 3 for daily_time (24-hour HH:MM). Defaults are :15 and 03:30 in Windows
local time. Run the following after edits. Apply preserves the enabled state.

```powershell
& $python automation.py apply
& $python automation.py status
```

The reporting timezone in each job config determines yesterday or the most
recent completed hour at actual launch. The hourly job fetches cumulative
sales since midnight plus the last completed hour's dipping and receiving.
At midnight it selects hour 23 of the previous date. These are separate jobs.
Neither runs corrections automatically.

## Monitor and recover

Inspect automation/daily.jsonl and automation/hourly.jsonl for timestamps,
status and exit code. New started and finished timestamps use the timezone in
each job's JSON settings. For Asia/Kuala_Lumpur, 2027-01-01T12:20:09+00:00
appears as 2027-01-01T20:20:09+08:00. Existing entries retain their offsets.
If the configured timezone cannot be read, logging falls back to UTC.
Task Scheduler also shows Last Run Result. Exit 7 means
runner or logging failure. See the setup guide for codes 0 through 6.
If no entry appears, check the task action, virtual environment and permissions.
Use the corresponding CLI command with --check to diagnose failures.

### Recovery queue

The installed tasks use scheduled.py with automation/daily.json and
automation/hourly.json. Existing tasks pick up recovery on their next run.
The first launch starts with yesterday or the last completed hour. Older
JSONL entries and historical periods are not imported into the queue.
Changing source paths, bucket, reporting timezone, output folder or mapping
starts a separate history. Trials, offline demos and --check do not move
the recurring job's checkpoint.

After downtime, the next launch queues every gap since the last tracked
period. Each launch handles up to six periods, newest first and then the
oldest outstanding work. Further launches drain the backlog. Each missed
hour gets its own full snapshot including both fuel exports. This can read
earlier sales files repeatedly and increase S3 requests and local storage.
Each period is published independently. A failed period cannot publish a
partial workbook. Windows ignores concurrent starts of the same task.

Run from python-cli to see outstanding work first. Periods use the reporting
timezone. Update timestamps use UTC.

```powershell
$python = ".\.venv\Scripts\python.exe"
& $python scheduled.py hourly --config automation/hourly.json --history
& $python scheduled.py daily --config automation/daily.json --history
```

| State | Meaning |
| --- | --- |
| PENDING | A new or interrupted period is waiting for processing. |
| RETRY | A missing file, network problem or busy workbook can be retried. |
| DONE | SAVED or UNCHANGED. Future scheduled runs skip this period. |
| REVIEW | Check the cause before explicitly retrying. |

By default the job waits five minutes between rounds and makes up to three
attempts per launch, six in total per period. Existing per-object S3 retries
still apply. Set `"retry_minutes": 5` in either job JSON to customize the
delay (0 to 15). Zero defers retries until the next launch. No task
reinstallation is needed. The original date and cutoff stay fixed during
retries. A review item stays visible even if later runs succeed.

Check the matching JSONL file for individual attempts and missing inputs.
ACCESS stops the current launch. Check the credential or object permission.
INVALID_DATA, CONFLICT and publication errors require investigation. Close
Excel before retrying a lock. Never remove an import lock while a writer
is running. For corrections, follow the [daily](README.md) or
[hourly](HOURLY.md) workflow. DONE periods are not polled for source changes.
Use an explicit --check for a historical source suspected of changing.

After resolving the problem, substitute an actual RETRY or REVIEW period
from history. These commands start a new attempt budget for that period.
They never authorize --replace.

```powershell
& $python scheduled.py hourly --config automation/hourly.json --retry 2027-01-01T08
& $python scheduled.py daily --config automation/daily.json --retry 2026-12-31
```

Keep automation/hourly.sqlite3 and automation/daily.sqlite3 on the local PC.
They store periods, outcomes, timestamps, attempts and configuration fingerprints.
Deleting a database loses the pending queue. JSONL files retain the attempt
history. An interrupted write can leave a lock file requiring manual review.

To rehearse offline, run the following test. It simulates a three-hour outage,
a late receiving file, an interrupted import, a locked workbook and other
failures in temporary directories. Expect OK and no live S3 requests.

```powershell
& $python -m unittest discover -s tests -p test_recovery.py -v
```

### Stop or uninstall

Keep disabled while changing account, checkout or bucket. Remove tasks before
moving the checkout. Removal retains reports, local settings and credentials.

```powershell
& $python automation.py disable
& $python automation.py remove
```
