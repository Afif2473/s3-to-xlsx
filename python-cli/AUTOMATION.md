# Scheduled imports on Windows

Use the Python virtual environment from the [setup guide](README.md).
Run PowerShell in python-cli as the Windows account that will open the reports.
The PC must be running with that account signed in. A locked session is fine.
No console prompt or open Excel session is needed. Close reports before updates.

## First setup on another PC

```powershell
$python = ".\.venv\Scripts\python.exe"
& $python automation.py init
& $python automation.py test
```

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
bucket, region, prefixes, timezone, column names and private output folder.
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

Inspect automation/daily.jsonl and automation/hourly.jsonl for UTC timestamps,
status and exit code. Task Scheduler also shows Last Run Result. Exit 7 means
runner or logging failure. See the setup guide for codes 0 through 6.
If no entry appears, check the task action, virtual environment and permissions.
Use the corresponding CLI command with --check to diagnose failures.

Windows can start a missed task when available, but does not replay every
missed period. Overlapping starts of the same job are ignored. For missing
fuel snapshots rerun each affected --hourly --date YYYY-MM-DD --through-hour H.
For a missed daily report use --date YYYY-MM-DD. Verify with --check first.
Keep disabled while changing account, checkout or bucket. Remove tasks before
moving the checkout. Removal retains reports, local settings and credentials.

```powershell
& $python automation.py disable
& $python automation.py remove
```
