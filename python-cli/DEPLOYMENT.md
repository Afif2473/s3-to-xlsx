# Windows pilot installation

Use a private local NTFS folder, standard x64 Python 3.13 and the Windows
account that will stay signed in. Desktop Excel is needed for live updates.
The package includes synthetic examples. It excludes operational settings,
credentials, job history, outputs and the C# solution.

## Install and test without AWS

1. Extract the entire S3Excel-win-x64-py313.zip into a fresh folder.
   Keep the sibling aws-demo directory for tests. Open PowerShell in
   S3Excel-Pilot\python-cli. Choose a permanent location before registering jobs.
2. Run the following. Substitute python for py -3.13 if Python is on PATH
   and the launcher is unavailable. For S3Excel-source.zip only, append
   --online to bootstrap.py to use your approved Python package index.

```powershell
py -3.13 bootstrap.py
$python = ".\.venv\Scripts\python.exe"
& $python -m unittest discover -s tests
& $python automation.py test
```

3. Expect setup complete, OK with opt-in integration checks skipped and
   two passed temporary scheduler tests. The offline installer verifies
   wheel hashes before installation. It creates missing automation settings
   and leaves recurring tasks alone. Stop on errors.
4. On a fresh installation, run the example twice. Expect SAVED then
   UNCHANGED. Open reports\December 2026.xlsx and check tab 20, B2 text
   00008 and C2:C3 sum 400.00. Close without saving. Keep this sample
   folder separate from operational outputs.

```powershell
& $python s3_to_excel.py --config config.example.json --csv samples/day.csv --date 2026-12-20
& $python s3_to_excel.py --config config.example.json --csv samples/day.csv --date 2026-12-20
```

## Start recurring retrieval

Follow [authentication and source checks](AUTOMATION.md#authenticate-once).
Use the approved bucket, region, daily sales prefix and all three hourly
prefixes. Check column names, timezone, delivery times, backup retention and
private output directories with the analyst. Keep secrets out of JSON.
Set live_daily to true in automation/daily.json for open workbook insertion.
Adjust automation/schedule.json lines 2 and 3 for hourly minute and daily time.

```powershell
& $python scheduled.py daily --config automation/daily.json --check
& $python scheduled.py hourly --config automation/hourly.json --check
```

Only proceed for feeds that pass with current data. Follow
[task installation](AUTOMATION.md#install-and-control) to register disabled
tasks and enable the required jobs. Verify the first scheduled results with
[history and recovery](AUTOMATION.md#monitor-and-recover). An old synthetic
upload cannot supply future dates. No dashboard or SharePoint setup is required.

## Upgrade or roll back

Disable the old tasks, wait for any active runs to finish and close workbooks.
Back up the entire automation directory including both SQLite queues, plus
any external outputs and backups. Keep the old installation in place.
Install into a new folder and run the offline checks. Copy the saved settings
and history together, including any relative output directories. Verify paths
and current inputs before registering jobs from the new folder. Keep only one
installation enabled. To revert, disable the new jobs first and reconcile
any newer outputs and history before re-enabling the old installation.

## Rebuild from the repository

Run from python-cli in a reviewed checkout with the example files unchanged.
The source ZIP needs only the standard library. Build the offline ZIP on
Windows x64 with Python 3.13. Review package licenses before redistribution.

```powershell
py -3.13 package_pilot.py
py -3.13 -m pip download --only-binary=:all: -r requirements.txt --dest build/pilot-wheels
py -3.13 package_pilot.py --offline
Get-FileHash .\dist\S3Excel-*.zip
```

The builder includes only the files listed in package_pilot.py and, for
offline installs, wheels matching wheelhouse.sha256. Review and update
the pins and checksums together when changing dependencies. Distribute only
the reviewed ZIP from dist and convey its SHA-256 through a trusted channel.
