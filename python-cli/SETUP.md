# S3 to Excel setup for Windows

## 1. Copy the 17 files

Visit https://github.com/Afif2473/s3-to-xlsx/tree/main/python-cli

Create a permanent local folder, for example C:\S3Excel.
Copy the following 17 files into that folder, preserving the filenames, extensions and folder structure.

- python-cli\s3_to_excel.py
- python-cli\cli.py
- python-cli\automation.py
- python-cli\scheduled.py
- python-cli\recovery.py
- python-cli\batch.py
- python-cli\hourly.py
- python-cli\live_excel.py
- python-cli\publish.py
- python-cli\s3_source.py
- python-cli\validation.py
- python-cli\windows_auth.py
- python-cli\workbook.py
- python-cli\config.example.json
- python-cli\schedule.example.json
- python-cli\requirements.txt
- python-cli\samples\day.csv

Keep `day.csv` inside the `samples` subfolder.

Open PowerShell in the folder containing `automation.py` and `requirements.txt`.
Run all commands below from that folder.

## 2. Install the dependencies

```powershell
python --version
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe -m pip check
```

Confirm Python shows version 3.13 and the last command reports no broken requirements.

## 3. Generate the configuration files

```powershell
.\.venv\Scripts\python.exe automation.py init --outlet
```

You should now see these files in the new `automation` folder.

```text
automation/
  daily.json
  hourly.json
  schedule.json
```

The first two contain only the settings needed for the 20-column outlet sales
format. The schedule comes from `schedule.example.json`. Existing files are
preserved. If upgrading, replace the scripts together and keep the existing
job files, databases and outputs. Full job files also recognize the outlet
header automatically. Leave the existing column settings in place.

## 4. Configure Windows Credential Manager

Open **Credential Manager → Windows Credentials → Add a generic credential**.
Use the company-approved IAM credentials with read access to the required S3 objects.

| Field | Enter |
| --- | --- |
| Internet or network address | `S3ExcelPython/Automation` |
| User name | AWS access key ID |
| Password | Matching AWS secret access key |

Save the entry. Both jobs use it under this Windows account. Keep credentials
out of the Python files, JSON settings and command history.

## 5. Configure the S3 sources and schedule

Open the three generated files in a text editor. Replace example values with
the approved company settings. Keep `"credential_provider": "windows"` in
both job files. Leave `aws_profile` absent or null.

| File | Settings to review |
| --- | --- |
| `automation/daily.json` | `bucket`, `region`, `prefix`, `output_dir`, `live_daily` |
| `automation/hourly.json` | `bucket`, `region`, `hourly_prefix`, `dipping_prefix`, `receiving_prefix`, `output_dir` |
| `automation/schedule.json` | `hourly_minute` on line 2 and `daily_time` on line 3 |

- Enter the bucket name alone in `bucket`. A prefix is the folder path inside
  the bucket, for example `1/csv/daily-sales/day/`. Keep the trailing slash.
- Confirm the timezone and filenames match the feed. The default daily
  `key_pattern` is `year={yyyy}/month={MM}/dailysales_{date}_{date}.csv`.
  Add that setting only for a different daily layout. Use a private local
  output folder such as `"output_dir": "D:/Sales Reports"`. The default
  `reports` resolves to `automation/reports`.
- The importer recognizes the 20 outlet columns automatically, including
  `start_date` and `end_date`. No separate time column is needed.
- Set `"live_daily": true` to insert new days into a saved, writable monthly
  workbook open in desktop Excel. Save pending edits and turn AutoSave off.
  With the default `false`, close the workbook before the daily run.
- The default schedule uses Windows local time. Daily sales run at 03:30.
  Hourly sales, dipping and receiving run together at 15 minutes past each hour.

## 6. Test both S3 feeds

```powershell
.\.venv\Scripts\python.exe scheduled.py daily --config automation/daily.json --check
.\.venv\Scripts\python.exe scheduled.py hourly --config automation/hourly.json --check
```

**Wait for both commands to show `CHECKED` or `UNCHANGED` before enabling automation.**
These checks read and validate S3 data without saving workbooks. Daily needs
yesterday's complete export. Hourly needs all sales hours from midnight through
the last completed hour, plus dipping and receiving for that last hour. At
midnight it checks the previous day through hour 23.

If a check fails, review `automation/daily.jsonl` or `automation/hourly.jsonl`.
Confirm the files have arrived, the paths are correct and the account has access.
For a more specific error, run the corresponding direct check.

```powershell
.\.venv\Scripts\python.exe s3_to_excel.py --config automation/daily.json --check
.\.venv\Scripts\python.exe s3_to_excel.py --config automation/hourly.json --hourly --check
```

If an earlier scheduled import failed, inspect the recovery queue before
enabling the job. For example, use the following for daily sales. Replace
the example date with the actual REVIEW or RETRY date only after fixing the
cause. The retry writes the workbook.

```powershell
.\.venv\Scripts\python.exe scheduled.py daily --config automation/daily.json --history
.\.venv\Scripts\python.exe scheduled.py daily --config automation/daily.json --retry 2027-01-01
```

## 7. Activate and verify automation

Run `install` once. It creates two disabled tasks. After installation succeeds,
enable both and check their status.

```powershell
.\.venv\Scripts\python.exe automation.py install
.\.venv\Scripts\python.exe automation.py enable
.\.venv\Scripts\python.exe automation.py status
```

Expect both tasks to show `enabled`. Keep the laptop awake, connected and
signed in. The screen can be locked. After the first scheduled runs, check
for a daily tab in the monthly workbook and a separate hourly snapshot
containing the sales workbook and downloaded CSVs.

After changing the schedule, run `.\.venv\Scripts\python.exe automation.py apply`.
To pause both jobs, run `.\.venv\Scripts\python.exe automation.py disable`.
