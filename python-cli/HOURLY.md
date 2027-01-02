# Hourly sales workflow

## Try the offline pilot

From python-cli, use the virtual environment in the [setup guide](README.md).
The demo needs the December 20 daily fixture under aws-demo/sales-q4-2026.
If necessary, generate it with the quarter instructions in the setup guide.
Use a fresh folder on the first run. Skip the setup block if hourly-validation
already exists with input files.

```powershell
$python = ".\.venv\Scripts\python.exe"
New-Item -ItemType Directory hourly-validation -ErrorAction Stop | Out-Null
Copy-Item config.example.json hourly-validation/config.json
& $python demo_hourly.py hourly-validation/input
```

The generator splits the synthetic transactions by SaleTime and generates
fictional fuel readings. The final sale is at 21:12:11. Hours 22 and 23
contain headers only. Use an explicit cutoff of 21 for the successful trial.

```powershell
$python = ".\.venv\Scripts\python.exe"
$opts = @('s3_to_excel.py','--config','hourly-validation/config.json','--hourly','--date','2026-12-20','--through-hour','21','--csv-dir','hourly-validation/input')
& $python @opts --check
& $python @opts
& $python @opts
Invoke-Item '.\hourly-validation\reports\hourly\2026-12-20_21'
```

Expect CHECKED, SAVED, UNCHANGED on a fresh run. Existing identical snapshots
return UNCHANGED even in check mode. Open Sales_2026-12-20_21.xlsx and check
tabs 0 through 21, five-digit station identifiers in D and numeric revenue in J.
Expect 2,676 sales and RM 245,632.37 in total. Close without saving.
Omitting --through-hour for this past date should fail on the empty 22:00
sales file and leave no 23 snapshot.

## Run against an approved hourly source

Copy config.example.json to a private config.hourly.json. Set the bucket,
region, output_dir and timezone. Confirm hourly_prefix, dipping_prefix and
receiving_prefix against the actual bucket. The VBA sets ap-southeast-1
while the daily sample config uses ap-southeast-2. Verify before connecting.
The [20-column outlet format](README.md#outlet-sales) uses both local timestamps
for hour validation. Generic exports use configured sales columns, ISO dates
and time_column containing local HH:MM:SS. Keep credentials out of files.

```powershell
.\.venv\Scripts\python.exe s3_to_excel.py --config config.hourly.json --hourly --prompt-aws --check
```

Without a date the previous completed hour sets the cutoff. For a reproducible
write, specify the checked --date YYYY-MM-DD and --through-hour H, and remove
--check. A date alone requests all 24 completed hours. The command rejects
future or incomplete hours and dates crossing a daylight-saving change.
Use a separate approved output directory for real exports.

Each run uses one session and exact object reads. The folder under
`output_dir/hourly/YYYY-MM-DD_HH` uses the sales date and inclusive cutoff.
It contains one original sales CSV per completed hour, the cutoff's two
original fuel CSVs and a plain XLSX with one sales tab per included hour.
The originals retain untrusted text. Use the verified workbook for Excel
review. Keep this folder private and apply the approved retention policy.

All inputs must be present and nonempty. Fuel validation checks UTF-8,
distinct headers and record widths only. The program stages and verifies
the set before publishing together. It never overwrites a snapshot.
Changed files or managed cells cause a conflict. For an approved correction,
use a separate output directory and retain the original for comparison.
Hourly mode rejects --replace. Use [Windows automation](AUTOMATION.md)
for recurring runs. Station enrichment, dashboards and email remain outside
this pilot.

## Macro reference

Observed in the analyst's Z_DownloadAWS_Sales1HR_v6 procedure. Line numbers
refer to the local excel_macro.txt. No account names or credentials are needed
to reproduce the date and file selection.

| VBA lines | Behaviour |
| --- | --- |
| 49–75 | Select the previous completed clock hour. At midnight, select 23 on yesterday's date. |
| 107–199, 255–287 | Fetch all sales hours from 00 through that cutoff. Fetch receiving and dipping for the cutoff alone. The same dipping object appears twice. |
| 303–317 | Start an external download and wait 30 seconds. A fixed delay cannot establish completion. |
| 353–419 | Inspect hours 0 through 23, clearing absent tabs and copying sales columns A through Z from row 1 to the matching unpadded tab. |
| 423–451 | Run ADD_STATION_LIST. Copy the first nonblank value in tab 1, E2:E10 to HOURLY SALES TRENDING, C1. |
| 459–471 | Save a timestamped copy using the run date and hour. Around midnight the run date differs from the data date. |

For a run at 10:15 on 5 February 2026, the sales inputs cover 00 through
09 inclusive. The last sales key ends with
`year=2026/month=2/day=5/dailysales_2026-02-05_0900_2026-02-05_0959.csv`.
Partition numbers have no leading zeros. Dates and hours in filenames are padded.
At 00:15 on 1 January 2027, all 24 sales files belong to 31 December 2026.

## Evidence still needed for production

- Confirm the actual sales headers, date and time formats, local time zone,
  revenue precision, and how an hour with zero transactions is represented.
- Obtain a sanitized template and the ADD_STATION_LIST implementation before
  reproducing station enrichment or the trending sheet. Column E in the
  synthetic generator is State, so copying that field as a date would be wrong.
- Confirm the separate schemas and local consumers of receiving and dipping.
  The supplied procedure does not append either dataset to sales transactions.
