# S3 to Excel | v0.6 development for Windows

**Start here if you want to see the S3 tab in Excel.** You need 64-bit Excel for Windows. You can install the tab without an AWS account. Importing from the tab requires a private S3 test file and authorized test credentials.

No AWS access yet? You can still open `samples/initial.csv` in Excel to see the sample data. Opening it directly is just a preview. The add-in cannot import from your computer in this pilot.

## 1. Find the installer

1. In desktop Excel, go to **File > Account > About Excel**. Check that the first line says **64-bit**.
2. Save your work and close every Excel window.
3. Find **S3-Excel-Pilot-x64.zip**. Right-click it, select **Extract All**, then **Extract**. Open the extracted folder.
4. Check that you see **Setup.exe**, **Sales.Excel.dll**, and a **samples** folder. Keep the files together. If Windows hides extensions, Setup.exe may appear as **Setup** with the type **Application**.

Already working in the source project? You can use the **bin** folder containing Setup.exe instead. The samples are one folder up. If bin is missing, see the developer instructions below.

## 2. Install the S3 tab

**Quick update:** Close every Excel window, then double-click `Install or Update.cmd` in the extracted package or the built project folder. Open a blank workbook and check for **S3 > Import CSVs**. If you prefer PowerShell, use the following steps.

1. In the folder containing Setup.exe, click the File Explorer address bar at the top. You can also press **Alt+D**.
2. Type `powershell` and press **Enter**. A command window opens in that folder. Use your regular Windows account.
3. Copy this entire line into the window and press **Enter**.

```powershell
.\Setup.exe install
```

4. Wait for **Installed for current user at** followed by a folder path. You can now close PowerShell.
5. Open desktop Excel and choose **Blank workbook**. Check the **S3** tab for **Import CSVs**, **Import to Selection**, **Daily Import**, **Refresh from S3** and **Forget credentials**.

**If you only wanted to check installation, stop here.** No Python or AWS setup is needed for these steps.

## 3. Import from S3

The ribbon needs a real S3 connection. The example path below is a placeholder. Ask the person who manages the test bucket to upload a copy of `samples/initial.csv` as `sales.csv` and provide the exact path, region, and an approved way to access it. Use synthetic data only. The multi-file and folder refresh test uses a local S3 simulator. Verify your bucket permissions before a live import.

### Enable discovery on the test account

1. Confirm the test bucket name in the S3 console. This example assumes `s3-excel-demo-ce167b9a6bd0`.
2. As the IAM administrator, open [IAM Users](https://console.aws.amazon.com/iam/home#/users), select **excel-s3-reader**, then **Permissions**. Expand **ReadSalesCSVOnly**, choose **Edit policy** and open **JSON**. Save the old text if you want to revert later.
3. Replace the editor contents with [aws-demo/discovery.json](aws-demo/discovery.json). If your bucket has another name, replace both occurrences. Choose **Next**, review, and **Save changes**. If creating a new inline policy, use **Add permissions > Create inline policy** and name it **DiscoverDemoSales**.
4. Keep the bucket private. This policy exposes names and regions of account-owned buckets, but grants file listing and reading only in the demo bucket. It grants no writes. Check for other attached permissions. Use the existing test keys.

### Combine the October to December demo

1. Start a **blank workbook** and choose **S3 > Import CSVs**. Enter your test access key ID and secret. Include a session token only for temporary credentials. Click **Connect**.
2. Select your test bucket. Check the region. For the Sydney demo use `ap-southeast-2`. Enter `1/csv/daily-sales/day/year=2026/` in **Folder prefix** to exclude unrelated files such as the root sales.csv. Click **Browse folders**.
3. Expand the folders using the arrows. Check **year=2026/** to include all three months, or check individual files across folders. **Select all** checks every CSV in the current listing. Check the selection count before continuing.
   - For a report that picks up new days, click the **name** of a folder such as `year=2026/`, then click **Track selected folder**. This replaces your selection. Check the tracking path below the tree before previewing.
   - Checking or unchecking a box after tracking switches back to a fixed file list. To track again, select the folder name and click **Track selected folder**.
4. Click **Preview**. The add-in downloads and checks the whole selection and displays the first 100 combined rows. You can cancel between files. If a file fails, the existing data stays unchanged. Changing the selection clears the preview.
5. For the generated quarter, expect **92 files, 245,879 rows and 11 columns**. Click **Import into Excel** to write the previewed data. Wait for Excel to finish writing the table. Save as XLSX.
6. On a separate worksheet, check `=ROWS(S3Sales)` and `=SUM(S3Sales[RevenueMYR])`. The expected quarter total is **RM 22,625,219.26**. Station IDs should keep their leading zeros.

For a one-file smoke test, check only the root sales.csv instead of the quarter. Preview and import it. If you uploaded samples/initial.csv, expect two rows totaling RM 350.

**Restricted account?** If Connect is denied, type a bucket and region and choose **Browse folders**. If listing is denied, enter an exact S3 path and region, then click **Preview** without browsing.

To generate a synthetic quarter from source, run `python aws-demo/generate_sales.py` and upload the resulting `aws-demo/sales-q4-2026/1` directory at the root of a test bucket. The generated files stay out of Git.

## 4. Refresh the report

Select the S3Sales worksheet and click **S3 > Refresh from S3**. Check the source before approving. The workbook stores the connection in the hidden first row. Refresh replaces all imported rows, including manual edits.

- **Tracked folder** lists every current CSV under that folder and its subfolders each time you click Refresh. New files appear and deleted files drop out. This requires listing permission. If the listing is empty, fails, or a file fails validation, the existing table stays intact.
- **Fixed files** reloads the saved paths. This applies to ordinary folder checkboxes, individual files, direct paths and existing v0.1 and v0.2 workbooks. To start tracking, import into a new workbook.

To test tracking, upload just one daily CSV to a separate test folder. Track that folder, preview, import and save. Upload a second day to the same folder. Reopen the workbook and refresh twice. Both days should appear once each.

### Optional single-file correction test

1. Have the test bucket owner replace the contents of the same `sales.csv` object with `samples/corrected.csv`. Keep the S3 path unchanged.
2. Select the worksheet containing **S3Sales**. Choose **S3 > Refresh from S3**. Check the path and click **Refresh**. Refresh replaces all imported rows, including manual edits.
3. The revenue values should now be 150 and 250. Refresh again. You should still see two rows totaling 400.
4. For an optional error check, repeat with `samples/invalid.csv`. Expect a Revenue error for record 3 and the previous total of 400. Restore the corrected sample afterward.

To clear the saved session, click **S3 > Forget credentials** or exit Excel completely. After restarting Excel, reopen the workbook and refresh. Enter credentials again when prompted. Never put keys in worksheets, screenshots, support messages, or GitHub issues.

## 5. Import one CSV into a prepared worksheet

Use a saved, disposable copy of your report. This manual command leaves the choice of sales date, source file and worksheet to you. It does not schedule a job or save the workbook.

1. Open the day sheet, for example **20** for sales on the 20th. Use a plain rectangle outside Excel tables on a separate sheet from S3Sales. Put the exact CSV headers in order across its first row.
2. Leave the input cells empty. Format each text column's input cells as **Text** before importing, including IDs with leading zeros. Use General or a numeric format for numbers. Use one format per column. Keep formulas, totals and merged cells outside the input area.
3. Select the headers and enough rows for the file. For three columns starting at B4 and up to 100 records, select **B4:D104**. Choose **S3 > Import to Selection**.
4. Choose one daily CSV or paste its S3 path. Preview it, then choose **Review destination**. Check the workbook, sheet, row count and exact addresses. Choose **No** to cancel without writing.
5. After approval, verify the totals and save the copy in its original format. Repeat the same command with the same top-left header for corrections. Include all previously imported rows in your selection. A shorter replacement clears only the surplus imported cells.

Each sheet supports one managed input area. A worksheet custom property records its position, dimensions and a checksum of headers and values. Manual value changes block replacement. No S3 path or credentials are stored by this command. **Refresh from S3** still applies only to S3Sales. Recovery after a write error is best effort. If recovery fails, close without saving and reopen the backup.

## 6. Daily Import into a blank workbook

Open a blank workbook or a disposable copy of the monthly report. Any filename works. The add-in uses the active workbook and builds the day sheet from the CSV. You can start on Summary.

1. Choose **S3 > Daily Import** using the main button. Enter your access key ID, secret and optional session token. Click **Connect**, choose the bucket and check the detected region.
2. Click **Browse folders**. For the demo, click the folder name `day/` under `1/csv/daily-sales/`. Enter a narrower folder prefix before browsing if the listing is too large.
3. Select the **Sales date**. It defaults to yesterday on this PC. Leave **Date column** at `SaleDate` for the demo. The selected folder and its subfolders are searched for one CSV filename containing the date in yyyy-MM-dd form. Repeated copies of the same date are allowed. A date range is excluded. If multiple files match, narrow the folder or click one file. If a naming scheme differs, choose a file directly.
4. Check the resolved path. Click **Preview**. Every row must have the selected ISO date in the specified column. With no listing permissions, enter credentials, the region and one exact S3 path directly and use Preview.
5. Click **Review destination**. Confirm the workbook, month, day and row count before selecting **Yes**. The add-in creates the missing tab or fills an empty one. It adds CSV headers at A1, text and numeric formatting, column widths, filter controls and a frozen header. Check the totals and save the workbook yourself.

### Remember a daily folder on this PC

1. In **Daily Import**, connect and browse once. Click a folder name such as `day/` and check the date column. Choose **Save folder**. Saving a parent folder lets the add-in find files in new month and year subfolders. Selecting a folder by itself saves nothing.
2. Next time, open **Daily Import**, check the saved location, enter your credentials and select the sales date. Click **Use saved folder**. You can skip **Connect** and **Browse folders**. The add-in lists the saved prefix again and looks for the selected date. If there are multiple matches, click one file in the tree.
3. Verify the resolved path, click **Preview**, then **Review destination**. A missing file or failed listing leaves no previous file ready to import.

**Save folder** replaces the one preference shared across workbooks for your Windows account. It writes the bucket, region, exact folder prefix, date-column name and any saved column rules in plain text to `%LOCALAPPDATA%\Sales.S3Excel\daily-source-v1.txt`. It excludes credentials, CSV data rows, sales dates, file selections and workbook details. Opening the dialog makes no S3 request. **Forget folder** removes the preference and any mapping, leaving the current selection available for a fresh preview. **Forget credentials** clears session credentials separately.

Folder reuse requires listing permission. For read-only access to a known object without listing permission, continue using the direct path field. Individual files and direct paths cannot be saved as folder preferences.

### Optional column order, names and types

Use **Columns** in the main **Daily Import** dialog after choosing a date and resolving a file. This reads the CSV as text, validates the original date column and shows one sample row. You can use it before Preview, including when automatic numeric conversion would fail.

1. Edit **Excel header** to rename a field. Select a row and use **Move up** or **Move down** to change its Excel position. Every CSV header is required exactly once.
2. Choose **Auto** for normal inference, **Text** to preserve identifiers or mixed values, or **Number** to require valid decimals. Number rejects padded identifiers and values with more than 15 digits. Empty fields stay blank.
3. Choose **Preview once** to try the layout for the current import, or **Save and preview** to remember it for the selected saved folder. Saving requires the exact saved folder to be selected. The editor checks the entire file before saving rules. The rules persist even if you cancel the later Excel confirmation.
4. Inspect the resulting preview and click **Review destination** directly. Clicking **Preview** again reloads the file using saved rules or defaults. For subsequent days, use **Use saved folder** and **Preview**. The source headers can arrive in any order. Missing, added or differently capitalized headers stop the mapped preview. Open **Columns** to review the changed schema.

The saved mapping applies to tree selections under the saved prefix in the same bucket and region. Pasting an exact path supports **Preview once**. Choose **Columns > Clear saved mapping** on the saved folder to restore defaults without forgetting the folder. Saving a different folder or date column replaces the previous settings. Existing managed worksheets keep their original layout and type checks. Use a fresh tab to test a changed layout.

**Demo check.** In a disposable workbook, select 16 December 2026 and use the saved demo folder. Move `StationID` to the top, rename it `Station`, set `Pump` to Text and choose **Save and preview**. After importing, expect A1 to read `Station`, A2 to show `00008`, and `=ISTEXT(F2)` to return TRUE. Verify 2,666 rows and RM 248,744.81 in column J. Restart Excel and import 15 December with the saved folder using normal Preview. Expect the same layout, `00009` in A2, 2,667 rows and RM 243,823.34.

### Verify two fresh days with the synthetic demo

Start with an empty tab named **19** and no **17** tab. Keep any previously populated **20** tab as a control. Run the steps above for each day. Use a separate summary cell to check the sum, for example `=ROUND(SUM('19'!J:J),2)`.

| Select | Expected tab | Data rows | Revenue (RM) |
| --- | --- | ---: | ---: |
| 2026-12-19 | Fill 19 | 2,666 | 249,591.38 |
| 2026-12-17 | Create 17 | 2,668 | 249,120.96 |

Save, reopen and repeat the 19th. Expect the same totals and an unchanged tab 20. Use **Daily Import** again for corrections. **Refresh from S3** applies to S3Sales only.

The first automatic import establishes the reporting month. The add-in checks dates recorded on automatically managed tabs on later runs. Confirm the month yourself on the first run, especially in a workbook containing older reports. Existing unmanaged content, active filters, changed imported values and conflicting months stop the write. Clear active filter criteria before retrying. If a tab has prepared headers, use one of the template commands. No scheduled jobs or background uploads are created.

## 7. Route a daily CSV to a prepared template

**Import by Date** defaults to yesterday using the PC's local calendar. You can select any sales date for a correction. The command reads one exact S3 key without listing the bucket. You open and save the report yourself. The settings apply to this import only.

1. Open a disposable copy named **December 2026 - Test.xlsx**. Prepare visible sheet **20** as in section 5. For the generated quarter demo, use the 11 CSV headers in A4:K4. Format A5:E3004, G5:G3004 and K5:K3004 as Text. Use General or Number for the other input cells. Start on another sheet in this workbook.
2. Open the **Daily Import** dropdown and choose **Import by Date (prepared template)**. Enter the test credentials and bucket region. Replace `YOUR-BUCKET` in the S3 path pattern. Adjust the key pattern to match your test files.
3. Set **Sales date** to `2026-12-20`, **Active workbook pattern** to `{MMMM} {yyyy} - Test.xlsx`, **Sheet pattern** to `{dd}`, **Range with headers** to `A4:K3004` and **CSV date column** to `SaleDate`.
4. Check that the resolved path ends in `year=2026/month=12/dailysales_2026-12-20_2026-12-20.csv`. Choose **Preview**. Every row must contain the selected date as yyyy-MM-dd in the specified column. Changing a setting requires a fresh preview.
5. Click **Review destination**. For the generated file, expect sheet **20**, cells **A5:K2680** and 2,676 rows. Choose **Yes**, switch to **20** and verify `=ROUND(SUM(J5:J3004),2)` gives 245,632.37. Save only after checking the result.

| Token | Meaning for 8 December 2026 |
| --- | --- |
| `{date}` | 2026-12-08 |
| `{yyyy}` | 2026 |
| `{MMMM}` or `{MM}` | December (English) or 12 |
| `{dd}` or `{d}` | 08 or 8 |

Include the full date in the S3 pattern, month and year in the workbook pattern, and day in the sheet pattern. For example, a 1 January run defaults to 31 December of the prior year. Activate the December workbook first. A mismatched filename, missing or hidden tab, conflicting cells or incorrect CSV dates stop the import. Use **Import to Selection** for files without an ISO sales date column. Scheduled execution remains planned.

## Troubleshooting

| What happened | What to do |
| --- | --- |
| I double-clicked Setup and a window disappeared. | Follow step 2 above. Setup needs the word `install` after its name. |
| PowerShell says Setup.exe is not recognized. | Type `dir Setup.exe`. If the file is missing, reopen PowerShell from the extracted folder that contains Setup.exe. |
| I see "Close Excel first." | Save and close every Excel window. Wait a few seconds and retry. |
| Windows or company policy blocks setup. | This pilot is unsigned. Ask IT to review it. Leave security controls enabled. |
| The S3 tab is missing. | Restart desktop Excel. Check **File > Options > Add-ins**. At the bottom choose **COM Add-ins > Go** and look for **S3 Sales CSV (pilot)**. If missing or blocked, check with IT. |
| S3 read failed (403). | Confirm the exact path, region, session expiry and permission to read that object with the test bucket owner. |
| Refresh cannot find the table. | Select the sheet with S3Sales. Keep the original table name, starting cell, columns and hidden first row unchanged. |

## Remove or update the pilot

Close Excel. Open PowerShell from the same folder containing Setup.exe as in step 2. To remove the add-in, run this line.

```powershell
.\Setup.exe uninstall
```

Expect **Removed current-user pilot.** Existing workbooks remain on disk. To update, extract the new package and repeat the install steps from its folder.

---

## Developer instructions | Optional

Skip this section if you are installing from the ZIP. These commands require the source project. Open PowerShell in the folder containing `build.py`. Run one command at a time.

```powershell
python build.py
python tests/run.py
python tests/run.py --excel
python aws-demo/generate_sales.py
python tests/run.py --quarter --excel
```

- The last two commands generate 92 files, test aggregation, save and reopen the workbook, and refetch the saved list from the local simulator.
- The first command builds the files in **bin**. It needs Python 3, Windows PowerShell, curl, .NET Framework 4.8 or later with the x64 compiler, and the Office and Extensibility assemblies in the global assembly cache. The build retrieves AWSSDK.S3 4.1.100.2 and dependencies via NuGet.
- The second command runs local checks using synthetic credentials and a small loopback server. A simulated 403 is intentional. Expect **PASS 403**.
- The third command also runs Excel in the background and deletes its temporary workbook. Expect **PASS reopen totals**. No visible workbook opens. This checks the table writer without clicking the ribbon. To check registration too, install first and set `$env:SALES_REG_TEST='1'` before running the third command.
- The local tests need no AWS account and do not verify real AWS permissions. For a live test, first try discovery, then verify direct paths with a reader allowed to fetch only the known object without listing the bucket. Also check expired credentials, denied reads, occupied cells, and saved workbook contents.
- Optional commands include `python tests/parquet_probe.py` for a separate Parquet compatibility test and `python package_pilot.py` to recreate the ZIP.

## Design and limits

- Sales.Excel.dll implements the COM ribbon, dialog and Excel table writes. Sales.Core.dll validates the CSV before writing. A short-lived .NET application domain isolates SDK dependency versions without editing Excel configuration.
- The pilot accepts UTF-8 CSV with distinct headers, up to 1,000 files, 64 MiB combined, 256 columns, 4 million data cells and 1,048,573 rows. Listings are capped at ten pages. Use a narrower prefix if needed. Downloads run in the background. Excel can pause while writing. One table per workbook, starting at A3. Do not move the table, change its columns, or edit the hidden settings.
- Columns are matched by name. Missing values stay blank and the preview warns about differing headers. Within each file, the first populated value sets each column to text or decimal. Leading zeros and long numeric identifiers in that first value select text. A later incompatible value stops the refresh. Empty files or changes to the combined column set stop a refresh.
- Profiles, filters, type overrides, formula preservation, additional formats and the 1 GB target belong to later phases. Table rollback after a write failure is best effort. Save a backup before testing.
- This is a development build. No project license has been chosen. Review dependency notices, signing, deployment and licensing before distribution.
