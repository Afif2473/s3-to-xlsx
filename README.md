# S3 to Excel | v0.4 development for Windows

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
5. Open desktop Excel and choose **Blank workbook**. Look for the **S3** tab along the top. Click it to see **Import CSVs**, **Refresh from S3**, and **Forget credentials**.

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
