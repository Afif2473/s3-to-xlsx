"""Set S3_EXCEL_LIVE_TEST=1 to run with a disposable Excel instance on Windows."""
import os
import json
import tempfile
import time
import unittest
from datetime import datetime, timedelta
from pathlib import Path
from unittest.mock import patch
from uuid import uuid4

from openpyxl import load_workbook

import cli
import automation
import s3_source
from live_demo import setup, import_day


class LiveRouting(unittest.TestCase):
    def test_opt_in_and_closed_only_modes(self):
        from publish import ReportBusy
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp) / "trial"
            setup(folder)
            config = folder / "config.json"
            args = ["--csv", str(folder / "1.csv"), "--date", "2027-01-01",
                    "--config", str(config)]
            with patch("cli.snapshot", side_effect=ReportBusy), patch("live_excel.update_open") as live:
                live.return_value = "SAVED"
                self.assertEqual(cli.main(args), 0)
                live.assert_called_once()
                live.reset_mock()
                self.assertEqual(cli.main(args + ["--replace"]), 5)
                config.write_text(config.read_text().replace("true", "false"))
                self.assertEqual(cli.main(args), 5)
                live.assert_not_called()


@unittest.skipUnless(os.environ.get("S3_EXCEL_LIVE_TEST") == "1", "Requires desktop Excel")
class DesktopExcel(unittest.TestCase):
    def test_open_daily(self):
        import win32com.client as com
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp) / "trial"
            target = setup(folder)
            def run(day, expected, *args):
                result = import_day(folder, day, *args)
                self.assertIn(expected, result.stdout + result.stderr)
                self.assertEqual(result.returncode, 5 if expected == "CONFLICT" else 0)

            run(1, "SAVED")
            before = target.read_bytes()
            app = com.DispatchEx("Excel.Application")
            app.Visible = True
            app.DisplayAlerts = False
            book = None
            try:
                book = app.Workbooks.Open(str(target))
                book.ActiveSheet.Range("B2").Select()
                run(3, "CHECKED", "--check")
                self.assertEqual(before, target.read_bytes())
                self.assertEqual(book.Sheets.Count, 2)
                book.ActiveSheet.Range("G3").Value2 = "unsaved"
                run(3, "CONFLICT")
                self.assertFalse(book.Saved)
                self.assertEqual(book.ActiveSheet.Range("G3").Value2, "unsaved")
                self.assertEqual(target.read_bytes(), before)
                book.Close(SaveChanges=False)
                book = app.Workbooks.Open(str(target))
                book.ActiveSheet.Range("B2").Select()
                run(3, "SAVED")
                self.assertTrue(book.Saved)
                self.assertEqual(book.ActiveSheet.Name, "01")
                self.assertEqual(app.Selection.Address, "$B$2")
                self.assertTrue(app.Interactive and app.EnableEvents and app.ScreenUpdating)
                self.assertFalse(app.DisplayAlerts)
                other = app.Workbooks.Add()
                try:
                    other.ActiveSheet.Range("A1").Value2 = "unrelated edit"
                    run(2, "SAVED")
                    self.assertEqual(app.ActiveWorkbook.Name, other.Name)
                    self.assertFalse(other.Saved)
                    self.assertEqual(other.ActiveSheet.Range("A1").Value2, "unrelated edit")
                finally:
                    other.Close(SaveChanges=False)
                self.assertEqual([s.Name for s in book.Sheets], ["01", "02", "03", "_import"])
                sheet = book.Sheets("02")
                self.assertEqual(sheet.Range("B2").Value2, "00008")
                self.assertEqual(sheet.Range("B3").Value2, "12345678901234567890")
                self.assertFalse(sheet.Range("D2").HasFormula)
                self.assertEqual(sheet.Range("D2").Value2, "=1+1")
                self.assertEqual(app.WorksheetFunction.Sum(sheet.Range("C2:C3")), 500)
                after = target.read_bytes()
                run(3, "UNCHANGED")
                run(2, "CONFLICT", "--replace")
                self.assertEqual(after, target.read_bytes())
                backups = list(target.parent.glob("*.bak.xlsx"))
                self.assertEqual(len(backups), 2)
                self.assertIn(before, [p.read_bytes() for p in backups])
                source = folder / "4.csv"
                source.write_text((folder / "1.csv").read_text().replace("01-01", "01-04"))
                with patch("live_excel.verify_copy", side_effect=ValueError):
                    result = cli.main(["--config", str(folder / "config.json"), "--date",
                                       "2027-01-04", "--csv", str(source)])
                self.assertEqual(result, 6)
                self.assertEqual(target.read_bytes(), after)
                self.assertEqual([s.Name for s in book.Sheets], ["01", "02", "03", "_import"])
                self.assertTrue(app.Interactive and app.EnableEvents and app.ScreenUpdating)
            finally:
                app.Interactive = True
                app.DisplayAlerts = False
                if book is not None:
                    book.Close(SaveChanges=False)
                app.Quit()
            reopened = load_workbook(target)
            self.assertEqual(reopened.sheetnames, ["01", "02", "03", "_import"])
            reopened.close()
            run(1, "UNCHANGED")


@unittest.skipUnless(os.environ.get("S3_EXCEL_VENDOR_TRIAL"), "Requires an uploaded synthetic S3 trial")
class ScheduledS3Excel(unittest.TestCase):
    """Read yesterday's trial object twice through the real Windows task action."""

    def wait_for_result(self, log, offset, expected):
        deadline = time.monotonic() + 120
        while time.monotonic() < deadline:
            if log.exists():
                lines = log.read_bytes()[offset:]
                if lines.endswith(b"\n"):
                    event = json.loads(lines)
                    self.assertFalse(event["demo"] or event["check"])
                    self.assertEqual((event["code"], event["status"]), (0, expected))
                    print("Scheduled daily import", event["started"], expected, flush=True)
                    return
            time.sleep(1)
        self.fail("Timed out waiting for the temporary daily task")

    def test_scheduled_live_import(self):
        import win32com.client as com
        trial = Path(os.environ["S3_EXCEL_VENDOR_TRIAL"]).resolve()
        settings = json.loads((trial / "config.json").read_text(encoding="utf-8-sig"))
        self.assertRegex(settings["prefix"], r"^vendor-trial-[0-9a-f]{10}/1/csv/daily-sales/day/$")
        day = s3_source.sales_day(None, settings, None)
        key = s3_source.request(settings, day)[0]["Key"]
        fixture = trial / "upload" / key
        self.assertTrue(fixture.is_file(), "Prepare and upload a trial covering yesterday first")
        # Keep the seed in the same month even if yesterday was the first.
        seed = day - timedelta(days=1) if day.day > 1 else day + timedelta(days=1)
        settings.update(live_daily=True, output_dir="reports")
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp)
            config = folder / "config.json"
            config.write_text(json.dumps(settings), encoding="utf-8")
            target, _, tab = cli.route(config, day, settings)
            _, _, first = cli.route(config, seed, settings)
            csv = folder / "seed.csv"
            csv.write_text(f"SaleDate,StationID,RevenueMYR\n{seed},00008,150.00\n")
            self.assertEqual(cli.main(["--config", str(config), "--date", str(seed),
                                       "--csv", str(csv)]), 0)
            before = target.read_bytes()
            sid = automation.current_sid()
            name = automation.task_id("daily", sid) + " live trial " + uuid4().hex
            log = folder / "daily.jsonl"
            app = com.DispatchEx("Excel.Application")
            book = None
            try:
                app.Visible = True
                book = app.Workbooks.Open(str(target))
                book.ActiveSheet.Range("B2").Select()
                start = datetime.now() + timedelta(seconds=20)
                xml = automation.definition("daily", sid, config, "03:30", 15, once=start)
                automation.create(name, xml)
                try:
                    print("One-time Windows trigger", start.isoformat(timespec="seconds"), flush=True)
                    self.wait_for_result(log, 0, "SAVED")
                    self.assertEqual([s.Name for s in book.Sheets], sorted([first, tab]) + ["_import"])
                    self.assertTrue(book.Saved)
                    self.assertEqual(book.ActiveSheet.Name, first)
                    self.assertEqual(app.Selection.Address, "$B$2")
                    self.assertEqual(book.Sheets(first).Range("C2").Value2, 150)
                    sheet = book.Sheets(tab)
                    self.assertEqual(sheet.UsedRange.Rows.Count, 49)
                    self.assertEqual(sheet.Range("C2").Value2, "00008")
                    self.assertEqual(app.WorksheetFunction.Sum(sheet.Range("D2:D49")), 9600)
                    after = target.read_bytes()
                    offset = log.stat().st_size
                    automation.change("/Run", "/TN", name)
                    self.wait_for_result(log, offset, "UNCHANGED")
                    self.assertEqual(target.read_bytes(), after)
                    self.assertEqual([p.read_bytes() for p in target.parent.glob("*.bak.xlsx")],
                                     [before])
                finally:
                    if automation.query(name, "daily", config) is not None:
                        automation.change("/Delete", "/TN", name, "/F")
            finally:
                app.Interactive = True
                if book is not None:
                    book.Close(SaveChanges=False)
                app.Quit()
            saved = load_workbook(target)
            try:
                self.assertEqual(saved[tab]["C2"].value, "00008")
                self.assertEqual(sum(c.value for c in saved[tab]["D"][1:]), 9600)
            finally:
                saved.close()
