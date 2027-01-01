"""Set S3_EXCEL_LIVE_TEST=1 to run with a disposable Excel instance on Windows."""
import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import load_workbook

import cli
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
