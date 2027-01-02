"""Synthetic outlet records only. No live credentials or production files."""
import io
import json
import os
import unittest
from contextlib import redirect_stderr, redirect_stdout
from datetime import date, datetime, timezone
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

from openpyxl import load_workbook

import automation
import cli
import hourly
import scheduled
from validation import load_config, parse_daily

DAY = date(2026, 12, 31)
HEADER = ("outlet_id site_id station start_date end_date txn_ron95 amt_ron95 vol_ron95 "
          "txn_ron97 amt_ron97 vol_ron97 txn_dd amt_dd vol_dd txn_de amt_de vol_de "
          "txn_cstore qty_cstore amt_cstore").split()


def export(**overrides):
    row = dict.fromkeys(HEADER, "0")
    row.update(outlet_id="00008", site_id="009", station="=1+2",
               start_date=f"{DAY} 00:00:12", end_date=f"{DAY} 00:59:59",
               txn_ron95="5", amt_ron95="12.34", vol_ron95="5.123", qty_cstore="2")
    row.update(overrides)
    inactive = ["00009", "", "", "", ""] + ["0"] * 15
    return (",".join(HEADER) + "\n" + ",".join(row.values()) + "\n" + ",".join(inactive) + "\n").encode()


class OutletTests(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.daily = self.root / "daily.json"
        self.hourly = self.root / "hourly.json"
        with patch.object(automation, "SETTINGS", self.root), redirect_stdout(io.StringIO()):
            automation.initialize(outlet=True)
        for path in (self.daily, self.hourly):
            config = json.loads(path.read_text())
            self.assertNotIn("date_column", config)
            config["bucket"] = "sample-outlet-test"
            path.write_text(json.dumps(config))

    def test_config_diagnostics_before_s3(self):
        args = ["--config", str(self.daily), "--check"]
        for content, message in (('{"bucket":', "line 1"), (self.daily.read_text(), "prefix")):
            if "prefix" in content:
                content = json.dumps(dict(json.loads(content), prefix="bad"))
            self.daily.write_text(content)
            output = io.StringIO()
            with redirect_stderr(output), patch("s3_source.client_for") as client:
                self.assertEqual(cli.main(args), 2)
                client.assert_not_called()
            self.assertIn(message, output.getvalue())
            self.assertNotIn("sample-outlet-test", output.getvalue())

    def test_compact_scheduled_hourly_and_daily(self):
        def fetch(client, params, limit):
            key = params["Key"]
            if "fuel-" in key:
                return b"station,litres\n00008,125\n"
            if "/day/" in key:
                self.assertTrue(key.endswith(f"year=2026/month=12/dailysales_{DAY}_{DAY}.csv"))
                return export(start_date=str(DAY), end_date=str(DAY))
            self.assertTrue(key.endswith(hourly.filename(DAY, 0)))
            return export()

        with patch("s3_source.client_for"), patch("s3_source.download", side_effect=fetch) as get:
            for job, path, hour in (("hourly", self.hourly, 17), ("daily", self.daily, 16)):
                now = datetime(2026, 12, 30 if job == "hourly" else 31, hour, 15, tzinfo=timezone.utc)
                for _ in range(2):
                    self.assertEqual(scheduled.run(job, path, clock=lambda: now, recover=True), 0)
            self.assertEqual(get.call_count, 4)
        folder = self.root / f"reports/hourly/{DAY}_00"
        self.assertEqual((folder / hourly.filename(DAY, 0)).read_bytes(), export())
        self.assertEqual(len(list(folder.glob("*.csv"))), 3)
        book = load_workbook(folder / f"Sales_{DAY}_00.xlsx")
        sheet = book["0"]
        self.assertEqual(list(next(sheet.values)), HEADER)
        self.assertEqual([c.value for c in sheet[2][:3]], ["00008", "009", "=1+2"])
        self.assertEqual(sheet["C2"].data_type, "s")
        self.assertEqual(sheet["D2"].value, datetime(2026, 12, 31, 0, 0, 12))
        self.assertEqual([c.value for c in sheet[2][5:8]], [5, 12.34, 5.123])
        self.assertEqual([c.number_format for c in sheet[2][5:8]], ["0", "0.00", "0.000"])
        self.assertEqual(sheet["S2"].value, 2)
        self.assertEqual([c.value for c in sheet[3][:5]], ["00009", None, None, None, None])
        book.close()
        book = load_workbook(self.root / "reports/December 2026.xlsx")
        self.assertEqual(book["31"]["D2"].value.date(), DAY)
        book.close()

    @unittest.skipUnless(os.environ.get("S3_EXCEL_LIVE_TEST") == "1", "Requires desktop Excel")
    def test_open_outlet_workbook(self):
        import win32com.client as com
        settings = json.loads(self.daily.read_text())
        settings["live_daily"] = True
        self.daily.write_text(json.dumps(settings))
        target = self.root / "reports/December 2026.xlsx"

        def run(day):
            path = self.root / f"{day}.csv"
            path.write_bytes(export().replace(str(DAY).encode(), day.encode()))
            return cli.main(["--config", str(self.daily), "--csv", str(path), "--date", day])

        self.assertEqual(run("2026-12-30"), 0)
        app = com.DispatchEx("Excel.Application")
        book = None
        try:
            app.Visible = True
            app.DisplayAlerts = False
            book = app.Workbooks.Open(str(target))
            self.assertEqual(run(str(DAY)), 0)
            self.assertEqual(book.Sheets("31").Range("A2").Value2, "00008")
            self.assertFalse(book.Sheets("31").Range("C2").HasFormula)
            self.assertEqual(book.Sheets("31").Range("H2").Value2, 5.123)
        finally:
            if book is not None:
                book.Close(SaveChanges=False)
            app.Quit()
        before = target.read_bytes()
        self.assertEqual(run(str(DAY)), 0)
        self.assertEqual(target.read_bytes(), before)

    def test_validation_rejects_invalid_activity_and_periods(self):
        config = load_config(self.hourly)
        for changes in (dict(start_date="", end_date=""), dict(end_date=""), dict(outlet_id=""),
                        dict(start_date=f"{DAY} 00:60:00"), dict(end_date=f"{DAY} 01:00:00"),
                        dict(start_date="2026-12-30 00:02:00"), dict(end_date=f"{DAY} 00:00:01"),
                        dict(amt_dd="1.111"), dict(vol_dd="1.1111"), dict(txn_de="1.2"),
                        dict(qty_cstore="1e3"), dict(start_date=str(DAY), end_date=str(DAY))):
            with self.subTest(changes=changes), self.assertRaises(ValueError):
                parse_daily(export(**changes), DAY, config, hour=0)
        with self.assertRaises(ValueError):
            parse_daily(export().replace(b"qty_cstore", b"other"), DAY, config)

    def test_daily_atomicity_and_legacy_configuration(self):
        source = self.root / hourly.filename(DAY, 0)
        source.write_bytes(export())
        def run(path, config=self.daily):
            with redirect_stdout(io.StringIO()), redirect_stderr(io.StringIO()):
                return cli.main(["--config", str(config), "--csv", str(path), "--date", str(DAY)])
        self.assertEqual(run(source), 4)
        report = self.root / "reports/December 2026.xlsx"
        self.assertFalse(report.exists())
        daily = self.root / "complete.csv"
        daily.write_bytes(export())
        legacy = json.loads((automation.ROOT / "config.example.json").read_text())
        legacy_path = self.root / "legacy.json"
        legacy_path.write_text(json.dumps(legacy))
        self.assertEqual(run(daily, legacy_path), 0)
        before = report.read_bytes()
        self.assertEqual(run(daily), 0)
        self.assertEqual(report.read_bytes(), before)
        daily.write_bytes(export(amt_dd="2.121"))
        self.assertEqual(run(daily), 4)
        self.assertEqual(report.read_bytes(), before)
        daily.write_bytes(export())
        book = load_workbook(report)
        book["31"]["D2"] = datetime(2026, 12, 31, 0, 5)
        book.save(report)
        book.close()
        before = report.read_bytes()
        self.assertEqual(run(daily), 5)
        self.assertEqual(report.read_bytes(), before)
