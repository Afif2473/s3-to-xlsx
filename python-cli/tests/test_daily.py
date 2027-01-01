import io
import shutil
import tempfile
import unittest
from contextlib import redirect_stdout, redirect_stderr
from pathlib import Path
from unittest.mock import patch

from openpyxl import load_workbook

import cli

ROOT = Path(__file__).resolve().parents[1]


class Daily(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.folder = Path(tmp.name)
        self.config = self.folder / "config.json"
        shutil.copy(ROOT / "config.example.json", self.config)
        self.csv = self.folder / "day.csv"
        shutil.copy(ROOT / "samples/day.csv", self.csv)
        self.report = self.folder / "reports" / "December 2026.xlsx"

    def invoke(self, code, *flags, day="2026-12-20"):
        stream = io.StringIO()
        with redirect_stdout(stream), redirect_stderr(stream):
            result = cli.main(["--config", str(self.config), "--csv", str(self.csv),
                               "--date", day, *flags])
        self.assertEqual(result, code, stream.getvalue())
        return stream.getvalue()

    def test_check(self):
        with patch("socket.socket.connect", side_effect=AssertionError), patch("cli.publish") as save:
            self.assertIn("RevenueMYR=400.00", self.invoke(0, "--check"))
            save.assert_not_called()
        self.assertFalse(self.report.parent.exists())

    def test_round_trip(self):
        self.invoke(0)
        book = load_workbook(self.report)
        sheet = book["20"]
        self.assertEqual(sheet.freeze_panes, "A2")
        self.assertEqual(sheet.auto_filter.ref, "A1:C3")
        self.assertEqual(sheet["B2"].value, "00008")
        self.assertEqual(sheet["B2"].data_type, "s")
        self.assertEqual(sheet["C2"].value + sheet["C3"].value, 400)
        self.assertEqual(sheet["C2"].number_format, "0.00")
        book.close()
        before = self.report.read_bytes()
        self.invoke(5, "--check")
        self.invoke(5)
        self.assertEqual(before, self.report.read_bytes())

    def test_literal_text(self):
        self.csv.write_text('SaleDate,StationID,RevenueMYR,Note,Other\n'
                            '2026-12-20,12345678901234567890,1,"=SUM(1,2)",\n',
                            encoding="utf-8-sig")
        self.invoke(0)
        book = load_workbook(self.report)
        sheet = book["20"]
        self.assertEqual(sheet["B2"].value, "12345678901234567890")
        self.assertEqual(sheet["D2"].data_type, "s")
        self.assertEqual(sheet["D2"].value, "=SUM(1,2)")
        self.assertIsNone(sheet["E2"].value)
        book.close()

    def test_invalid(self):
        original = self.csv.read_text()
        for bad in ["", original.splitlines()[0], original.replace("StationID", ""),
                    original.replace("StationID", "SaleDate"), original + "short,row",
                    original.replace("250.00", '"250'), original.replace("00009", ""),
                    original.replace("2026-12-20", "2026-12-19", 1),
                    *(original.replace("250.00", v) for v in ("NaN","Inf","0.005","1e9","1"*16))]:
            with self.subTest(bad=bad):
                self.csv.write_text(bad)
                self.invoke(4)
        self.csv.write_bytes(b"\xff")
        self.invoke(4)
        self.invoke(2, day="2026-02-29")
        self.csv.unlink()
        self.invoke(3)
        self.assertFalse(self.report.parent.exists())

    def test_failed_verification(self):
        with patch("workbook.verify", side_effect=ValueError):
            self.invoke(6)
        self.assertEqual(list(self.report.parent.iterdir()), [])

    def test_january(self):
        self.csv.write_text(self.csv.read_text().replace("2026-12-20", "2027-01-01"))
        self.assertIn("January 2027.xlsx  sheet=01", self.invoke(0, day="2027-01-01"))
