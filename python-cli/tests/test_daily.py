import io
import shutil
import sys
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
        self.invoke(0, "--check")
        self.assertIn("UNCHANGED", self.invoke(0))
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

    def test_correction(self):
        self.invoke(0)
        original = self.csv.read_text()
        self.csv.write_text(original.replace("12-20", "12-17"))
        self.invoke(0, day="2026-12-17")
        before = self.report.read_bytes()
        self.csv.write_text(original.splitlines()[0] + "\n2026-12-20,00008,99.99\n")
        self.invoke(5)
        self.invoke(5, "--check")
        self.invoke(0, "--check", "--replace")
        self.assertEqual(before, self.report.read_bytes())
        self.invoke(0, "--replace")
        self.assertIn(before, [p.read_bytes() for p in self.report.parent.glob("*.bak.xlsx")])
        book = load_workbook(self.report)
        self.assertEqual(book.sheetnames, ["17", "20", "_import"])
        self.assertEqual(book["17"]["C3"].value, 250)
        self.assertEqual(book["20"]["C2"].value, 99.99)
        self.assertIsNone(book["20"]["B3"].value)
        book.close()
        self.assertIn("UNCHANGED", self.invoke(0))

    def test_manual_edits(self):
        self.invoke(0)
        book = load_workbook(self.report)
        book["20"]["B2"] = "edited"
        book.save(self.report)
        before = self.report.read_bytes()
        self.invoke(5, "--replace")
        self.csv.write_text(self.csv.read_text().replace("12-20", "12-17"))
        self.invoke(5, day="2026-12-17")
        self.assertEqual(before, self.report.read_bytes())

    def test_expansion(self):
        self.invoke(0)
        book = load_workbook(self.report)
        book["20"]["B4"] = "occupied"
        book.save(self.report)
        before = self.report.read_bytes()
        self.csv.write_text(self.csv.read_text().rstrip() + "\n2026-12-20,00010,2.00")
        self.invoke(5, "--replace")
        self.assertEqual(before, self.report.read_bytes())

    def test_locks(self):
        self.invoke(0)
        before = self.report.read_bytes()
        for lock in (self.report.with_suffix(".xlsx.lock"),
                     self.report.with_name("~$" + self.report.name)):
            lock.touch()
            self.invoke(5)
            lock.unlink()
        if sys.platform == "win32":
            with self.report.open("rb"):
                self.invoke(5)
        self.assertEqual(before, self.report.read_bytes())

    def test_failures_preserve_report(self):
        self.invoke(0)
        before = self.report.read_bytes()
        original = self.csv.read_text()
        for value in ("NaN", "1.234"):
            self.csv.write_text(original.replace("150.00", value))
            self.invoke(4, "--replace")
        self.csv.write_text(original.replace("12-20", "12-17"))
        self.invoke(4, "--replace")
        for method in ("openpyxl.Workbook.save", "workbook.verify", "publish.os.replace"):
            with patch(method, side_effect=OSError):
                self.invoke(6, day="2026-12-17")
            self.assertEqual(before, self.report.read_bytes())
        with patch("publish.snapshot", return_value=b"changed"):
            self.invoke(5, day="2026-12-17")
        self.assertEqual(before, self.report.read_bytes())

    def test_duplicate_and_unknown_tabs(self):
        self.csv.write_text(self.csv.read_text().replace("12-20", "12-01"))
        self.invoke(0, day="2026-12-01")
        original = self.report.read_bytes()
        for title in ("1", "Summary"):
            self.report.write_bytes(original)
            book = load_workbook(self.report)
            book.create_sheet(title)["A1"] = "protected"
            book.save(self.report)
            before = self.report.read_bytes()
            self.invoke(5, "--replace", day="2026-12-01")
            self.assertEqual(before, self.report.read_bytes())

    def test_alternate_filename(self):
        self.invoke(0)
        self.report.rename(self.report.with_name("Sales-2026-12.xlsx"))
        self.invoke(5)
        self.assertFalse(self.report.exists())
