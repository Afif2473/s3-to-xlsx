import io
import json
import tempfile
import unittest
from contextlib import redirect_stderr, redirect_stdout
from datetime import datetime, timezone
from pathlib import Path
from unittest.mock import Mock, patch

from openpyxl import load_workbook

import cli

ROOT = Path(__file__).resolve().parents[1]


class Monthly(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.config = self.root / "config.json"
        settings = json.loads((ROOT / "config.example.json").read_text())
        settings["bucket"] = "synthetic-month"
        self.config.write_text(json.dumps(settings))
        self.report = self.root / "reports/February 2024.xlsx"
        self.clock = Mock(return_value=datetime(2024, 2, 29, 16, tzinfo=timezone.utc))
        self.args = ["--month", "2024-02", "--csv-dir", str(self.root)]
        for day in reversed(range(1, 30)):
            self.write(day)

    def path(self, day):
        value = f"2024-02-{day:02}"
        return self.root / f"dailysales_{value}_{value}.csv"

    def write(self, day, amount="2.01"):
        self.path(day).write_text("SaleDate,StationID,RevenueMYR\n"
                                  f"2024-02-{day:02},00008,{amount}\n")

    def invoke(self, expected, *args):
        output = io.StringIO()
        with redirect_stdout(output), redirect_stderr(output):
            result = cli.main(["--config", str(self.config), *args], clock=self.clock)
        self.assertEqual(result, expected, output.getvalue())
        return output.getvalue()

    def test_month_with_existing_day(self):
        self.invoke(0, "--date", "2024-02-17", "--csv", str(self.path(17)))
        before = self.report.read_bytes()
        with patch("cli.publish", wraps=cli.publish) as publish:
            self.invoke(0, *self.args, "--check")
            self.assertEqual(self.report.read_bytes(), before)
            self.assertIn("days=29  rows=29  RevenueMYR=58.29", self.invoke(0, *self.args))
            publish.assert_called_once()
        backups = list(self.report.parent.glob("*.bak.xlsx"))
        self.assertEqual([p.read_bytes() for p in backups], [before])
        book = load_workbook(self.report)
        self.assertEqual(book.sheetnames, [f"{n:02}" for n in range(1, 30)] + ["_import"])
        book.close()
        before = self.report.read_bytes()
        self.assertIn("UNCHANGED", self.invoke(0, *self.args))
        self.assertEqual(self.report.read_bytes(), before)

    def test_missing_invalid_and_corrected(self):
        self.invoke(0, *self.args)
        before = self.report.read_bytes()
        self.path(1).unlink()
        self.path(29).unlink()
        message = self.invoke(3, *self.args)
        self.assertIn("2024-02-01", message)
        self.assertIn("2024-02-29", message)
        self.write(1, "3.01")
        self.write(29, "NaN")
        self.invoke(4, *self.args, "--replace")
        self.write(29)
        self.invoke(5, *self.args)
        with patch("workbook.verify", side_effect=ValueError):
            self.invoke(6, *self.args, "--replace")
        self.assertEqual(before, self.report.read_bytes())
        self.assertIn("59.29", self.invoke(0, *self.args, "--replace"))
        book = load_workbook(self.report)
        book["29"]["B2"] = "edited"
        book.save(self.report)
        book.close()
        before = self.report.read_bytes()
        self.write(1)
        self.invoke(5, *self.args, "--replace")
        self.assertEqual(before, self.report.read_bytes())

    def test_usage(self):
        for args in (["--month", "2024-03"], ["--month", "2024-2"],
                     ["--month", "2024-13"], ["--csv-dir", "."],
                     self.args + ["--date", "2024-02-01"], self.args + ["--prompt-aws"],
                     self.args + ["--csv", "day.csv"]):
            self.invoke(2, *args)
        self.assertFalse(self.report.parent.exists())

    def test_schema_change(self):
        self.path(29).write_text("StationID,SaleDate,RevenueMYR\n00008,2024-02-29,2.01\n")
        self.invoke(4, *self.args)
        self.assertFalse(self.report.parent.exists())
