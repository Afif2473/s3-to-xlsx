"""Compare a reopened monthly report to the repository's synthetic daily exports."""
import csv
import importlib.util
import io
import shutil
import tempfile
import unittest
from contextlib import redirect_stdout
from datetime import date
from decimal import Decimal
from pathlib import Path

from openpyxl import load_workbook

import cli

ROOT = Path(__file__).resolve().parents[1]
EXPECTED = {
    "17": (2668, Decimal("249120.96")),
    "19": (2666, Decimal("249591.38")),
    "20": (2676, Decimal("245632.37")),
}


def demo_sources(folder):
    # Use an isolated module so changing the output root cannot affect other tests.
    script = ROOT.parent / "aws-demo" / "generate_sales.py"
    spec = importlib.util.spec_from_file_location("demo_sales", script)
    generator = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(generator)
    generator.root = folder / "fixtures" / "year=2026"
    return {tab: generator.generate(date(2026, 12, int(tab))) for tab in EXPECTED}


class DemoComparison(unittest.TestCase):
    def check_day(self, sheet, source):
        expected_count, expected_total = EXPECTED[sheet.title]
        with source.open(encoding="utf-8-sig", newline="") as stream:
            reader = csv.reader(stream)
            headers = next(reader)
            rows = sheet.rows
            self.assertEqual([cell.value for cell in next(rows)], headers)
            revenue = headers.index("RevenueMYR")
            station = headers.index("StationID")
            total = Decimal(0)
            count = 0
            for fields, cells in zip(reader, rows, strict=True):
                self.assertEqual(cells[station].data_type, "s")
                self.assertEqual(cells[revenue].data_type, "n")
                values = [cell.value for cell in cells]
                amount = Decimal(str(values[revenue]))
                total += amount
                values[revenue] = f"{amount:.2f}"
                self.assertEqual(values, fields, f"Mismatch on {sheet.title} row {count + 2}")
                count += 1
        self.assertEqual((count, total), (expected_count, expected_total))

    def test_generated_december_sales(self):
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp)
            sources = demo_sources(folder)
            config = folder / "config.json"
            shutil.copyfile(ROOT / "config.example.json", config)
            report = folder / "reports" / "December 2026.xlsx"
            for tab in ("20", "17", "19", "20"):
                repeat = tab == "20" and report.exists()
                if repeat:
                    before = report.read_bytes()
                output = io.StringIO()
                with redirect_stdout(output):
                    status = cli.main(["--config", str(config), "--csv", str(sources[tab]),
                                       "--date", f"2026-12-{tab}"])
                self.assertEqual(status, 0, output.getvalue())
                count, total = EXPECTED[tab]
                self.assertIn(f"sheet={tab}  rows={count}  RevenueMYR={total}", output.getvalue())
                if repeat:
                    self.assertIn("UNCHANGED", output.getvalue())
                    self.assertEqual(before, report.read_bytes())
                else:
                    self.assertIn("SAVED", output.getvalue())

            book = load_workbook(report, read_only=True)
            try:
                self.assertEqual(book.sheetnames, ["17", "19", "20", "_import"])
                self.assertEqual(book["_import"].sheet_state, "hidden")
                for tab, source in sources.items():
                    with self.subTest(day=tab):
                        self.check_day(book[tab], source)
            finally:
                book.close()
