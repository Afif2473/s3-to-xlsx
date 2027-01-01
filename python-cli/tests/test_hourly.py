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
import hourly

ROOT = Path(__file__).resolve().parents[1]
DAY = "2026-02-05"


class Hourly(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.config = self.root / "config.json"
        self.settings = json.loads((ROOT / "config.example.json").read_text())
        self.settings["bucket"] = "synthetic-hourly"
        self.config.write_text(json.dumps(self.settings))
        self.clock = Mock(return_value=datetime(2026, 2, 4, 18, 15, tzinfo=timezone.utc))
        self.sales = b"SaleDate,SaleTime,StationID,RevenueMYR,Note\n2026-02-05,00:59:59,00008,1.50,=1+1\n"
        self.fuel = b"StationID,Litres\n00008,500\n"
        self.sources = {hourly.filename(DAY, 0): self.sales,
                        hourly.filename(DAY, 1): self.sales.replace(b"00:", b"01:"),
                        hourly.filename(DAY, 1, "fueldipping"): self.fuel,
                        hourly.filename(DAY, 1, "fuelreceiving"): self.fuel}
        for name, data in self.sources.items():
            (self.root / name).write_bytes(data)
        self.folder = self.root / "reports/hourly/2026-02-05_01"
        self.report = self.folder / "Sales_2026-02-05_01.xlsx"

    def run_cli(self, code, *args, local=True):
        output = io.StringIO()
        options = ["--config", str(self.config), "--hourly", *args]
        if local:
            options.extend(["--csv-dir", str(self.root)])
        with redirect_stdout(output), redirect_stderr(output):
            result = cli.main(options, clock=self.clock)
        self.assertEqual(result, code, output.getvalue())
        return output.getvalue()

    def test_snapshot(self):
        self.assertIn("CHECKED", self.run_cli(0, "--check"))
        self.assertFalse(self.folder.exists())
        self.assertIn("RevenueMYR=3.00", self.run_cli(0))
        for name, data in self.sources.items():
            self.assertEqual((self.folder / name).read_bytes(), data)
        before = self.report.read_bytes()
        self.assertIn("UNCHANGED", self.run_cli(0))
        self.assertEqual(self.report.read_bytes(), before)
        book = load_workbook(self.report)
        self.assertEqual(book.sheetnames, ["0", "1", "_import"])
        self.assertEqual(book["0"]["C2"].value, "00008")
        self.assertEqual(book["1"]["E2"].data_type, "s")
        book["1"]["C2"] = "edited"
        book.save(self.report)
        book.close()
        self.run_cli(5)

    def test_missing_invalid_and_failure(self):
        path = self.root / hourly.filename(DAY, 1, "fuelreceiving")
        path.unlink()
        self.assertIn("fuelreceiving", self.run_cli(3))
        path.write_bytes(b"a,a\n1,2")
        self.run_cli(4)
        path.write_bytes(self.fuel)
        with patch("workbook.verify", side_effect=ValueError):
            self.run_cli(6)
        (self.root / hourly.filename(DAY, 1)).write_bytes(self.sales)
        self.run_cli(4)
        self.assertFalse(self.folder.exists())

    def test_midnight(self):
        self.clock.return_value = datetime(2026, 12, 31, 16, 10, tzinfo=timezone.utc)
        output = self.run_cli(3)
        self.clock.assert_called_once()
        self.assertIn("2026-12-31 00:00", output)
        self.assertIn("2026-12-31 23:00", output)
        self.assertIn("fueldipping 23:00", output)
        day = "2026-12-31"
        for n in range(24):
            sales = self.sales.replace(DAY.encode(), day.encode()).replace(b"00:", f"{n:02}:".encode())
            (self.root / hourly.filename(day, n)).write_bytes(sales)
        for feed in ("fueldipping", "fuelreceiving"):
            (self.root / hourly.filename(day, 23, feed)).write_bytes(self.fuel)
        self.assertIn("hours=24 through=23  rows=24  RevenueMYR=36.00", self.run_cli(0))
        report = self.root / "reports/hourly/2026-12-31_23/Sales_2026-12-31_23.xlsx"
        book = load_workbook(report)
        self.assertEqual(book.sheetnames, [str(n) for n in range(24)] + ["_import"])
        book.close()

    def test_changed_fuel_and_empty_sales(self):
        path = self.root / hourly.filename(DAY, 1)
        original = path.read_bytes()
        path.write_bytes(original.splitlines()[0])
        self.run_cli(4)
        self.assertFalse(self.folder.exists())
        path.write_bytes(original)
        self.run_cli(0)
        name = hourly.filename(DAY, 1, "fueldipping")
        (self.root / name).write_bytes(self.fuel.replace(b"500", b"600"))
        self.run_cli(5)
        self.assertEqual((self.folder / name).read_bytes(), self.fuel)

    def test_bad_modes(self):
        for args in (["--date", DAY, "--through-hour", "2"], ["--through-hour", "1"],
                     ["--replace"], ["--month", "2026-01"], ["--csv", "other.csv"]):
            self.run_cli(2, *args)

    def test_direct_keys(self):
        with patch("s3_source.client_for") as factory:
            def get(**params):
                data = self.sources[params["Key"].split("/")[-1]]
                return {"Body": io.BytesIO(data), "ContentLength": len(data)}
            client = factory.return_value
            client.get_object.side_effect = get
            self.run_cli(0, "--date", DAY, "--through-hour", "1", local=False)
            factory.assert_called_once()
            keys = [call.kwargs["Key"] for call in client.get_object.call_args_list]
            paths = ["daily-sales", "daily-sales", "fuel-dipping", "fuel-receiving"]
            self.assertEqual(keys, [f"1/csv/{prefix}/hour/year=2026/month=2/day=5/{name}"
                                    for prefix, name in zip(paths, self.sources)])
