import io
import json
import tempfile
import unittest
from contextlib import redirect_stdout
from datetime import datetime, timezone
from pathlib import Path
from unittest.mock import patch

from openpyxl import load_workbook

import automation
import scheduled
import vendor_simulator as vendor


class VendorTrial(unittest.TestCase):
    def test_generated_keys_and_rollover(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            trial = root / "trial"
            (root / "daily.json").write_text(json.dumps({
                "region": "ap-southeast-2", "bucket": "synthetic-test-bucket",
                "timezone": "Asia/Kuala_Lumpur", "credential_provider": "windows",
                "aws_profile": None, "output_dir": "must-not-reuse",
            }))
            now = datetime(2026, 12, 31, 16, 15, tzinfo=timezone.utc)
            with patch.object(automation, "SETTINGS", root), redirect_stdout(io.StringIO()):
                vendor.prepare(trial, now)
                with self.assertRaises(FileExistsError):
                    vendor.prepare(trial, now)
            config = trial / "config.json"
            self.assertEqual(len(list((trial / "upload").rglob("*.csv"))), 146)
            def get_object(Bucket, Key):
                self.assertEqual(Bucket, "synthetic-test-bucket")
                self.assertTrue(Key.startswith("vendor-trial-"))
                raw = (trial / "upload" / Key).read_bytes()
                return {"Body": io.BytesIO(raw), "ContentLength": len(raw)}
            with patch("s3_source.client_for") as factory:
                factory.return_value.get_object.side_effect = get_object
                for job in vendor.JOBS:
                    self.assertEqual(scheduled.run(job, config, clock=lambda: now), 0)
                self.assertEqual(factory.return_value.get_object.call_count, 27)
                later = datetime(2027, 1, 1, 11, 15, tzinfo=timezone.utc)
                self.assertEqual(scheduled.run("hourly", config, clock=lambda: later), 0)
            reports = trial / "reports"
            book = load_workbook(reports / "December 2026.xlsx")
            self.assertEqual(sum(c.value for c in book["31"]["D"][1:]), 9600)
            book.close()
            for name, count in (("2026-12-31_23", 24), ("2027-01-01_18", 19)):
                book = load_workbook(reports / "hourly" / name / f"Sales_{name}.xlsx")
                self.assertEqual(len(book.sheetnames), count + 1)
                self.assertEqual(sum(book[str(i)]["D2"].value + book[str(i)]["D3"].value
                                     for i in range(count)), count * 400)
                book.close()
            self.assertFalse((root / "must-not-reuse").exists())
