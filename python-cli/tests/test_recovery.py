import io
import json
import os
from contextlib import closing
from datetime import datetime, timedelta, timezone
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from uuid import uuid4
from zoneinfo import ZoneInfo
from unittest.mock import Mock, patch

import recovery
import scheduled
import s3_source
import vendor_simulator


@unittest.skipUnless(os.environ.get("S3_EXCEL_RECOVERY_TRIAL"), "Requires synthetic S3 trial")
class LiveRecovery(unittest.TestCase):
    def test_late_receiving(self):
        """Exercise a real S3 missing key and a real retry without writing to S3."""
        trial = Path(os.environ["S3_EXCEL_RECOVERY_TRIAL"]).resolve()
        config = json.loads((trial / "config.json").read_text(encoding="utf-8-sig"))
        for key in ("hourly_prefix", "dipping_prefix", "receiving_prefix"):
            self.assertRegex(config[key], r"^vendor-trial-[0-9a-f]{10}/1/csv/")
        days = sorted((trial / "upload").rglob("dailysales_????-??-??_????-??-??.csv"))
        self.assertTrue(days, "Prepare and upload the complete synthetic trial first")
        day = days[-1].name.split("_")[1]
        now = datetime.fromisoformat(day + "T01:15").replace(tzinfo=ZoneInfo(config["timezone"]))
        config.update(output_dir="reports", retry_minutes=1)
        download = s3_source.download
        reads = []
        with TemporaryDirectory() as tmp:
            root = Path(tmp)
            path = root / "hourly.json"
            path.write_text(json.dumps(config), encoding="utf-8")
            output = root / "reports/hourly" / f"{day}_00"

            def delay_receiving(client, params, limit):
                if params["Key"].startswith(config["receiving_prefix"]):
                    reads.append(params["Key"])
                    self.assertFalse(output.exists())
                    if len(reads) == 1:
                        params = dict(params, Key=params["Key"] + ".absent-" + uuid4().hex)
                return download(client, params, limit)

            with patch("s3_source.download", side_effect=delay_receiving):
                code = scheduled.run("hourly", path, recover=True,
                                     clock=lambda: now.astimezone(timezone.utc))
            events = [json.loads(line) for line in (root / "hourly.jsonl").read_text().splitlines()]
            self.assertEqual(code, 0, events[-1]["status"])
            self.assertEqual([e["status"] for e in events], ["SOURCE", "SAVED"])
            self.assertEqual(events[0]["missing"], ["fuelreceiving 00:00"])
            self.assertEqual(len(reads), 2)
            self.assertEqual(reads[0], reads[1])
            for csv in output.glob("*.csv"):
                expected, = (trial / "upload").rglob(csv.name)
                self.assertEqual(csv.read_bytes(), expected.read_bytes())
            self.assertEqual(len(list(output.glob("*.csv"))), 3)
            self.assertEqual(len(list(output.glob("*.xlsx"))), 1)
            with closing(recovery.connect("hourly", path)) as db:
                self.assertEqual(db.execute("SELECT state, attempts FROM periods").fetchall(),
                                 [("DONE", 2)])


class RecoveryTests(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.folder = Path(temp.name)
        self.config = self.folder / "job.json"
        self.settings = json.loads((scheduled.ROOT / "config.example.json").read_text())
        self.settings.update(bucket="test-recovery-bucket", retry_minutes=0)
        self.save()
        self.now = datetime(2026, 12, 31, 16, 15, tzinfo=timezone.utc)
        self.source = self.folder / "objects"
        for day in (self.now.date(), self.now.date() + timedelta(days=1)):
            vendor_simulator.generate(self.source, self.settings, day)
        self.factory = self.enterContext(patch("s3_source.client_for"))
        self.get = self.factory.return_value.get_object
        self.get.side_effect = self.download

    def save(self):
        self.config.write_text(json.dumps(self.settings))

    def download(self, Bucket, Key):
        data = (self.source / Key).read_bytes()
        return {"Body": io.BytesIO(data), "ContentLength": len(data)}

    def launch(self, job="hourly", hours=0, retry=None):
        return scheduled.run(job, self.config, recover=True, retry=retry,
                             clock=lambda: self.now + timedelta(hours=hours))

    def history(self, job="hourly"):
        scope = recovery.settings(job, self.config)[0]
        with closing(recovery.connect(job, self.config)) as db:
            return db.execute("SELECT period,state,attempts,reason FROM periods WHERE scope=? "
                              "ORDER BY period", (scope,)).fetchall()

    def test_catch_up_across_new_year(self):
        self.assertEqual(self.launch(), 0)
        self.assertEqual(self.launch(hours=3), 0)
        periods = self.history()
        self.assertEqual([p[0] for p in periods], ["2026-12-31T23", "2027-01-01T00",
                                                 "2027-01-01T01", "2027-01-01T02"])
        self.assertTrue(all(p[1:] == ("DONE", 1, "SAVED") for p in periods))
        for snapshot in (self.folder / "reports/hourly").iterdir():
            self.assertEqual(len(list(snapshot.glob("fuel*.csv"))), 2)
        self.get.reset_mock()
        self.assertEqual(self.launch(hours=3), 0)
        self.get.assert_not_called()

    def test_delayed_fuel_and_redaction(self):
        def late(Bucket, Key):
            if "fuelreceiving" in Key:
                raise s3_source.MissingObject("private details")
            return self.download(Bucket, Key)
        self.get.side_effect = late
        self.assertEqual(self.launch(hours=1), 3)
        self.assertFalse((self.folder / "reports").exists())
        self.assertEqual(self.history()[0][1:], ("RETRY", 1, "MISSING"))
        text = (self.folder / "hourly.jsonl").read_text()
        self.assertIn("fuelreceiving 00:00", text)
        for value in ("private details", "00008", "test-recovery-bucket", "1/csv/"):
            self.assertNotIn(value, text)
        self.get.side_effect = self.download
        self.assertEqual(self.launch(hours=2), 0)
        self.assertEqual(self.history()[0][1:], ("DONE", 2, "SAVED"))

    def test_locked_book_then_daily_gap(self):
        folder = self.folder / "reports"
        folder.mkdir()
        lock = folder / "~$December 2026.xlsx"
        lock.touch()
        self.assertEqual(self.launch("daily"), 5)
        self.assertEqual(self.history("daily")[0][3], "LOCKED")
        lock.unlink()
        self.assertEqual(self.launch("daily", 24), 0)
        self.assertEqual(len(list(folder.glob("*.xlsx"))), 2)

    def test_access_review_and_manual_retry(self):
        self.get.side_effect = s3_source.AccessFailure("private response")
        self.assertEqual(self.launch("daily"), 3)
        self.assertEqual(self.history("daily")[0][1:], ("REVIEW", 1, "ACCESS"))
        self.get.side_effect = self.download
        self.assertEqual(self.launch("daily", retry="2026-12-31"), 0)
        with self.assertRaises(ValueError):
            self.launch("daily", retry="2026-12-31")

    def test_retry_delay_limit_and_scope(self):
        self.settings["retry_minutes"] = 5
        self.save()
        delay = Mock()
        execute = Mock(return_value=(3, "NETWORK"))
        for _ in range(2):
            self.assertEqual(recovery.recover("daily", self.config, self.now, execute, sleep=delay), 3)
        self.assertEqual(delay.call_count, 4)
        delay.assert_called_with(300)
        self.assertEqual(self.history("daily")[0][1:], ("REVIEW", 6, "NETWORK"))
        self.settings["prefix"] = "another/"
        self.save()
        self.assertEqual(self.history("daily"), [])

    def test_recovery_retries_same_period_in_one_run(self):
        self.settings["retry_minutes"] = 5
        self.save()
        delay = Mock()
        execute = Mock(side_effect=[(3, "NETWORK"), (5, "LOCKED"), (0, "SAVED")])
        result = recovery.recover("daily", self.config, self.now, execute, sleep=delay)
        self.assertEqual(result, 0)
        self.assertEqual([call.args for call in execute.call_args_list],
                         [("2026-12-31", n) for n in (1, 2, 3)])
        self.assertEqual([call.args for call in delay.call_args_list], [(300,), (300,)])
        self.assertEqual(self.history("daily")[0][1:], ("DONE", 3, "SAVED"))

    def test_check_leaves_queue_alone(self):
        code = scheduled.run("daily", self.config, check=True, recover=True, clock=lambda: self.now)
        self.assertEqual(code, 0)
        self.assertFalse((self.folder / "reports").exists())
        self.assertFalse((self.folder / "daily.sqlite3").exists())

    def test_interrupted_attempt_and_limit(self):
        fail = Mock(side_effect=KeyboardInterrupt)
        with self.assertRaises(KeyboardInterrupt):
            recovery.recover("hourly", self.config, self.now, fail)
        self.assertEqual(self.history()[0][1], "PENDING")
        execute = Mock(return_value=(0, "UNCHANGED"))
        later = self.now + timedelta(hours=8)
        recovery.recover("hourly", self.config, later, execute)
        self.assertEqual(execute.call_count, 6)
        self.assertEqual(execute.call_args_list[0].args[0], "2027-01-01T07")
        recovery.recover("hourly", self.config, later, execute)
        self.assertEqual(execute.call_count, 9)

    def test_changed_day_requires_review(self):
        self.assertEqual(self.launch("daily"), 0)
        report = self.folder / "reports/December 2026.xlsx"
        before = report.read_bytes()
        source = next(self.source.rglob("dailysales_2026-12-31_2026-12-31.csv"))
        source.write_bytes(source.read_bytes().replace(b"150.00", b"200.00"))
        # Simulate an interruption after publication, before recording success.
        with closing(recovery.connect("daily", self.config)) as db:
            with db:
                db.execute("UPDATE periods SET state='PENDING'")
        self.assertEqual(self.launch("daily"), 5)
        self.assertEqual(self.history("daily")[0][1], "REVIEW")
        self.assertEqual(report.read_bytes(), before)
