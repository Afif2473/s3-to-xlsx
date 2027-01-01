import io
import json
import tempfile
import unittest
from contextlib import redirect_stderr, redirect_stdout
from datetime import datetime, timezone
from pathlib import Path
from unittest.mock import Mock, patch

import boto3
from botocore import UNSIGNED
from botocore.config import Config
from botocore.exceptions import NoCredentialsError
from botocore.stub import Stubber
from openpyxl import load_workbook

import cli
import s3_source

ROOT = Path(__file__).resolve().parents[1]
SAMPLE = (ROOT / "samples/day.csv").read_bytes()
DATE = "2026-12-20"
CLIENT_FOR = s3_source.client_for


class S3Tests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.folder = Path(tmp.name)
        self.config = self.folder / "config.json"
        self.settings = json.loads((ROOT / "config.example.json").read_text())
        self.settings["bucket"] = "synthetic-test-bucket"
        self.report = self.folder / "reports/December 2026.xlsx"
        self.enterContext(patch("socket.socket.connect", side_effect=AssertionError))
        self.pause = self.enterContext(patch("s3_source.time.sleep"))
        client = boto3.Session().client("s3", region_name="ap-southeast-2",
                                        config=Config(signature_version=UNSIGNED))
        self.stub = self.enterContext(Stubber(client))
        self.factory = self.enterContext(patch("s3_source.client_for", return_value=client))

    def params(self, day=DATE):
        key = (f"1/csv/daily-sales/day/year={day[:4]}/month={day[5:7]}/"
               f"dailysales_{day}_{day}.csv")
        return {"Bucket": "synthetic-test-bucket", "Key": key}

    def response(self, data=SAMPLE, day=DATE, size=None):
        body = io.BytesIO(data)
        self.stub.add_response("get_object", {
            "Body": body, "ContentLength": len(data) if size is None else size
        }, self.params(day))
        return body

    def failure(self, code, status):
        self.stub.add_client_error("get_object", code, "private response", status,
                                   expected_params=self.params())

    def invoke(self, expected, *args, clock=None):
        self.config.write_text(json.dumps(self.settings))
        output = io.StringIO()
        with redirect_stderr(output), redirect_stdout(output):
            status = cli.main(["--config", str(self.config), *args], clock=clock)
        self.assertEqual(status, expected, output.getvalue())
        self.stub.assert_no_pending_responses()
        for private in ("private response", "synthetic-test-bucket", "dailysales_", "00008"):
            self.assertNotIn(private, output.getvalue())
        return output.getvalue()

    def test_get_check_save_repeat(self):
        for flags, status in [(("--check",), "CHECKED"), ((), "SAVED"), ((), "UNCHANGED")]:
            stream = self.response()
            result = self.invoke(0, "--date", DATE, *flags)
            self.assertTrue(stream.closed)
            self.assertIn(status, result)
            self.assertIn("400.00", result)
            if flags:
                self.assertFalse(self.report.parent.exists())
        book = load_workbook(self.report)
        self.assertEqual(book["20"]["B2"].value, "00008")
        book.close()
        before = self.report.read_bytes()
        self.response(SAMPLE.replace(b"250.00", b"NaN"))
        self.invoke(4, "--date", DATE, "--replace")
        self.assertEqual(before, self.report.read_bytes())

    def test_reporting_zone(self):
        for year, month, day in [(2026, 12, "2026-12-31"), (2024, 2, "2024-02-29"),
                                 (2025, 2, "2025-02-28")]:
            clock = Mock(return_value=datetime(year, month, int(day[-2:]), 16, tzinfo=timezone.utc))
            self.response(SAMPLE.replace(DATE.encode(), day.encode()), day)
            self.assertIn(day, self.invoke(0, "--check", clock=clock))
            clock.assert_called_once()

    def test_errors(self):
        for code, status, description in [("NoSuchKey", 404, "missing"),
                                          ("AccessDenied", 403, "denied"),
                                          ("ExpiredToken", 403, "expired")]:
            self.failure(code, status)
            self.assertIn(description, self.invoke(3, "--date", DATE))
        self.factory.side_effect = NoCredentialsError()
        self.assertIn("credentials", self.invoke(3, "--date", DATE))
        self.pause.assert_not_called()
        self.assertFalse(self.report.parent.exists())

    def test_retry_budget(self):
        for _ in range(3):
            self.failure("SlowDown", 503)
        self.assertIn("retry limit", self.invoke(3, "--date", DATE))
        self.assertEqual(self.pause.call_count, 2)
        self.assertFalse(self.report.parent.exists())

    def test_partial_response_retries_same_key(self):
        self.failure("SlowDown", 503)
        self.response(SAMPLE[:-1], size=len(SAMPLE))
        self.response()
        self.invoke(0, "--date", DATE, "--check")
        self.assertEqual(self.pause.call_count, 2)

    def test_limits(self):
        self.settings["max_bytes"] = len(SAMPLE)-1
        for size in (len(SAMPLE), len(SAMPLE)-1):
            body = self.response(size=size)
            self.invoke(3, "--date", DATE)
            self.assertTrue(body.closed)
        self.assertFalse(self.report.parent.exists())

    def test_invalid_config_and_local_mode(self):
        self.invoke(2, "--csv", str(ROOT / "samples/day.csv"))
        self.invoke(2, "--date", "2026-02-29")
        self.settings["key_pattern"] = "{date}/{unknown}.csv"
        self.invoke(2, "--date", DATE)
        self.invoke(0, "--csv", str(ROOT / "samples/day.csv"), "--date", DATE, "--check")
        self.factory.assert_not_called()

    def test_profile_and_sdk_retry_config(self):
        with patch("s3_source.boto3.Session") as session:
            self.settings["aws_profile"] = "demo"
            CLIENT_FOR(self.settings)
            session.assert_called_once_with(profile_name="demo")
            options = session.return_value.client.call_args.kwargs
            self.assertEqual(options["region_name"], "ap-southeast-2")
            self.assertEqual(options["config"].retries["total_max_attempts"], 1)

    def test_prompt_check(self):
        self.factory.side_effect = CLIENT_FOR
        self.response()
        with patch("s3_source.sys.stdin") as terminal, patch("s3_source.boto3.Session") as session, patch(
                "s3_source.getpass.getpass", side_effect=["demo-id", "demo-secret", ""]) as prompt:
            terminal.isatty.return_value = True
            session.return_value.client.return_value = self.factory.return_value
            output = self.invoke(0, "--prompt-aws", "--date", DATE, "--check")
            session.assert_called_once_with(aws_access_key_id="demo-id",
                                            aws_secret_access_key="demo-secret",
                                            aws_session_token=None)
            self.assertEqual(prompt.call_count, 3)
            self.assertNotIn("demo-secret", output)
            self.assertNotIn("demo-id", output)
            self.assertFalse(self.report.parent.exists())

    def test_prompt_refuses_unsafe_input(self):
        self.factory.side_effect = CLIENT_FOR
        with patch("s3_source.sys.stdin") as terminal, patch("s3_source.boto3.Session") as session, patch(
                "s3_source.getpass.getpass") as prompt:
            terminal.isatty.return_value = False
            self.invoke(3, "--prompt-aws", "--date", DATE)
            self.invoke(2, "--prompt-aws", "--csv", "unused.csv", "--date", DATE)
            prompt.assert_not_called()
            terminal.isatty.return_value = True
            for failure in (KeyboardInterrupt, EOFError, s3_source.getpass.GetPassWarning):
                prompt.side_effect = failure
                self.invoke(3, "--prompt-aws", "--date", DATE)
            prompt.side_effect = ["demo-id", ""]
            self.invoke(3, "--prompt-aws", "--date", DATE)
            session.assert_not_called()

    def test_month_uses_one_client(self):
        for n in range(1, 32):
            day = f"2026-12-{n:02}"
            self.response(SAMPLE.replace(DATE.encode(), day.encode()), day)
        clock = Mock(return_value=datetime(2026, 12, 31, 16, tzinfo=timezone.utc))
        output = self.invoke(0, "--month", "2026-12", "--check", "--prompt-aws", clock=clock)
        self.assertIn("days=31  rows=62  RevenueMYR=12400.00", output)
        self.factory.assert_called_once_with(self.settings, True)
        clock.assert_called_once()
        self.assertFalse(self.report.parent.exists())

    def test_missing_s3_days(self):
        for n in range(1, 32):
            day = f"2026-12-{n:02}"
            if n in (3, 30):
                self.stub.add_client_error("get_object", "NoSuchKey", "private response", 404,
                                           expected_params=self.params(day))
            else:
                self.response(SAMPLE.replace(DATE.encode(), day.encode()), day)
        clock = Mock(return_value=datetime(2027, 1, 1, tzinfo=timezone.utc))
        result = self.invoke(3, "--month", "2026-12", clock=clock)
        self.assertIn("2026-12-03, 2026-12-30", result)
        self.assertFalse(self.report.parent.exists())
