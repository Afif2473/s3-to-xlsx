import ctypes
import json
from datetime import datetime, timezone
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import Mock, patch
from xml.etree import ElementTree as ET

import automation
import scheduled
import s3_source
import windows_auth


class AutomationTests(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.enterContext(patch.object(automation, "SETTINGS", self.root))
        automation.initialize()

    def test_configuration_and_trigger(self):
        self.assertEqual(automation.schedule(), ("03:30", 15))
        path = self.root / "schedule.json"
        path.write_text('{"hourly_minute": 7, "daily_time":"05:12"}')
        automation.initialize()
        for job, start in (("daily", "05:12"), ("hourly", "00:07")):
            config = self.root / (job + ".json")
            xml = automation.definition(job, "test-user", config, *automation.schedule())
            root = ET.fromstring(xml)
            ns = {"": automation.NS}
            trigger = root.find("Triggers/CalendarTrigger", ns)
            self.assertTrue(trigger.findtext("StartBoundary", namespaces=ns).endswith(start + ":00"))
            self.assertEqual(trigger.findtext("Repetition/Interval", namespaces=ns),
                             "PT1H" if job == "hourly" else None)
            self.assertEqual(root.findtext("Settings/Enabled", namespaces=ns), "false")
            self.assertEqual(root.findtext("Settings/MultipleInstancesPolicy", namespaces=ns), "IgnoreNew")
            args = root.findtext("Actions/Exec/Arguments", namespaces=ns)
            self.assertIn(str(config), args)
            for flag in ("--prompt-aws", "--date", "--replace", "--demo"):
                self.assertNotIn(flag, args)
        path.write_text('{"hourly_minute":60,"daily_time":"05:12"}')
        with self.assertRaises(ValueError):
            automation.schedule()

    def test_foreign_task_refused(self):
        config = self.root / "daily.json"
        xml = automation.definition("daily", "test-user", config, "03:30", 15)
        with patch("automation.windows", return_value=Mock(returncode=0, stdout=xml)):
            self.assertFalse(automation.query("task", "daily", config))
            with self.assertRaises(RuntimeError):
                automation.query("task", "hourly", config)

    def test_runner_clock_and_redaction(self):
        now = datetime(2026, 12, 31, 16, 15, tzinfo=timezone.utc)
        clock = Mock(return_value=now)
        def fail(args, clock):
            self.assertEqual(clock(), now)
            self.assertIn("--hourly", args)
            self.assertNotIn("--prompt-aws", args)
            print("private response")
            return 3
        with patch("scheduled.cli.main", side_effect=fail):
            result = scheduled.run("hourly", self.root / "hourly.json", clock=clock)
        clock.assert_called_once()
        self.assertEqual(result, 3)
        text = (self.root / "hourly.jsonl").read_text()
        self.assertNotIn("private response", text)
        self.assertEqual(json.loads(text)["status"], "SOURCE")
        self.assertEqual(json.loads(text)["started"], "2027-01-01T00:15:00+08:00")

    def test_log_times_follow_each_job_configuration(self):
        now = datetime.fromisoformat("2027-01-01T12:20:09+00:00")
        for job, zone, expected in (
            ("hourly", "Asia/Kuala_Lumpur", "2027-01-01T20:20:09+08:00"),
            ("daily", "Asia/Kolkata", "2027-01-01T17:50:09+05:30"),
        ):
            config = self.root / (job + ".json")
            settings = json.loads(config.read_text())
            settings["timezone"] = zone
            config.write_text(json.dumps(settings), encoding="utf-8-sig")
            with patch("scheduled.cli.main", return_value=3):
                scheduled.run(job, config, check=True, clock=lambda: now)
            event = json.loads((self.root / (job + ".jsonl")).read_text())
            self.assertEqual(event["started"], expected)
            self.assertTrue(event["finished"].endswith(expected[-6:]))

    def test_invalid_config_still_logs_error_in_utc(self):
        config = self.root / "daily.json"
        config.write_text("{")
        self.assertEqual(scheduled.run("daily", config, check=True), 2)
        event = json.loads((self.root / "daily.jsonl").read_text())
        self.assertEqual(event["status"], "CONFIG")
        for field in ("started", "finished"):
            self.assertTrue(event[field].endswith("+00:00"))

    def test_windows_session_no_fallback(self):
        config = json.loads((self.root / "daily.json").read_text())
        with patch("sys.platform", "win32"), patch("s3_source.boto3.Session") as session, patch(
                "windows_auth.read_automation_keys") as keys:
            keys.side_effect = OSError
            with self.assertRaises(s3_source.SourceError):
                s3_source.client_for(config)
            session.assert_not_called()
            keys.side_effect = None
            keys.return_value = ("test-user", "test-value")
            s3_source.client_for(config)
            session.assert_called_once_with(aws_access_key_id="test-user", aws_secret_access_key="test-value")

    def test_generic_entry_decoding(self):
        api = Mock()
        data = ctypes.create_string_buffer("test-value".encode("utf-16-le") + b"\0\0", 22)
        entry = windows_auth.Credential()
        entry.UserName = "test-user"
        entry.CredentialBlobSize = ctypes.sizeof(data)
        entry.CredentialBlob = ctypes.addressof(data)
        def read(target, kind, flags, pointer):
            self.assertEqual(target, "S3ExcelPython/Automation")
            self.assertEqual(kind, 1)
            ctypes.cast(pointer, ctypes.POINTER(ctypes.POINTER(windows_auth.Credential)))[0] = ctypes.pointer(entry)
            return True
        api.CredReadW.side_effect = read
        with patch("ctypes.WinDLL", create=True, return_value=api):
            self.assertEqual(windows_auth.read_automation_keys(), ("test-user", "test-value"))
        api.CredFree.assert_called_once()
