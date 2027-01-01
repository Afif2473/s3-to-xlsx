import hashlib
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch
from zipfile import ZipFile

import bootstrap
import package_pilot


class PackageTests(unittest.TestCase):
    def test_source_excludes_local_data(self):
        with TemporaryDirectory() as temp:
            with ZipFile(package_pilot.build(Path(temp) / "source.zip")) as archive:
                self.assertIsNone(archive.testzip())
                names = archive.namelist()
                self.assertIn("S3Excel-Pilot/aws-demo/generate_sales.py", names)
                self.assertIn("S3Excel-Pilot/python-cli/bootstrap.py", names)
                for name in names:
                    self.assertNotIn("automation", Path(name).parts)
                    self.assertNotIn("vendor-trial", Path(name).parts)
                    if name.endswith(".json"):
                        self.assertTrue(name.endswith(".example.json"))
                    if name.endswith(".csv"):
                        self.assertTrue(name.endswith("/samples/day.csv"))
                    self.assertFalse(name.endswith((".sqlite3", ".xlsx", ".jsonl", ".whl")))

    def test_wheel_integrity_and_extras(self):
        with TemporaryDirectory() as temp, patch.object(bootstrap, "ROOT", Path(temp)):
            folder = Path(temp)
            wheel = folder / "expected.whl"
            wheel.write_bytes(b"example")
            (folder / "extra.whl").touch()
            digest = hashlib.sha256(wheel.read_bytes()).hexdigest()
            (folder / "wheelhouse.sha256").write_text(f"{digest}  expected.whl")
            self.assertEqual(bootstrap.verified_wheels(folder), [wheel])
            wheel.write_bytes(b"changed")
            with self.assertRaises(ValueError):
                bootstrap.verified_wheels(folder)
