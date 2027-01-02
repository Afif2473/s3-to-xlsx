"""Bundle an explicit list of distributable files only."""
import argparse
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED

from bootstrap import verified_wheels

ROOT = Path(__file__).resolve().parent
FILES = """
AUTOMATION.md DEPLOYMENT.md HOURLY.md MANUAL_TESTS.md README.md SETUP.md
config.example.json schedule.example.json requirements.txt wheelhouse.sha256 samples/day.csv
automation.py batch.py bootstrap.py cli.py demo_hourly.py hourly.py live_demo.py live_excel.py
package_pilot.py publish.py recovery.py s3_source.py s3_to_excel.py scheduled.py validation.py
vendor_simulator.py windows_auth.py workbook.py
tests/test_automation.py tests/test_daily.py tests/test_demo.py tests/test_hourly.py
tests/test_live.py tests/test_month.py tests/test_package.py tests/test_recovery.py
tests/test_s3.py tests/test_vendor.py tests/test_outlet.py
""".split()


def build(target, offline=False):
    sources = {"python-cli/" + name: ROOT / name for name in FILES}
    sources["aws-demo/generate_sales.py"] = ROOT.parent / "aws-demo/generate_sales.py"
    if offline:
        for wheel in verified_wheels(ROOT / "build/pilot-wheels"):
            sources["python-cli/wheels/" + wheel.name] = wheel
    target.parent.mkdir(parents=True, exist_ok=True)
    tmp = target.with_suffix(".partial")
    try:
        with ZipFile(tmp, "w", ZIP_DEFLATED) as archive:
            for name, path in sorted(sources.items()):
                archive.writestr("S3Excel-Pilot/" + name, path.read_bytes())
        tmp.replace(target)
    finally:
        tmp.unlink(missing_ok=True)
    return target


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--offline", action="store_true")
    offline = parser.parse_args().offline
    suffix = "win-x64-py313" if offline else "source"
    print(build(ROOT / "dist" / f"S3Excel-{suffix}.zip", offline))
