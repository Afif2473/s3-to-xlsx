"""Watch three synthetic sales dates arrive in a disposable monthly workbook."""
import argparse
import json
import os
from pathlib import Path
import subprocess
import sys
import time
from uuid import uuid4

ROOT = Path(__file__).resolve().parent


def setup(folder):
    folder.mkdir(parents=True, exist_ok=False)
    settings = json.loads((ROOT / "config.example.json").read_text())
    settings["live_daily"] = True
    (folder / "config.json").write_text(json.dumps(settings, indent=2))
    for n in (1, 2, 3):
        date = f"2027-01-{n:02}"
        (folder / f"{n}.csv").write_text(
            "SaleDate,StationID,RevenueMYR,Note\n"
            f"{date},00008,{n}50.00,=1+1\n"
            f"{date},12345678901234567890,250.00,Sample\n")
    return folder / "reports/January 2027.xlsx"


def import_day(folder, n, *flags):
    return subprocess.run([sys.executable, str(ROOT / "s3_to_excel.py"),
                           "--config", str(folder / "config.json"),
                           "--csv", str(folder / f"{n}.csv"),
                           "--date", f"2027-01-{n:02}", *flags],
                          text=True, capture_output=True)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--interval", type=int, default=15, help="Seconds between imports")
    args = parser.parse_args()
    if os.name != "nt" or args.interval < 1:
        parser.error("Requires Windows desktop Excel and a positive interval")
    from live_excel import find_open
    folder = ROOT / "live-demo" / uuid4().hex[:10]
    target = setup(folder)
    first = import_day(folder, 1)
    if first.returncode:
        sys.exit(first.stderr)
    print(first.stdout.strip(), flush=True)
    os.startfile(target)
    input("Once tab 01 is visible, press Enter here and switch back to Excel. ")
    for day in (2, 3, 3):
        time.sleep(args.interval)
        try:
            book = find_open(target)
            if Path(book.FullName) != target:
                raise ValueError
        except Exception:
            sys.exit("The demo workbook must remain open in this Windows session.")
        result = import_day(folder, day)
        print((result.stdout or result.stderr).strip(), flush=True)
        if result.returncode:
            return result.returncode
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
