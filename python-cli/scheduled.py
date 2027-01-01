"""Run scheduled recovery or an isolated one-time import under pythonw.exe."""
import argparse
import io
import json
import os
import sqlite3
import sys
from contextlib import redirect_stderr, redirect_stdout
from datetime import datetime, timezone
from pathlib import Path
from zoneinfo import ZoneInfo

import cli
import recovery

ROOT = Path(__file__).resolve().parent
CATEGORIES = {2: "CONFIG", 3: "SOURCE", 4: "INVALID_DATA", 5: "CONFLICT",
              6: "PUBLICATION", 7: "RUNNER"}


def log_timezone(config):
    try:
        return ZoneInfo(json.loads(config.read_text(encoding="utf-8-sig"))["timezone"])
    except (OSError, KeyError, TypeError, ValueError):
        # Keep configuration failures loggable without changing source selection.
        return timezone.utc


def attempt(job, config, now, *, check=False, demo=False, period=None, number=None):
    # Never forward driver diagnostics or workbook contents to persistent logs.
    args = ["--config", str(config)]
    if job == "hourly":
        args.append("--hourly")
    if check:
        args.append("--check")
    if demo:
        args.extend(["--date", "2026-12-20"])
        if job == "hourly":
            args.extend(["--through-hour", "1", "--csv-dir", str(config.parent / "input")])
        else:
            args.extend(["--csv", str(ROOT / "samples" / "day.csv")])
    log = config.parent / f"{job}.jsonl"
    zone = log_timezone(config)
    data = {"job": job, "started": now.astimezone(zone).isoformat(timespec="seconds"),
            "demo": demo, "check": check}
    options = {}
    if period:
        day, _, hour = period.partition("T")
        args.extend(["--date", day])
        if hour:
            args.extend(["--through-hour", hour])
        data.update(period=period, attempt=number)
        options["diagnostics"] = data
    output = io.StringIO()
    try:
        with log.open("a", encoding="utf-8") as stream:
            try:
                with redirect_stdout(output), redirect_stderr(io.StringIO()):
                    code = cli.main(args, clock=lambda: now, **options)
                result = output.getvalue().partition(" ")[0]
                if code == 0 and result not in ("UNCHANGED", "CHECKED", "SAVED"):
                    code = 7
            except Exception:
                code = 7
            status = CATEGORIES.get(code, "RUNNER") if code else result
            data.update(code=code, status=status, finished=datetime.now(zone).isoformat(timespec="seconds"))
            stream.write(json.dumps(data) + "\n")
    except OSError:
        return 7, "RUNNER"
    if sys.stdout:
        print(job, period or "", data.get("reason", status), *data.get("missing", []))
    return code, data.get("reason", status)


def run(job, config, *, check=False, demo=False, clock=None, recover=False, retry=None):
    now = clock() if clock else datetime.now(timezone.utc)
    if check or demo or not (recover or retry):
        return attempt(job, config, now, check=check, demo=demo)[0]

    def execute(period, number):
        started = now if clock else datetime.now(timezone.utc)
        return attempt(job, config, started, period=period, number=number)
    return recovery.recover(job, config, now, execute, retry=retry)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(allow_abbrev=False)
    parser.add_argument("job", choices=["daily", "hourly"])
    parser.add_argument("--config", type=Path, required=True)
    parser.add_argument("--check", action="store_true")
    parser.add_argument("--demo", action="store_true")
    parser.add_argument("--history", action="store_true", help="Show this job's recovery queue")
    parser.add_argument("--retry", help="Recheck a failed YYYY-MM-DD or YYYY-MM-DDTHH period")
    options = parser.parse_args()
    if options.retry == "" or sum([options.check, options.demo, options.history, options.retry is not None]) > 1:
        parser.error("Choose one job mode")
    os.environ["AWS_EC2_METADATA_DISABLED"] = "true"
    config = options.config.resolve()
    recurring = config == (ROOT / "automation" / (options.job + ".json")).resolve()
    try:
        if options.history:
            recovery.history(options.job, config)
        else:
            raise SystemExit(run(options.job, config, check=options.check, demo=options.demo,
                                 recover=recurring, retry=options.retry))
    except (sqlite3.Error, KeyError, TypeError, ValueError, OSError):
        if sys.stderr:
            print("Check the configuration, retry period and local history access.", file=sys.stderr)
        raise SystemExit(7)
