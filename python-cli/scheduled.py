"""Single unattended job, also used by Task Scheduler under pythonw.exe."""
import argparse
import io
import json
import os
import sys
from contextlib import redirect_stderr, redirect_stdout
from datetime import datetime, timezone
from pathlib import Path

import cli

ROOT = Path(__file__).resolve().parent
CATEGORIES = {2: "CONFIG", 3: "SOURCE", 4: "INVALID_DATA", 5: "CONFLICT",
              6: "PUBLICATION", 7: "RUNNER"}


def run(job, config, *, check=False, demo=False, clock=None):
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
    now = clock() if clock else datetime.now(timezone.utc)
    data = {"job": job, "started": now.isoformat(timespec="seconds"), "demo": demo, "check": check}
    output = io.StringIO()
    try:
        with log.open("a", encoding="utf-8") as stream:
            try:
                with redirect_stdout(output), redirect_stderr(io.StringIO()):
                    code = cli.main(args, clock=lambda: now)
                result = output.getvalue().partition(" ")[0]
                if code == 0 and result not in ("UNCHANGED", "CHECKED", "SAVED"):
                    code = 7
            except Exception:
                code = 7
            status = CATEGORIES.get(code, "RUNNER") if code else result
            data.update(code=code, status=status, finished=datetime.now(timezone.utc).isoformat(timespec="seconds"))
            stream.write(json.dumps(data) + "\n")
    except OSError:
        return 7
    if sys.stdout:
        print(job, status)
    return code


if __name__ == "__main__":
    parser = argparse.ArgumentParser(allow_abbrev=False)
    parser.add_argument("job", choices=["daily", "hourly"])
    parser.add_argument("--config", type=Path, required=True)
    parser.add_argument("--check", action="store_true")
    parser.add_argument("--demo", action="store_true")
    options = parser.parse_args()
    os.environ["AWS_EC2_METADATA_DISABLED"] = "true"
    raise SystemExit(run(options.job, options.config.resolve(), check=options.check, demo=options.demo))
