"""Build synthetic S3 objects locally and run isolated time-triggered import trials."""
import argparse
import json
import os
import sys
import time
from datetime import datetime, timedelta, timezone
from pathlib import Path
from uuid import uuid4
from zoneinfo import ZoneInfo

import automation
import cli
import hourly
import s3_source

ROOT = automation.ROOT
JOBS = ("daily", "hourly")
HEADER = "SaleDate,SaleTime,StationID,RevenueMYR\n"


def generate(upload, settings, day):
    daily = [HEADER]
    for hour in range(24):
        sales = (f"{day},{hour:02}:05:00,00008,150.00\n"
                 f"{day},{hour:02}:45:00,00009,250.00\n")
        daily.append(sales)
        for feed, prefix in hourly.FEEDS.items():
            folder = upload / settings[prefix] / f"year={day.year}/month={day.month}/day={day.day}"
            folder.mkdir(parents=True, exist_ok=True)
            name = hourly.filename(day, hour, feed)
            if feed == "dailysales":
                content = HEADER + sales
            else:
                litres = 500 if feed == "fuelreceiving" else 2500
                content = f"StationID,ObservedAt,Litres\n00008,{day} {hour:02}:30:00,{litres}\n"
            (folder / name).write_text(content, encoding="utf-8")
    folder = upload / settings["prefix"] / f"year={day.year}/month={day.month:02}"
    folder.mkdir(parents=True, exist_ok=True)
    (folder / f"dailysales_{day}_{day}.csv").write_text("".join(daily), encoding="utf-8")


def prepare(folder, now):
    config = json.loads((ROOT / "config.example.json").read_text(encoding="utf-8-sig"))
    source = json.loads((automation.SETTINGS / "daily.json").read_text(encoding="utf-8-sig"))
    config["aws_profile"] = source.get("aws_profile")
    for field in ("bucket", "region", "timezone", "credential_provider"):
        config[field] = source[field]
    today = now.astimezone(ZoneInfo(config["timezone"])).date()
    prefix = f"vendor-trial-{uuid4().hex[:10]}"
    for field in ("prefix", *hourly.FEEDS.values()):
        config[field] = prefix + "/" + config[field]
    s3_source.request(config, today)
    folder.mkdir(parents=True, exist_ok=False)
    for day in (today - timedelta(days=1), today):
        generate(folder / "upload", config, day)
    (folder / "config.json").write_text(json.dumps(config, indent=2), encoding="utf-8")
    print("Upload this folder to the test bucket root:", folder / "upload" / prefix)
    print("Reporting date for the trial:", today)


def preflight(folder):
    config = folder / "config.json"
    settings = json.loads(config.read_text(encoding="utf-8-sig"))
    if not all(settings[name].startswith("vendor-trial-") for name in ("prefix", *hourly.FEEDS.values())):
        raise ValueError("Use a generated trial configuration")
    for job in JOBS:
        args = ["--config", str(config), "--check"]
        if job == "hourly":
            args.append("--hourly")
        result = cli.main(args)
        if result:
            return result
    return 0


def timed_jobs(folder, *, demo=False):
    config = folder / "config.json"
    sid = automation.current_sid()
    start = datetime.now().replace(microsecond=0) + timedelta(minutes=1)
    tasks = {}
    pending = {}
    print("Windows trigger:", start, "local time. Keep this terminal open.", flush=True)
    try:
        for job in JOBS:
            name = automation.task_id(job, sid) + " trial " + uuid4().hex
            log = folder / f"{job}.jsonl"
            pending[job] = log.stat().st_size if log.exists() else 0
            xml = automation.definition(job, sid, config, "03:30", 15, demo, once=start)
            automation.create(name, xml)
            tasks[job] = name
        deadline = time.monotonic() + 360
        exit_code = 0
        while pending:
            if time.monotonic() >= deadline:
                raise RuntimeError("Timed out. Inspect trial logs before retrying.")
            time.sleep(1)
            for job, offset in list(pending.items()):
                log = folder / f"{job}.jsonl"
                if not log.exists():
                    continue
                with log.open("rb") as stream:
                    stream.seek(offset)
                    line = stream.readline()
                if not line.endswith(b"\n"):
                    continue
                event = json.loads(line)
                if event["demo"] != demo or event["check"] or event["job"] != job:
                    raise RuntimeError("Unexpected trial log entry")
                print(job, event["status"], flush=True)
                exit_code = max(exit_code, event["code"])
                del pending[job]
        return exit_code
    finally:
        for job, name in tasks.items():
            if automation.query(name, job, config, demo) is not None:
                automation.change("/Delete", "/TN", name, "/F")


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("action", choices=["prepare", "check", "run"])
    parser.add_argument("--folder", type=Path, default=ROOT / "vendor-trial")
    options = parser.parse_args()
    folder = options.folder.resolve()
    if options.action == "prepare":
        prepare(folder, datetime.now(timezone.utc))
        return 0
    os.environ["AWS_EC2_METADATA_DISABLED"] = "true"
    code = preflight(folder)
    if code or options.action == "check":
        return code
    return timed_jobs(folder)


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except FileExistsError:
        sys.exit("Trial folder already exists. Choose a fresh --folder for a new trial.")
    except (OSError, ValueError, KeyError, RuntimeError) as exc:
        sys.exit(f"Trial failed ({type(exc).__name__}). Check settings, folder and scheduler access.")
