"""Manage only this checkout's per-user Windows tasks."""
import argparse
import csv
import hashlib
import json
import os
from datetime import datetime
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
import time
from uuid import uuid4
from xml.etree import ElementTree as ET

from scheduled import ROOT

NS = "http://schemas.microsoft.com/windows/2004/02/mit/task"
OWNER = "Python.S3Excel.v1"
PYTHON = ROOT / ".venv/Scripts/pythonw.exe"
SETTINGS = ROOT / "automation"


def initialize(outlet=False):
    SETTINGS.mkdir(exist_ok=True)
    for job in ("schedule", "daily", "hourly"):
        path = SETTINGS / f"{job}.json"
        if path.exists():
            continue
        template = "schedule" if job == "schedule" else "config"
        config = json.loads((ROOT / f"{template}.example.json").read_text(encoding="utf-8-sig"))
        if job != "schedule":
            if outlet:
                fields = ["region", "bucket", "timezone", "output_dir"]
                fields += (["prefix", "live_daily"] if job == "daily" else
                           ["hourly_prefix", "dipping_prefix", "receiving_prefix"])
                config = {k: config[k] for k in fields}
            config["credential_provider"] = "windows"
            config["retry_minutes"] = 5
        with path.open("x", encoding="utf-8") as stream:
            json.dump(config, stream, indent=2)
        print("Created", path)


def schedule():
    values = json.loads((SETTINGS / "schedule.json").read_text(encoding="utf-8-sig"))
    daily = values.get("daily_time") if isinstance(values, dict) else None
    minute = values.get("hourly_minute") if isinstance(values, dict) else None
    if (type(minute) is not int or not 0 <= minute < 60 or not isinstance(daily, str)
            or datetime.strptime(daily, "%H:%M").strftime("%H:%M") != daily):
        raise ValueError("Use daily_time HH:MM and hourly_minute from 0 to 59")
    return daily, minute


def windows(tool, *args):
    exe = Path(os.environ["SystemRoot"]) / "System32" / tool
    return subprocess.run([str(exe), *args], capture_output=True,
                          stdin=subprocess.DEVNULL, timeout=30)


def task_id(job, sid):
    identity = f"{sid}:{str(ROOT).lower()}".encode()
    return "S3 Excel Python " + job + " " + hashlib.sha256(identity).hexdigest()[:12]


def arguments(job, config, demo):
    return subprocess.list2cmdline([str(ROOT / "scheduled.py"), job, "--config", str(config)]
                                   + (["--demo"] if demo else []))


def definition(job, sid, config, daily, minute, demo=False, *, once=None):
    task = ET.Element("Task", version="1.2", xmlns=NS)
    add = ET.SubElement
    add(add(task, "RegistrationInfo"), "Source").text = OWNER
    triggers = add(task, "Triggers")
    if once is not None:
        trigger = add(triggers, "TimeTrigger")
        add(trigger, "StartBoundary").text = once.isoformat(timespec="seconds")
    elif not demo:
        trigger = add(triggers, "CalendarTrigger")
        if job == "hourly":
            repetition = add(trigger, "Repetition")
            add(repetition, "Interval").text = "PT1H"
            add(repetition, "Duration").text = "P1D"
        start = f"00:{minute:02}" if job == "hourly" else daily
        add(trigger, "StartBoundary").text = f"{datetime.now():%Y-%m-%d}T{start}:00"
        add(add(trigger, "ScheduleByDay"), "DaysInterval").text = "1"
    principal = add(add(task, "Principals"), "Principal", id="Author")
    add(principal, "UserId").text = sid
    add(principal, "LogonType").text = "InteractiveToken"
    add(principal, "RunLevel").text = "LeastPrivilege"
    settings = add(task, "Settings")
    for key, value in [("MultipleInstancesPolicy", "IgnoreNew"),
                       ("DisallowStartIfOnBatteries", "false"), ("StopIfGoingOnBatteries", "false"),
                       ("StartWhenAvailable", "true"), ("Enabled", "true" if demo or once else "false"),
                       ("ExecutionTimeLimit", "PT2H")]:
        add(settings, key).text = value
    action = add(add(task, "Actions", Context="Author"), "Exec")
    add(action, "Command").text = str(PYTHON)
    add(action, "Arguments").text = arguments(job, config, demo)
    add(action, "WorkingDirectory").text = str(ROOT)
    return ET.tostring(task, encoding="utf-16", xml_declaration=True)


def query(name, job, config, demo=False):
    result = windows("schtasks.exe", "/Query", "/TN", name, "/XML")
    if result.returncode:
        return None
    raw = result.stdout
    text = raw.decode("utf-16") if b"\x00" in raw else raw.decode("mbcs")
    task = ET.fromstring(text.strip())
    actions = task.find(f"{{{NS}}}Actions")
    def field(path):
        return task.findtext(path, namespaces={"": NS})
    if (field("RegistrationInfo/Source") != OWNER or actions is None or len(actions) != 1
            or field("Actions/Exec/Command") != str(PYTHON)
            or field("Actions/Exec/Arguments") != arguments(job, config, demo)
            or field("Actions/Exec/WorkingDirectory") != str(ROOT)):
        raise RuntimeError("Task ownership mismatch. Left unchanged.")
    return field("Settings/Enabled") != "false"


def change(*params):
    result = windows("schtasks.exe", *params)
    if result.returncode:
        raise RuntimeError(result.stderr.decode("mbcs", errors="replace").strip() or "Scheduler error")


def create(name, xml):
    with TemporaryDirectory() as temp:
        path = Path(temp) / "job.xml"
        path.write_bytes(xml)
        # No /F. Never overwrite an existing task.
        change("/Create", "/TN", name, "/XML", str(path))


def smoke(job, sid):
    name = task_id(job, sid) + " test " + uuid4().hex
    with TemporaryDirectory() as temp:
        folder = Path(temp)
        config = folder / "config.json"
        config.write_bytes((ROOT / "config.example.json").read_bytes())
        if job == "hourly":
            source = folder / "input"
            source.mkdir()
            import hourly
            for h in (0, 1):
                path = source / hourly.filename("2026-12-20", h)
                path.write_text(f"SaleDate,SaleTime,StationID,RevenueMYR\n2026-12-20,{h:02}:15:00,00008,1.00\n")
            for kind in ("fueldipping", "fuelreceiving"):
                path = source / hourly.filename("2026-12-20", 1, kind)
                path.write_text("StationID,Litres\n00008,500\n")
        create(name, definition(job, sid, config, "03:30", 15, demo=True))
        try:
            change("/Run", "/TN", name)
            log = folder / f"{job}.jsonl"
            for _ in range(120):
                time.sleep(0.5)
                if log.exists() and log.stat().st_size:
                    event = json.loads(log.read_text())
                    if event["status"] != "SAVED" or len(list(folder.rglob("*.xlsx"))) != 1:
                        raise RuntimeError("Offline test failed: " + event["status"])
                    print(job, "offline scheduled import passed")
                    return
            raise RuntimeError("Offline test timed out")
        finally:
            if query(name, job, config, True) is not None:
                change("/Delete", "/TN", name, "/F")


def current_sid():
    result = windows("whoami.exe", "/user", "/fo", "csv", "/nh")
    if result.returncode:
        raise RuntimeError("Windows account unavailable")
    return next(csv.reader([result.stdout.decode("mbcs").strip()]))[-1]


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("action", choices=["init", "test", "install", "status", "apply", "enable", "disable", "remove"])
    parser.add_argument("--job", choices=["hourly", "daily", "both"], default="both")
    parser.add_argument("--outlet", action="store_true", help="Initialize compact outlet sales settings")
    args = parser.parse_args()
    if args.outlet and args.action != "init":
        parser.error("--outlet is only available for init")
    if os.name != "nt":
        parser.error("Windows Task Scheduler required")
    if args.action == "init":
        initialize(args.outlet)
        return
    sid = current_sid()
    for job in (["hourly", "daily"] if args.job == "both" else [args.job]):
        name = task_id(job, sid)
        config = ROOT / "automation" / (job + ".json")
        if args.action == "test":
            smoke(job, sid)
            continue
        active = query(name, job, config)
        if args.action == "install":
            if active is not None:
                raise RuntimeError("Already installed. Remove this task before changing times.")
            if not PYTHON.is_file() or not config.is_file():
                raise RuntimeError("Missing virtual environment or " + str(config))
            create(name, definition(job, sid, config, *schedule()))
        elif args.action != "status":
            if active is None:
                raise RuntimeError("Task not found or inaccessible")
            if args.action == "remove":
                change("/Delete", "/TN", name, "/F")
            elif args.action == "apply":
                daily, minute = schedule()
                start = daily if job == "daily" else f"00:{minute:02}"
                change("/Change", "/TN", name, "/ST", start)
            else:
                change("/Change", "/TN", name, "/" + args.action.upper())
        active = query(name, job, config)
        print(name, "not found or inaccessible" if active is None else "enabled" if active else "disabled")


if __name__ == "__main__":
    try:
        main()
    except (RuntimeError, ValueError, OSError, ET.ParseError, subprocess.TimeoutExpired) as exc:
        print(exc, file=sys.stderr)
        raise SystemExit(1)
