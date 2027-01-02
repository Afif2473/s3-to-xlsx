"""Durable, per-configuration recovery for scheduled imports only."""
import hashlib
import json
import sqlite3
import time
from contextlib import closing
from datetime import datetime, timedelta, timezone
from zoneinfo import ZoneInfo

from validation import load_config

RETRYABLE = {"MISSING", "NETWORK", "LOCKED"}
MAX_PERIODS = 6
MAX_ATTEMPTS = 6


def settings(job, path):
    config = load_config(path)
    keys = ["bucket", "region", "timezone", "output_dir", "date_column",
            "text_columns", "decimal_columns"]
    if job == "hourly":
        keys += ["hourly_prefix", "receiving_prefix", "dipping_prefix", "time_column"]
    else:
        keys += ["prefix", "key_pattern", "sheet_pattern", "workbook_pattern"]
    identity = [job, path.name, *[config[key] for key in keys]]
    if config.get("_outlet_only"):
        identity.append("outlet-v1")
    scope = hashlib.sha256(json.dumps(identity).encode()).hexdigest()
    minutes = config.get("retry_minutes", 5)
    if type(minutes) is not int or not 0 <= minutes <= 15:
        raise ValueError("retry_minutes must be 0 to 15")
    return scope, ZoneInfo(config["timezone"]), minutes


def connect(job, path):
    db = sqlite3.connect(path.parent / f"{job}.sqlite3", timeout=2)
    db.execute("""CREATE TABLE IF NOT EXISTS periods (
        scope TEXT, period TEXT, state TEXT, attempts INTEGER DEFAULT 0,
        reason TEXT DEFAULT '', updated TEXT DEFAULT '',
        PRIMARY KEY (scope, period))""")
    return db


def plan(db, scope, job, local):
    hourly = job == "hourly"
    step = timedelta(hours=1) if hourly else timedelta(days=1)
    fmt = "%Y-%m-%dT%H" if hourly else "%Y-%m-%d"
    cutoff = local.replace(tzinfo=None, minute=0, second=0, microsecond=0) - step
    latest = cutoff.strftime(fmt)
    with db:
        db.execute("BEGIN IMMEDIATE")
        last = db.execute("SELECT max(period) FROM periods WHERE scope=?", (scope,)).fetchone()[0]
        start = datetime.strptime(last, fmt) + step if last else cutoff
        while start.strftime(fmt) <= latest:
            db.execute("INSERT INTO periods(scope,period,state) VALUES(?,?,'PENDING')",
                       (scope, start.strftime(fmt)))
            start += step
        return [row[0] for row in db.execute("""
            SELECT period FROM periods WHERE scope=? AND period<=?
            AND state IN ('PENDING','RETRY')
            ORDER BY (period=?) DESC, period LIMIT ?""", (scope, latest, latest, MAX_PERIODS))]


def history(job, path):
    scope, _, _ = settings(job, path)
    if not (path.parent / f"{job}.sqlite3").exists():
        print("No tracked runs yet.")
        return
    with closing(connect(job, path)) as db:
        rows = db.execute("""SELECT period,state,attempts,reason,updated FROM periods
            WHERE scope=? ORDER BY (state='DONE'),period DESC""", (scope,))
        print("Period | State | Attempts | Last result | UTC")
        for row in rows:
            print(*row, sep=" | ")


def recover(job, path, now, execute, *, retry=None, sleep=time.sleep):
    scope, zone, minutes = settings(job, path)
    with closing(connect(job, path)) as db:
        if retry is None:
            pending = plan(db, scope, job, now.astimezone(zone))
        else:
            with db:
                changed = db.execute("""UPDATE periods SET state='PENDING',attempts=0
                    WHERE scope=? AND period=? AND state IN ('REVIEW','RETRY')""", (scope, retry))
                if not changed.rowcount:
                    raise ValueError("Period is not awaiting retry or review")
            pending = [retry]
        failures = {}
        for cycle in range(3 if minutes else 1):
            delayed = []
            for period in pending:
                # Hold the job's SQLite writer lock for one attempt. A killed
                # process rolls back to pending. Workbook reruns are idempotent.
                with db:
                    db.execute("BEGIN IMMEDIATE")
                    row = db.execute("""SELECT attempts FROM periods WHERE scope=? AND period=?
                        AND state IN ('PENDING','RETRY')""", (scope, period)).fetchone()
                    if row is None:
                        continue
                    if settings(job, path)[0] != scope:
                        raise ValueError("Settings changed during recovery")
                    attempt = row[0] + 1
                    code, reason = execute(period, attempt)
                    if not code:
                        state = "DONE"
                        failures.pop(period, None)
                    else:
                        failures[period] = code
                        state = "REVIEW"
                        if reason in RETRYABLE and attempt < MAX_ATTEMPTS:
                            state = "RETRY"
                            delayed.append(period)
                    stamp = datetime.now(timezone.utc).isoformat(timespec="seconds")
                    db.execute("""UPDATE periods SET state=?,attempts=?,reason=?,updated=?
                        WHERE scope=? AND period=?""", (state, attempt, reason, stamp, scope, period))
                if reason == "ACCESS":
                    return code
            if not delayed or cycle == 2 or not minutes:
                break
            pending = delayed
            sleep(minutes * 60)
        return max(failures.values(), default=0)
