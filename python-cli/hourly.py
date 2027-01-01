"""Resolve an inclusive range of completed hours on one reporting date."""
import csv
import io
import re
from pathlib import Path
from tempfile import TemporaryDirectory
from datetime import datetime, timedelta, timezone
from zoneinfo import ZoneInfo

import s3_source
import workbook
from validation import MAX_BYTES, require
from publish import report_lock, snapshot


def window(args, config, clock):
    zone = ZoneInfo(config["timezone"])
    now = (clock() if clock else datetime.now(timezone.utc)).astimezone(zone)
    latest = now.replace(minute=0, second=0, microsecond=0) - timedelta(hours=1)
    if args.date is None:
        if args.through_hour is not None:
            raise ValueError
        end = latest
    else:
        day = s3_source.sales_day(args.date, config, clock)
        hour = 23 if args.through_hour is None else args.through_hour
        end = latest.replace(year=day.year, month=day.month, day=day.day, hour=hour)
        if end > latest:
            raise ValueError
    # Hour-only filenames cannot distinguish repeated hours on DST transitions.
    start = end.replace(hour=0)
    if start.utcoffset() != (start + timedelta(days=1)).utcoffset():
        raise ValueError
    column = config["time_column"]
    if not isinstance(column, str) or not column.strip() or column in config["decimal_columns"]:
        raise ValueError
    return end.date(), end.hour


FEEDS = {"dailysales": "hourly_prefix", "fueldipping": "dipping_prefix",
         "fuelreceiving": "receiving_prefix"}


def filename(day, hour, feed="dailysales"):
    return f"{feed}_{day}_{hour:02}00_{day}_{hour:02}59.csv"


def requests(config, day, cutoff):
    objects = {}
    for feed, setting in FEEDS.items():
        hours = range(cutoff + 1) if feed == "dailysales" else [cutoff]
        for hour in hours:
            name = filename(day, hour, feed)
            pattern = (f"year={day.year}/month={day.month}/day={day.day}/"
                       + name.replace(str(day), "{date}"))
            source = dict(config, prefix=config[setting], key_pattern=pattern)
            objects[name] = s3_source.request(source, day)
    return objects


def read_source(client, requests, folder, name):
    if client is not None:
        return s3_source.download(client, *requests[name])
    with (folder / name).open("rb") as stream:
        return stream.read(MAX_BYTES + 1)


def read_fuel(client, requests, folder, day, cutoff, files, missing):
    for feed in ("fueldipping", "fuelreceiving"):
        name = filename(day, cutoff, feed)
        try:
            raw = read_source(client, requests, folder, name)
            require(len(raw) <= MAX_BYTES, "File too large")
            reader = csv.reader(io.StringIO(raw.decode("utf-8-sig"), newline=""), strict=True)
            header = next(reader, [])
            names = {field.strip().casefold() for field in header}
            require(header and "" not in names and len(names) == len(header), "Invalid headers")
            count = 0
            for row in reader:
                require(len(row) == len(header) and any(field.strip() for field in row),
                        "Invalid record")
                count += 1
            require(count, "Empty export")
            files[name] = raw
        except (FileNotFoundError, s3_source.MissingObject):
            missing.append(f"{feed} {cutoff:02}:00")
        except (UnicodeError, csv.Error):
            raise ValueError(f"{feed} invalid UTF-8 or CSV syntax") from None
        except ValueError as exc:
            raise ValueError(f"{feed} {exc}") from None


def publish_snapshot(target, batch, files, config, check):
    # A directory rename makes the originals and verified workbook visible together.
    folder = target.parent
    with report_lock(folder, check):
        if folder.is_symlink():
            raise workbook.Conflict("Invalid hourly destination")
        if folder.exists():
            if not folder.is_dir() or not target.is_file():
                raise workbook.Conflict("Incomplete hourly snapshot")
            for name, raw in files.items():
                path = folder / name
                if (path.is_symlink() or not path.is_file() or path.stat().st_size != len(raw)
                        or path.read_bytes() != raw):
                    raise workbook.Conflict("Changed or missing hourly CSV")
            before = snapshot(target)
            if before is None or workbook.prepare(before, batch, config, False) is not None:
                raise workbook.Conflict("Hourly workbook changed")
            return "UNCHANGED"
        prepared = workbook.prepare(None, batch, config, False)
        if check:
            return "CHECKED"
        with TemporaryDirectory(dir=folder.parent) as temp:
            staged = Path(temp) / "snapshot"
            staged.mkdir()
            for name, raw in files.items():
                path = staged / name
                path.write_bytes(raw)
                if path.read_bytes() != raw:
                    raise ValueError("CSV verification failed")
            report = staged / target.name
            prepared[0].save(report)
            workbook.verify(report, prepared, batch)
            staged.rename(folder)
        return "SAVED"


def validate(rows, column, hour):
    require(column in rows[0], "Missing sales time column")
    index = rows[0].index(column)
    pattern = re.compile(f"{hour:02}:[0-5][0-9]:[0-5][0-9]")
    for number, row in enumerate(rows[1:], 2):
        require(pattern.fullmatch(row[index] or ""), f"Wrong sales time at record {number}")
