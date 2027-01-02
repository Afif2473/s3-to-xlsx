import calendar
import csv
from contextlib import nullcontext
from dataclasses import dataclass
from datetime import date

import hourly
import s3_source
from validation import OUTLET_COLUMNS, check_daily_name, parse_daily, read_daily, require


@dataclass
class DailyInput:
    day: date
    tab: str
    rows: list
    amounts: list
    digest: str
    hour: int | None = None

    @property
    def slot(self):
        return self.day.day if self.hour is None else self.hour


def dates(args, config, clock):
    if args.month is None:
        return [s3_source.sales_day(args.date, config, clock)]
    first = date.fromisoformat(args.month + "-01")
    yesterday = s3_source.sales_day(None, config, clock)
    last = calendar.monthrange(first.year, first.month)[1]
    if first.isoformat()[:7] != args.month or first.replace(day=last) > yesterday:
        raise ValueError("Expected a completed month")
    return [first.replace(day=n) for n in range(1, last + 1)]


def tab_name(day, config):
    return {"{dd}": f"{day.day:02}", "{d}": str(day.day)}[config["sheet_pattern"]]


def read_batch(args, config, days, requests):
    batch = []
    files = {}
    missing = []
    cells = 0
    session = s3_source.connection(config, args.prompt_aws) if requests else nullcontext()
    with session as client:
        for day, hour in days:
            label = str(day) if hour is None else f"{day} {hour:02}:00"
            try:
                if hour is not None:
                    name = hourly.filename(day, hour)
                    raw = hourly.read_source(client, requests, args.csv_dir, name)
                    files[name] = raw
                    parsed = parse_daily(raw, day, config, hour=hour)
                    if set(parsed[0][0]) != OUTLET_COLUMNS:
                        hourly.validate(parsed[0], config["time_column"], hour)
                elif requests:
                    check_daily_name(requests[day][0]["Key"].rsplit("/", 1)[-1])
                    parsed = parse_daily(s3_source.download(client, *requests[day]), day, config)
                else:
                    path = args.csv or args.csv_dir / f"dailysales_{day}_{day}.csv"
                    parsed = read_daily(path, day, config)
            except (FileNotFoundError, s3_source.MissingObject):
                if not args.month and not args.hourly:
                    raise
                missing.append(label)
                continue
            except s3_source.SourceError as exc:
                raise type(exc)(f"{label} {exc}") from None
            except (UnicodeError, csv.Error):
                raise ValueError(f"{label} Invalid UTF-8 or CSV syntax") from None
            except ValueError as exc:
                raise ValueError(f"{label} {exc}") from None
            tab = str(hour) if hour is not None else tab_name(day, config)
            item = DailyInput(day, tab, *parsed, hour=hour)
            cells += (len(item.rows)-1) * len(item.rows[0])
            require(cells <= 4000000, "Batch exceeds four million data cells")
            require(not batch or item.rows[0] == batch[0].rows[0],
                    f"{label} Inconsistent batch headers")
            batch.append(item)
        if args.hourly:
            hourly.read_fuel(client, requests, args.csv_dir, *days[-1], files, missing)
    if missing:
        kind = "hourly" if args.hourly else "daily"
        failure = s3_source.MissingObject(f"Missing {kind} CSVs: " + ", ".join(missing))
        failure.missing = missing
        raise failure
    return batch, files
