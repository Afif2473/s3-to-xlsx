import calendar
import csv
from contextlib import nullcontext
from dataclasses import dataclass
from datetime import date

import s3_source
from validation import parse_daily, read_daily, require


@dataclass
class DailyInput:
    day: date
    tab: str
    rows: list
    amounts: list
    digest: str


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
    missing = []
    cells = 0
    session = s3_source.connection(config, args.prompt_aws) if requests else nullcontext()
    with session as client:
        for day in days:
            try:
                if requests:
                    raw = s3_source.download(client, *requests[day])
                    parsed = parse_daily(raw, day, config)
                else:
                    path = args.csv or args.csv_dir / f"dailysales_{day}_{day}.csv"
                    parsed = read_daily(path, day, config)
            except (FileNotFoundError, s3_source.MissingObject):
                if not args.month:
                    raise
                missing.append(str(day))
                continue
            except s3_source.SourceError as exc:
                raise s3_source.SourceError(f"{day} {exc}") from None
            except (UnicodeError, csv.Error):
                raise ValueError(f"{day} Invalid UTF-8 or CSV syntax") from None
            except ValueError as exc:
                raise ValueError(f"{day} {exc}") from None
            item = DailyInput(day, tab_name(day, config), *parsed)
            cells += (len(item.rows)-1) * len(item.rows[0])
            require(cells <= 4000000, "Batch exceeds four million data cells")
            require(not batch or item.rows[0] == batch[0].rows[0],
                    f"{day} Inconsistent monthly headers")
            batch.append(item)
    if missing:
        raise s3_source.SourceError("Missing daily CSVs: " + ", ".join(missing))
    return batch
