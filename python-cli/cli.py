import argparse
import csv
import json
import sys
from datetime import datetime, timezone
from pathlib import Path

from publish import publish, report_lock, snapshot
import s3_source
from validation import parse_daily, read_daily
from workbook import Conflict, prepare, totals

MONTHS = ("January February March April May June July August September October "
          "November December").split()


def route(path, day, config):
    text = config["text_columns"]
    amounts = config["decimal_columns"]
    if not (isinstance(text, list) and text and isinstance(amounts, list) and amounts):
        raise ValueError
    names = [config["date_column"], *text, *amounts]
    if (not all(isinstance(n, str) and n.strip() for n in names)
            or len(set(n.casefold() for n in names)) != len(names)
            or not isinstance(config["output_dir"], str) or not config["output_dir"].strip()):
        raise ValueError
    pattern = config["workbook_pattern"]
    names = {
        "{MMMM} {yyyy}.xlsx": f"{MONTHS[day.month - 1]} {day.year:04}.xlsx",
        "Sales-{yyyy}-{MM}.xlsx": f"Sales-{day.year:04}-{day.month:02}.xlsx",
    }
    tab = {"{dd}": f"{day.day:02}", "{d}": str(day.day)}[config["sheet_pattern"]]
    folder = path.resolve().parent / config["output_dir"]
    target = folder / names.pop(pattern)
    return target, folder / names.popitem()[1], tab


def error(code, message):
    print(datetime.now(timezone.utc).isoformat(timespec="seconds"), message, file=sys.stderr)
    return code


def main(argv=None, clock=None):
    parser = argparse.ArgumentParser(allow_abbrev=False)
    parser.add_argument("--csv", type=Path, help="Local CSV instead of S3. Requires --date")
    parser.add_argument("--date", help="YYYY-MM-DD, defaults to yesterday for S3")
    parser.add_argument("--replace", action="store_true")
    parser.add_argument("--prompt-aws", action="store_true",
                        help="Prompt for hidden IAM credentials for this S3 run")
    parser.add_argument("--check", action="store_true")
    parser.add_argument("--config", type=Path, default=Path(__file__).with_name("config.json"))
    args = parser.parse_args(argv)
    if args.prompt_aws and args.csv:
        return error(2, "--prompt-aws cannot be combined with --csv")
    try:
        config = json.loads(args.config.read_text(encoding="utf-8-sig"))
        if args.csv and args.date is None:
            raise ValueError
        day = s3_source.sales_day(args.date, config, clock)
        target, alternate, tab = route(args.config, day, config)
        if not args.csv:
            params, limit = s3_source.request(config, day)
    except (ValueError, OSError, KeyError, TypeError, OverflowError):
        return error(2, "Check ISO date and configuration")
    try:
        if args.csv:
            rows, amounts, digest = read_daily(args.csv, day, config)
        else:
            raw = s3_source.fetch(config, params, limit, args.prompt_aws)
            rows, amounts, digest = parse_daily(raw, day, config)
    except s3_source.SourceError as exc:
        return error(3, str(exc))
    except OSError:
        return error(3, "Cannot read CSV")
    except (UnicodeError, csv.Error):
        return error(4, "Invalid UTF-8 or CSV syntax")
    except ValueError as exc:
        return error(4, str(exc))

    details = f"{day}  {target}  sheet={tab}  rows={len(rows)-1}"
    for i, total in zip(amounts, totals(rows, amounts)):
        details += f"  {rows[0][i]}={total:.2f}"
    try:
        with report_lock(target, args.check), report_lock(alternate, args.check):
            if alternate.exists():
                raise Conflict("Another supported filename exists for this month")
            before = snapshot(target)
            prepared = prepare(before, day, tab, rows, digest, config, args.replace)
            if prepared is None:
                status = "UNCHANGED"
            elif args.check:
                status = "CHECKED"
            else:
                publish(target, before, prepared, tab, rows, amounts)
                status = "SAVED"
    except Conflict as exc:
        return error(5, f"CONFLICT  {day}  {target}  sheet={tab}  {exc}")
    except Exception:
        return error(6, "Report save or verification failed")
    print(status, details)
    return 0
