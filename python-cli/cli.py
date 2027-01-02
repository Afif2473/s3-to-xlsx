import argparse
import json
import sys
from datetime import datetime, timezone
from pathlib import Path

from publish import ReportBusy, publish, report_lock, snapshot
import hourly
import s3_source
from batch import dates, read_batch, tab_name
from validation import load_config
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
    tab = tab_name(day, config)
    folder = path.resolve().parent / config["output_dir"]
    target = folder / names.pop(pattern)
    return target, folder / names.popitem()[1], tab


def error(code, message):
    print(datetime.now(timezone.utc).isoformat(timespec="seconds"), message, file=sys.stderr)
    return code


def main(argv=None, clock=None, diagnostics=None):
    parser = argparse.ArgumentParser(allow_abbrev=False)
    parser.add_argument("--csv", type=Path, help="Local CSV instead of S3. Requires --date")
    parser.add_argument("--date", help="YYYY-MM-DD, defaults to yesterday for S3")
    parser.add_argument("--hourly", action="store_true", help="Sales and fuel snapshot")
    parser.add_argument("--through-hour", type=int, help="Inclusive cutoff 0-23 with --hourly --date")
    parser.add_argument("--month", help="Complete past month YYYY-MM")
    parser.add_argument("--csv-dir", type=Path, help="Local folder for --month or --hourly")
    parser.add_argument("--replace", action="store_true")
    parser.add_argument("--prompt-aws", action="store_true",
                        help="Prompt for hidden IAM credentials for this S3 run")
    parser.add_argument("--check", action="store_true")
    parser.add_argument("--config", type=Path, default=Path(__file__).with_name("config.json"))
    args = parser.parse_args(argv)
    local = args.csv or args.csv_dir
    if ((args.hourly and (args.csv or args.month is not None or args.replace))
            or (args.through_hour is not None and not args.hourly)
            or (args.date is not None and args.month is not None)
            or (args.csv and args.date is None) or (args.csv_dir and args.month is None and not args.hourly)
            or (args.prompt_aws and local)):
        return error(2, "Conflicting input or period options. See --help")
    hint = "Check the configuration file path and JSON settings"
    try:
        config = load_config(args.config)
        hint = "Check timezone, reporting date and completed period"
        route_hint = "Check output_dir, workbook_pattern, sheet_pattern and column settings"
        if args.hourly:
            hint += " or hourly time_column and decimal_columns"
            day, cutoff = hourly.window(args, config, clock)
            hint = route_hint
            base, _, _ = route(args.config, day, config)
            target = base.parent / "hourly" / f"{day}_{cutoff:02}" / f"Sales_{day}_{cutoff:02}.xlsx"
            slots = [(day, hour) for hour in range(cutoff + 1)]
            hint = "Check bucket, region, hourly_prefix, dipping_prefix, receiving_prefix and max_bytes"
            requests = {} if local else hourly.requests(config, day, cutoff)
            period, scope = day, f"hours={cutoff+1} through={cutoff:02}"
        else:
            days = dates(args, config, clock)
            hint = route_hint
            target, alternate, tab = route(args.config, days[0], config)
            slots = [(day, None) for day in days]
            hint = "Check bucket, region, prefix, key_pattern, aws_profile and max_bytes"
            requests = {} if local else {day: s3_source.request(config, day) for day in days}
            period = args.month or days[0]
            scope = f"days={len(days)}" if args.month else f"sheet={tab}"
    except json.JSONDecodeError as exc:
        return error(2, f"Invalid configuration JSON at line {exc.lineno}, column {exc.colno}")
    except (ValueError, OSError, KeyError, TypeError, OverflowError):
        return error(2, hint)
    try:
        batch, files = read_batch(args, config, slots, requests)
    except s3_source.SourceError as exc:
        if diagnostics is not None:
            diagnostics["reason"] = exc.reason
            if isinstance(exc, s3_source.MissingObject):
                diagnostics["missing"] = getattr(exc, "missing", [str(period)])
        return error(3, str(exc))
    except OSError:
        return error(3, "Cannot read CSV")
    except ValueError as exc:
        return error(4, str(exc))

    count = sum(len(item.rows)-1 for item in batch)
    details = f"{period}  {target}  {scope}  rows={count}"
    daily = [totals(item.rows, item.amounts) for item in batch]
    for i, column in zip(batch[0].amounts, zip(*daily)):
        details += f"  {batch[0].rows[0][i]}={sum(column):.2f}"
    try:
        if args.hourly:
            status = hourly.publish_snapshot(target, batch, files, config, args.check)
        else:
            with report_lock(target, args.check), report_lock(alternate, args.check):
                if alternate.exists():
                    raise Conflict("Another supported filename exists for this month")
                try:
                    before = snapshot(target)
                except ReportBusy:
                    if args.month or args.replace or config.get("live_daily") is not True:
                        raise
                    from live_excel import update_open
                    status = update_open(target, batch, config, args.check)
                else:
                    prepared = prepare(before, batch, config, args.replace)
                    if prepared is None:
                        status = "UNCHANGED"
                    elif args.check:
                        status = "CHECKED"
                    else:
                        publish(target, before, prepared, batch)
                        status = "SAVED"
    except Conflict as exc:
        if diagnostics is not None and isinstance(exc, ReportBusy):
            diagnostics["reason"] = "LOCKED"
        return error(5, f"CONFLICT  {period}  {target}  {scope}  {exc}")
    except Exception:
        return error(6, "Report save or verification failed")
    print(status, details)
    return 0
