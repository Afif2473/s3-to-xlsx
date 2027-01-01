import argparse
import csv
import json
import sys
from datetime import date
from pathlib import Path

from publish import publish, report_lock, snapshot
from validation import read_daily
from workbook import Conflict, prepare, totals

MONTHS = ("January February March April May June July August September October "
          "November December").split()


def route(path, day):
    config = json.loads(path.read_text(encoding="utf-8-sig"))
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
    return config, target, folder / names.popitem()[1], tab


def error(code, message):
    print(message, file=sys.stderr)
    return code


def main(argv=None):
    parser = argparse.ArgumentParser(allow_abbrev=False)
    parser.add_argument("--csv", type=Path, required=True)
    parser.add_argument("--date", required=True)
    parser.add_argument("--replace", action="store_true")
    parser.add_argument("--check", action="store_true")
    parser.add_argument("--config", type=Path, default=Path(__file__).with_name("config.json"))
    args = parser.parse_args(argv)
    try:
        day = date.fromisoformat(args.date)
        if day.isoformat() != args.date:
            raise ValueError
        config, target, alternate, tab = route(args.config, day)
    except (ValueError, OSError, KeyError, TypeError):
        return error(2, "Check ISO date and configuration")
    try:
        rows, amounts, digest = read_daily(args.csv, day, config)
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
