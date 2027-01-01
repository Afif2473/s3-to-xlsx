import argparse
import csv
import json
import os
import sys
from datetime import date
from pathlib import Path

from validation import read_daily
from workbook import publish, totals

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
    if pattern not in ("{MMMM} {yyyy}.xlsx", "Sales-{yyyy}-{MM}.xlsx"):
        raise ValueError
    tab = {"{dd}": f"{day.day:02}", "{d}": str(day.day)}[config["sheet_pattern"]]
    filename = (pattern.replace("{MMMM}", MONTHS[day.month - 1])
                .replace("{yyyy}", f"{day.year:04}").replace("{MM}", f"{day.month:02}"))
    return config, path.resolve().parent / config["output_dir"] / filename, tab


def error(code, message):
    print(message, file=sys.stderr)
    return code


def main(argv=None):
    parser = argparse.ArgumentParser(allow_abbrev=False)
    parser.add_argument("--csv", type=Path, required=True)
    parser.add_argument("--date", required=True)
    parser.add_argument("--check", action="store_true")
    parser.add_argument("--config", type=Path, default=Path(__file__).with_name("config.json"))
    args = parser.parse_args(argv)
    try:
        day = date.fromisoformat(args.date)
        if day.isoformat() != args.date:
            raise ValueError
        config, target, tab = route(args.config, day)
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
    if os.path.lexists(target) or target.with_name("~$" + target.name).exists():
        return error(5, f"CONFLICT  {day}  {target}  sheet={tab}")
    if not args.check:
        try:
            publish(target, day, tab, rows, amounts, digest)
        except FileExistsError:
            return error(5, "Report already exists")
        except Exception:
            return error(6, "Report save or verification failed")
    print("CHECKED" if args.check else "SAVED", details)
    return 0
