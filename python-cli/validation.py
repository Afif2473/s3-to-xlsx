import csv
import io
import json
import re
from datetime import datetime
from decimal import Decimal
from hashlib import sha256

MAX_BYTES = 64 * 1024 * 1024
PRODUCTS = ("ron95", "ron97", "dd", "de")
COUNTS = {f"txn_{p}" for p in PRODUCTS} | {"txn_cstore", "qty_cstore"}
VOLUMES = {f"vol_{p}" for p in PRODUCTS}
AMOUNTS = {f"amt_{p}" for p in PRODUCTS} | {"amt_cstore"}
OUTLET_COLUMNS = COUNTS | VOLUMES | AMOUNTS | {
    "outlet_id", "site_id", "station", "start_date", "end_date"
}
COLUMN_KEYS = ("date_column", "text_columns", "decimal_columns", "time_column")


def load_config(path):
    config = json.loads(path.read_text(encoding="utf-8-sig"))
    require(isinstance(config, dict), "Expected a settings object")
    # A short job file selects the built-in outlet format. Keep legacy mappings
    # and authentication defaults intact for existing generic imports.
    config.pop("_outlet_only", None)
    if not any(k in config for k in COLUMN_KEYS):
        config["_outlet_only"] = True
        config.update(date_column="start_date", text_columns=["outlet_id"],
                      decimal_columns=sorted(AMOUNTS), time_column="start_date")
        if not config.get("aws_profile"):
            config.setdefault("credential_provider", "windows")
        config.setdefault("key_pattern", "year={yyyy}/month={MM}/dailysales_{date}_{date}.csv")
        config.setdefault("workbook_pattern", "{MMMM} {yyyy}.xlsx")
        config.setdefault("sheet_pattern", "{dd}")
    return config


def require(condition, message):
    if not condition:
        raise ValueError(message)


def money(value, line):
    # At most 15 digits including cents, with no exponent or rounding.
    if not re.fullmatch(r"-?[0-9]{1,13}(?:\.[0-9]{1,2})?", value):
        raise ValueError(f"Invalid amount at line {line}")
    return Decimal(value)


def read_daily(path, day, config):
    check_daily_name(path.name)
    with path.open("rb") as source:
        return parse_daily(source.read(MAX_BYTES + 1), day, config)


def check_daily_name(name):
    require(not re.fullmatch(r"dailysales_\d{4}-\d\d-\d\d_\d{4}_\d{4}-\d\d-\d\d_\d{4}\.csv",
                             name, re.I), "Hourly export cannot be used as a daily file")


def outlet_row(row, positions, day, hour, line):
    require(row[positions["outlet_id"]].strip(), f"Missing outlet_id at line {line}")
    active = False
    for name, i in positions.items():
        value = row[i]
        if name in AMOUNTS:
            row[i] = money(value, line)
        elif name in VOLUMES:
            require(re.fullmatch(r"-?[0-9]{1,12}(?:\.[0-9]{1,3})?", value),
                    f"Invalid volume at line {line}")
            row[i] = Decimal(value)
        elif name in COUNTS:
            require(re.fullmatch(r"-?[0-9]{1,15}", value), f"Invalid count at line {line}")
            row[i] = int(value)
        else:
            continue
        active |= row[i] != 0

    start, end = positions["start_date"], positions["end_date"]
    if not row[start] and not row[end]:
        require(not active, f"Activity without timestamps at line {line}")
        return
    require(len(row[start]) == len(row[end]), f"Inconsistent timestamps at line {line}")
    for i in (start, end):
        value = row[i]
        if hour is None and value == day.isoformat():
            row[i] = datetime.combine(day, datetime.min.time())
            continue
        require(re.fullmatch(r"[0-9]{4}-[0-9]{2}-[0-9]{2} [0-9]{2}:[0-9]{2}:[0-9]{2}", value),
                f"Invalid timestamp at line {line}")
        try:
            stamp = datetime.fromisoformat(value)
        except ValueError:
            raise ValueError(f"Invalid timestamp at line {line}") from None
        require(stamp.date() == day, f"Wrong sales date at line {line}")
        require(hour is None or stamp.hour == hour, f"Wrong sales hour at line {line}")
        row[i] = stamp
    require(row[start] <= row[end], f"Reversed timestamps at line {line}")


def parse_daily(raw, day, config, *, hour=None):
    require(len(raw) <= MAX_BYTES, "CSV exceeds 64 MiB")
    reader = csv.reader(io.StringIO(raw.decode("utf-8-sig"), newline=""), strict=True)
    header = next(reader, [])
    require(0 < len(header) <= 256, "Expected 1 to 256 columns")
    names = {name.strip().casefold() for name in header}
    require("" not in names and len(names) == len(header), "Blank or duplicate header")
    positions = {name: i for i, name in enumerate(header)}
    outlet = OUTLET_COLUMNS == positions.keys()
    if outlet:
        amounts = [i for name, i in positions.items() if name in AMOUNTS]
    else:
        resembles_outlet = ({"outlet_id", "start_date"} <= positions.keys()
                            and AMOUNTS.intersection(header) and VOLUMES.intersection(header))
        require(not config.get("_outlet_only") and not resembles_outlet,
                "Expected the complete 20-column outlet sales header")
        required = [config["date_column"], *config["text_columns"], *config["decimal_columns"]]
        require(set(required) <= set(header), "Missing required column")
        dates = header.index(config["date_column"])
        amounts = [header.index(name) for name in config["decimal_columns"]]
        identifiers = [header.index(name) for name in config["text_columns"]]
    rows = [header]
    for row in reader:
        line = reader.line_num
        require(len(rows) <= min(1048573, 4000000 // len(header)), "CSV exceeds row or cell limit")
        require(len(row) == len(header), f"Wrong column count at line {line}")
        if outlet:
            outlet_row(row, positions, day, hour, line)
        else:
            require(row[dates] == day.isoformat(), f"Wrong sales date at line {line}")
            require(all(row[i].strip() for i in identifiers), f"Missing identifier at line {line}")
            for i in amounts:
                row[i] = money(row[i], line)
        rows.append([None if value == "" else value for value in row])
    require(len(rows) > 1, "No sales records")
    for row in rows:
        for value in row:
            if isinstance(value, str):
                require(len(value.encode("utf-16-le")) <= 65534 and
                        not re.search(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]", value),
                        "Unsupported Excel text")
    return rows, amounts, sha256(raw).hexdigest()
