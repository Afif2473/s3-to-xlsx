import csv
import io
import re
from decimal import Decimal
from hashlib import sha256

MAX_BYTES = 64 * 1024 * 1024


def require(condition, message):
    if not condition:
        raise ValueError(message)


def money(value, line):
    # At most 15 digits including cents, with no exponent or rounding.
    if not re.fullmatch(r"-?[0-9]{1,13}(?:\.[0-9]{1,2})?", value):
        raise ValueError(f"Invalid amount at line {line}")
    return Decimal(value)


def read_daily(path, day, config):
    with path.open("rb") as source:
        return parse_daily(source.read(MAX_BYTES + 1), day, config)


def parse_daily(raw, day, config):
    require(len(raw) <= MAX_BYTES, "CSV exceeds 64 MiB")
    reader = csv.reader(io.StringIO(raw.decode("utf-8-sig"), newline=""), strict=True)
    header = next(reader, [])
    require(0 < len(header) <= 256, "Expected 1 to 256 columns")
    names = {name.strip().casefold() for name in header}
    require("" not in names and len(names) == len(header), "Blank or duplicate header")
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
