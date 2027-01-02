import json
import re
from datetime import date, datetime
from decimal import Decimal
from hashlib import sha256
from io import BytesIO
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter

from validation import OUTLET_COLUMNS, VOLUMES


class Conflict(Exception):
    pass


def require(ok, message="Unsupported or edited workbook"):
    if not ok:
        raise Conflict(message)


def totals(rows, amounts):
    return [sum(row[i] for row in rows[1:]) for i in amounts]


def checksum(rows, legacy=False):
    result = sha256()
    for row in rows:
        normalized = []
        for value in row:
            kind = "s" if isinstance(value, str) else "n"
            if value is None:
                text = None
            elif isinstance(value, datetime):
                kind, text = "d", value.isoformat()
            elif legacy or kind == "s":
                text = str(value)
            else:
                number = Decimal(str(value))
                text = str(number.normalize()) if number else "0"
            normalized.append((kind, text))
        result.update(json.dumps(normalized).encode())
    return result.hexdigest()


def area(height, width):
    return f"A1:{get_column_letter(width)}{height}"


def read_range(sheet, height, width):
    require(2 <= height <= 1048574 and 1 <= width <= 256 and (height-1)*width <= 4000000)
    for row in sheet.iter_rows(max_row=height, max_col=width):
        for cell in row:
            require(cell.data_type in ("s", "n", "d"), "Managed cell type changed")
        yield [cell.value for cell in row]


def inspect(book, month, mapping, incoming):
    info = book["_import"]
    require(info.sheet_state == "hidden" and info.max_column == 2)
    require(all(c.data_type == "s" for row in info for c in row))
    items = list(info.values)
    require(items.pop(0) == ("month", month), "Wrong reporting month")
    records = {}
    while items:
        fields = ("date", "range", "mapping", "source", "cells")
        require(tuple(k for k, v in items[:5]) == fields)
        record = dict(items[:5])
        del items[:5]
        day = date.fromisoformat(record["date"])
        if mapping.startswith("hourly-"):
            require(items and items[0][0] == "hour" and day in incoming)
            slot = int(items.pop(0)[1])
            require(0 <= slot <= 23)
            record["hour"] = str(slot)
            tabs = [s for s in book.sheetnames if s == str(slot)]
        else:
            slot = day.day
            tabs = [s for s in book.sheetnames if s in (str(slot), f"{slot:02}")]
        require(day.isoformat()[:7] == month and slot not in records)
        headers = []
        while items and items[0][0] == "header":
            headers.append(items.pop(0)[1])
        require(len(tabs) == 1, "Missing or duplicate day tab")
        sheet = book[tabs[0]]
        require(sheet.sheet_state == "visible" and not sheet.merged_cells.ranges)
        height = int(re.search(r"[0-9]+$", record["range"])[0])
        width = len(headers)
        require(record["range"] == area(height, width))
        require([sheet.cell(1, i+1).value for i in range(width)] == headers)
        if record["mapping"] == "1":
            entry = incoming.get(day)
            require(entry, "Upgrade with original daily CSV first")
            rows, digest = entry.rows, entry.digest
            require(record["source"] == digest and checksum(rows, True) == record["cells"],
                    "First upgrade requires the original milestone 1 CSV")
            record.update(mapping=mapping, cells=checksum(rows))
        require(record["mapping"] == mapping, "Column configuration changed")
        require(checksum(read_range(sheet, height, width)) == record["cells"],
                "Managed data changed")
        records[slot] = (sheet.title, height, headers, record)
    require(records and len(records) + 1 == len(book.sheetnames), "Unknown sheet")
    return records


def open_report(data, month, mapping, incoming):
    if data is None:
        book = Workbook()
        book.remove(book.active)
        book.create_sheet("_import").sheet_state = "hidden"
        return book, {}
    try:
        with ZipFile(BytesIO(data)) as archive:
            for name in archive.namelist():
                require(re.fullmatch(r"(?:\[Content_Types\].xml|_rels/.rels|docProps/(?:app|core).xml|"
                                     r"xl/(?:workbook.xml|styles.xml|sharedStrings.xml|theme/theme1.xml|"
                                     r"_rels/workbook.xml.rels|worksheets/sheet[0-9]+.xml))", name))
        book = load_workbook(BytesIO(data))
        return book, inspect(book, month, mapping, incoming)
    except Conflict:
        raise
    except Exception as exc:
        raise Conflict("Invalid report or ownership metadata") from exc


def prepare(data, batch, config, replace):
    month = batch[0].day.isoformat()[:7]
    schema = [config[k] for k in ("date_column", "text_columns", "decimal_columns")]
    mapping = "2-" + sha256(json.dumps(schema).encode()).hexdigest()
    hourly = batch[0].hour is not None
    if hourly:
        schema.append(config["time_column"])
        mapping = "hourly-1-" + sha256(json.dumps(schema).encode()).hexdigest()
    if set(batch[0].rows[0]) == OUTLET_COLUMNS:
        mapping = "hourly-outlet-1" if hourly else "outlet-1"
    book, records = open_report(data, month, mapping, {item.day: item for item in batch})
    if hourly and data is not None:
        require(set(records) == {item.hour for item in batch}, "Wrong hourly coverage")
    changed = False
    for item in batch:
        try:
            if apply_day(book, records, mapping, item, replace):
                changed = True
        except Conflict as exc:
            raise Conflict(f"{item.day} {exc}") from exc
    if not changed:
        return None
    tab = batch[0].tab
    del book["_import"]
    info = book.create_sheet("_import")
    info.sheet_state = "hidden"
    info.append(["month", month])
    for index, key in enumerate(sorted(records)):
        title, _, headers, record = records[key]
        book.move_sheet(title, offset=index-book.sheetnames.index(title))
        for field, value in record.items():
            info.append([field, value])
        for name in headers:
            info.append(["header", name])
            info.cell(info.max_row, 2).data_type = "s"
    book.active = book[tab]
    return book, month, mapping, records


def apply_day(book, records, mapping, item, replace):
    day, tab, rows, digest = item.day, item.tab, item.rows, item.digest
    old = records.get(item.slot)
    if old:
        title, height, headers, record = old
        require(title == tab, "Day naming conflict")
        if record["source"] == digest:
            require(record["cells"] == checksum(rows))
            # Version 1 needs one verified save to normalize numeric checksums.
            if book["_import"]["B4"].value != "1":
                return False
        else:
            require(replace, "Changed source requires --replace")
        sheet = book[tab]
        for cell in list(sheet._cells.values()):
            if cell.row <= height and cell.column <= len(headers):
                cell.value = None
            elif cell.row <= len(rows) and cell.column <= len(rows[0]):
                require(cell.value is None, "Expansion would overwrite occupied cells")
    else:
        sheet = book.create_sheet(tab)
    for r, row in enumerate(rows, 1):
        for c, value in enumerate(row, 1):
            cell = sheet.cell(r, c)
            cell.value = value
            if isinstance(value, str):
                cell.data_type = "s"
            if isinstance(value, datetime):
                cell.number_format = "yyyy-mm-dd hh:mm:ss"
            elif isinstance(value, Decimal):
                cell.number_format = "0.000" if rows[0][c-1] in VOLUMES and mapping.endswith("outlet-1") else "0.00"
            elif isinstance(value, int):
                cell.number_format = "0"
            else:
                cell.number_format = "@"
    if mapping.endswith("outlet-1"):
        for name in ("start_date", "end_date"):
            sheet.column_dimensions[get_column_letter(rows[0].index(name)+1)].width = 22
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = area(len(rows), len(rows[0]))
    record = dict(date=day.isoformat(), range=sheet.auto_filter.ref, mapping=mapping,
                  source=digest, cells=checksum(rows))
    if item.hour is not None:
        record["hour"] = str(item.hour)
    records[item.slot] = (tab, len(rows), rows[0], record)
    return True


def verify(path, prepared, batch):
    original, _, _, records = prepared
    incoming = {item.tab: item for item in batch}
    book = load_workbook(path, read_only=True)
    try:
        if (book.sheetnames != original.sheetnames or book["_import"].sheet_state != "hidden"
                or list(book["_import"].values) != list(original["_import"].values)):
            raise ValueError("Report structure changed")
        for tab, height, headers, record in records.values():
            sheet = book[tab]
            if sheet.sheet_state != "visible":
                raise ValueError("Day hidden")
            rows = read_range(sheet, height, len(headers))
            item = incoming.get(tab)
            if item:
                # Stream the staged file once, checking every value and its type.
                sums = [Decimal(0)] * len(item.amounts)
                for index, (actual, expected) in enumerate(zip(rows, item.rows, strict=True)):
                    for i, value in enumerate(expected):
                        if isinstance(value, Decimal):
                            if not isinstance(actual[i], (float, int)):
                                raise ValueError("Numeric data changed type")
                            actual[i] = Decimal(str(actual[i]))
                    if actual != expected:
                        raise ValueError("Staged values changed")
                    if index:
                        for j, i in enumerate(item.amounts):
                            sums[j] += actual[i]
                if sums != totals(item.rows, item.amounts):
                    raise ValueError("Totals changed")
            elif checksum(rows) != record["cells"]:
                raise ValueError("Other managed day changed")
    finally:
        book.close()
