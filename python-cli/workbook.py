import json
import os
from decimal import Decimal
from hashlib import sha256
from pathlib import Path
from tempfile import TemporaryDirectory

from openpyxl import Workbook, load_workbook


def totals(rows, amounts):
    return [sum(row[i] for row in rows[1:]) for i in amounts]


def verify(path, tab, rows, amounts, metadata):
    book = load_workbook(path, read_only=True)
    try:
        sheet = book[tab]
        info = book["_import"]
        if (book.sheetnames != [tab, "_import"] or info.sheet_state != "hidden"
                or list(info.values) != metadata):
            raise ValueError("Unexpected report structure")
        sums = [Decimal(0)] * len(amounts)
        for expected, actual in zip(rows, sheet.rows, strict=True):
            for value, cell in zip(expected, actual, strict=True):
                if isinstance(value, Decimal):
                    if cell.data_type != "n" or Decimal(str(cell.value)) != value:
                        raise ValueError("Amount changed")
                elif cell.value != value or (value is not None and cell.data_type != "s"):
                    raise ValueError("Text changed")
            if expected is not rows[0]:
                for j, i in enumerate(amounts):
                    sums[j] += Decimal(str(actual[i].value))
        if sums != totals(rows, amounts):
            raise ValueError("Totals changed")
    finally:
        book.close()


def publish(target, day, tab, rows, amounts, digest):
    book = Workbook()
    sheet = book.active
    sheet.title = tab
    checksum = sha256()
    for number, row in enumerate(rows, 1):
        sheet.append(row)
        normalized = []
        for i, value in enumerate(row, 1):
            cell = sheet.cell(number, i)
            if isinstance(value, str):
                cell.data_type = "s"
                cell.number_format = "@"
            elif isinstance(value, Decimal):
                cell.number_format = "0.00"
            normalized.append((cell.data_type, str(value) if value is not None else None))
        checksum.update(json.dumps(normalized).encode())
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    metadata = [("month", day.isoformat()[:7]), ("date", day.isoformat()),
                ("range", sheet.dimensions), ("mapping", "1"), ("source", digest),
                ("cells", checksum.hexdigest())]
    metadata.extend(("header", name) for name in rows[0])
    info = book.create_sheet("_import")
    info.sheet_state = "hidden"
    for key, value in metadata:
        info.append([key, value])
        info.cell(info.max_row, 2).data_type = "s"

    target.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=target.parent) as folder:
        staged = Path(folder) / "report.xlsx"
        book.save(staged)
        verify(staged, tab, rows, amounts, metadata)
        # Atomic create only, even if another process published during verification.
        os.link(staged, target)
