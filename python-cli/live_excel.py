"""Append a verified day in a running desktop Excel instance. Never open the target."""
import os
from contextlib import contextmanager
from pathlib import Path
from tempfile import TemporaryDirectory
from uuid import uuid4

import workbook
from publish import ReportBusy, save_backup


def find_open(target):
    import pythoncom
    import win32com.client as com

    # Bind only to a running document. GetObject(path) could open a second copy.
    table = pythoncom.GetRunningObjectTable()
    context = pythoncom.CreateBindCtx(0)
    for entry in table.EnumRunning():
        try:
            if os.path.normcase(entry.GetDisplayName(context, None)) == os.path.normcase(str(target)):
                obj = table.GetObject(entry).QueryInterface(pythoncom.IID_IDispatch)
                return com.Dispatch(obj)
        except pythoncom.com_error:
            continue
    # A newly opened workbook may not yet have registered a file moniker.
    app = com.GetActiveObject("Excel.Application")
    for book in app.Workbooks:
        if Path(book.FullName) == target:
            return book
    raise ReportBusy("Report is not accessible in this Windows session")


def ready(book, target):
    app = book.Application
    if (Path(book.FullName) != target or book.ReadOnly or not book.Saved
            or not app.Ready or not app.Interactive or not app.Visible
            or book.Windows.Count != 1 or not book.Windows(1).Visible
            or book.Windows(1).SelectedSheets.Count != 1):
        raise ReportBusy("Save your edits and leave Excel ready with one sheet selected")
    if (book.FileFormat != 51 or book.ProtectStructure or book.MultiUserEditing
            or book.HasVBProject or book.Connections.Count or book.LinkSources() is not None):
        raise workbook.Conflict("Unsupported live workbook")
    if getattr(book, "AutoSaveOn", False):
        raise workbook.Conflict("Live imports require a local report with AutoSave off")


@contextmanager
def excel_state(book):
    app = book.Application
    previous, active = app.ActiveWindow, book.ActiveSheet
    saved = {}
    try:
        for name in ("EnableEvents", "ScreenUpdating", "DisplayAlerts", "Interactive"):
            saved[name] = getattr(app, name)
            setattr(app, name, False)
        yield
    finally:
        try:
            book.Activate()
            active.Activate()
            if previous is not None:
                previous.Activate()
        finally:
            failure = None
            for name in reversed(saved):
                try:
                    setattr(app, name, saved[name])
                except Exception as exc:
                    failure = exc
            if failure:
                raise RuntimeError("Could not restore Excel state") from failure


def verify_copy(path, prepared):
    expected, month, mapping, records = prepared
    check, actual = workbook.open_report(path.read_bytes(), month, mapping, {})
    if actual != records or check.sheetnames != expected.sheetnames:
        raise ValueError("Live verification failed")


def apply(book, target, folder, before, prepared, batch, config):
    item = batch[0]
    expected = prepared[0]
    # Open only our new single-day file, never a copy of analyst-provided content.
    source_path = folder / f"{uuid4().hex}.xlsx"
    source = workbook.prepare(None, batch, config, False)
    source[0].save(source_path)
    workbook.verify(source_path, source, batch)
    ready(book, target)
    if target.read_bytes() != before:
        raise ReportBusy("Report changed while preparing live import")
    info = book.Worksheets("_import")
    if info.ProtectContents:
        raise workbook.Conflict("Protected ownership metadata")
    original = book.ActiveSheet
    position = expected.sheetnames.index(item.tab) + 1
    start = info.UsedRange.Rows.Count + 1
    end = start + 4 + len(item.rows[0])
    destination = info.Range(f"A{start}:B{end}")
    save_backup(target, before, folder)
    with excel_state(book):
        if not book.Saved or Path(book.FullName) != target:
            raise ReportBusy("Report changed before live import")
        added = None
        saving = False
        try:
            stage = book.Application.Workbooks.Open(str(source_path), UpdateLinks=0,
                                                    ReadOnly=True, AddToMru=False)
            try:
                stage.Worksheets(item.tab).Copy(Before=book.Worksheets(position))
                added = book.Worksheets(item.tab)
                stage.Worksheets("_import").Range(f"A2:B{end-start+2}").Copy(Destination=destination)
            finally:
                stage.Close(SaveChanges=False)
            book.Activate()
            original.Activate()
            preview = folder / "preview.xlsx"
            book.SaveCopyAs(str(preview))
            verify_copy(preview, prepared)
            if target.read_bytes() != before:
                raise ValueError("Report changed externally")
            saving = True
            book.Save()
            if not book.Saved:
                raise ValueError("Excel did not confirm save")
        except Exception:
            if added is not None and not saving:
                destination.ClearContents()
                added.Delete()
            raise
    # A successful return to the scheduler requires a verified disk copy.
    verify_copy(target, prepared)
    return "SAVED"


def update_open(target, batch, config, check):
    if (os.name != "nt" or len(batch) != 1 or batch[0].hour is not None
            or target.is_symlink() or not target.is_file()):
        raise ReportBusy("Live daily report unavailable")
    try:
        book = find_open(target)
        ready(book, target)
        before = target.read_bytes()
        prepared = workbook.prepare(before, batch, config, False)
        names = [sheet.Name for sheet in book.Sheets]
        tab = batch[0].tab
        if prepared is None:
            if tab not in names:
                raise workbook.Conflict("Live workbook differs from disk")
            return "UNCHANGED"
        if tab in names or names != [s for s in prepared[0].sheetnames if s != tab]:
            raise workbook.Conflict("Close Excel to upgrade or correct an existing report")
        if check:
            return "CHECKED"
    except workbook.Conflict:
        raise
    except Exception as exc:
        raise ReportBusy("Excel is busy or inaccessible. Save or close the report") from exc
    with TemporaryDirectory(dir=target.parent) as tmp:
        try:
            return apply(book, target, Path(tmp), before, prepared, batch, config)
        except ReportBusy:
            raise
        except Exception as exc:
            raise ValueError("Live update failed. Inspect report and backup") from exc
