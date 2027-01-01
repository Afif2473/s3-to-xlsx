import ctypes
import os
import stat
from contextlib import contextmanager
from pathlib import Path
from tempfile import TemporaryDirectory
from uuid import uuid4

import workbook
from workbook import Conflict


class ReportBusy(Conflict):
    pass


@contextmanager
def report_lock(target, check):
    lock = target.with_suffix(".xlsx.lock")
    if check:
        if lock.exists():
            raise ReportBusy("Report busy")
        yield
        return
    target.parent.mkdir(parents=True, exist_ok=True)
    try:
        handle = lock.open("xb")
    except FileExistsError as exc:
        raise ReportBusy("Report busy") from exc
    try:
        with handle:
            yield
    finally:
        lock.unlink()


def snapshot(target):
    if target.with_name("~$" + target.name).exists():
        raise ReportBusy("Close the report before importing")
    if target.is_symlink():
        raise Conflict("Close Excel and use a regular local file")
    try:
        if not target.exists():
            return None
        if os.name == "nt":
            # Share mode zero detects open handles even without an Excel owner file.
            kernel = ctypes.WinDLL("kernel32")
            create = kernel.CreateFileW
            create.restype = ctypes.c_void_p
            handle = create(str(target), 0x80000000, 0, None, 3, 0, None)
            if handle == ctypes.c_void_p(-1).value:
                raise ReportBusy("Close the report before importing")
            kernel.CloseHandle(ctypes.c_void_p(handle))
        return target.read_bytes()
    except OSError as exc:
        raise Conflict("Cannot read report") from exc


def save_backup(target, before, folder):
    backup = target.with_suffix(f".{uuid4().hex}.bak.xlsx")
    copy = Path(folder) / "backup.xlsx"
    copy.write_bytes(before)
    if copy.read_bytes() != before:
        raise ValueError("Backup verification failed")
    os.link(copy, backup)
    copy.unlink()
    backup.chmod(stat.S_IREAD)


def publish(target, before, prepared, batch):
    with TemporaryDirectory(dir=target.parent) as folder:
        staged = Path(folder) / "report.xlsx"
        prepared[0].save(staged)
        try:
            workbook.verify(staged, prepared, batch)
        except Conflict as exc:
            raise ValueError("Verification failed") from exc
        if before is not None:
            save_backup(target, before, folder)
        if snapshot(target) != before:
            raise Conflict("Report changed during import")
        if before is None:
            os.link(staged, target)
        else:
            os.replace(staged, target)
