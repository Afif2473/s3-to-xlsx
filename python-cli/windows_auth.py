"""Only the dedicated Python automation credential, under the current Windows user."""
import ctypes
from ctypes import wintypes

TARGET = "S3ExcelPython/Automation"


class Credential(ctypes.Structure):
    _fields_ = [
        ("Flags", wintypes.DWORD), ("Type", wintypes.DWORD),
        ("TargetName", wintypes.LPWSTR), ("Comment", wintypes.LPWSTR),
        ("LastWritten", wintypes.FILETIME), ("CredentialBlobSize", wintypes.DWORD),
        ("CredentialBlob", ctypes.c_void_p), ("Persist", wintypes.DWORD),
        ("AttributeCount", wintypes.DWORD), ("Attributes", ctypes.c_void_p),
        ("TargetAlias", wintypes.LPWSTR), ("UserName", wintypes.LPWSTR),
    ]


def read_automation_keys():
    """Read a generic credential entered in Windows Credential Manager."""
    api = ctypes.WinDLL("advapi32", use_last_error=True)
    pointer = ctypes.POINTER(Credential)()
    api.CredReadW.argtypes = [wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD,
                              ctypes.POINTER(ctypes.POINTER(Credential))]
    api.CredReadW.restype = wintypes.BOOL
    api.CredFree.argtypes = [ctypes.c_void_p]
    api.CredFree.restype = None
    if not api.CredReadW(TARGET, 1, 0, ctypes.byref(pointer)):
        raise OSError("Automation credential unavailable")
    try:
        item = pointer.contents
        size = item.CredentialBlobSize
        if not item.UserName or not item.CredentialBlob or not 0 < size <= 2560 or size % 2:
            raise ValueError("Invalid automation credential")
        secret = ctypes.string_at(item.CredentialBlob, size).decode("utf-16-le").rstrip("\0")
        if not secret or not secret.isprintable() or not item.UserName.isprintable():
            raise ValueError("Invalid automation credential")
        return item.UserName, secret
    finally:
        api.CredFree(pointer)
