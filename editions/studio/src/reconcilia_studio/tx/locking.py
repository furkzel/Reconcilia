"""K26 storage checks and the Windows handle shared with the VBA edition."""
from __future__ import annotations

import ctypes
import json
import os
import stat
from pathlib import Path
from typing import BinaryIO

from ..core.readers import classify_storage_path


def validate_installation(workspace: Path) -> str | None:
    """Validate the bootstrap-managed identity before opening writable state."""
    configured_root = os.environ.get("RECONCILIA_INSTALL_ROOT")
    if configured_root is None:
        return None
    root = local_write_path(Path(configured_root))
    identity_path = local_write_path(root / "installation.json")
    try:
        identity = json.loads(identity_path.read_text(encoding="utf-8"))
        runtime = Path(__file__).resolve().parents[3]
        if (
            identity["schema_version"] != 1 or identity["edition"] != "studio" or identity["mode"] != "local"
            or Path(identity["canonical_root"]) != root or workspace != root / "workspace"
            or runtime.parent != root or runtime.name != "runtime-" + identity["generation"]
        ):
            raise ValueError("Installation and local workspace binding do not match.")
        return identity["installation_id"]
    except (OSError, ValueError, KeyError, TypeError) as exc:
        raise OSError("Studio installation identity is missing or invalid. Contact your installer.") from exc


def local_write_path(path: Path) -> Path:
    """Reject remote, reparse, multi-link and known synchronized locations."""
    path = path.absolute()
    if classify_storage_path(path) != "local_ntfs":
        raise OSError("Shared or synchronized writes are not supported; use a local folder.")
    if os.name == "nt" and ctypes.windll.kernel32.GetDriveTypeW(str(path.anchor)) != 3:
        raise OSError("A verified local fixed drive is required.")
    for item in (*reversed(path.parents), path):
        try:
            info = item.lstat()
        except FileNotFoundError:
            continue
        if stat.S_ISLNK(info.st_mode) or getattr(info, "st_file_attributes", 0) & 0x400:
            raise OSError("A reparse point or link prevents verification of the local path.")
        if stat.S_ISREG(info.st_mode) and info.st_nlink != 1:
            raise OSError("A file with multiple directory entries cannot be locked safely.")
    canonical = path.resolve()
    if classify_storage_path(canonical) != "local_ntfs":
        raise OSError("The canonical path is shared or synchronized.")
    return canonical


def open_exclusive(path: Path) -> BinaryIO:
    """Hold an OPEN_ALWAYS, share-mode-zero handle until the caller closes it."""
    if os.name == "nt":
        import msvcrt
        from ctypes import wintypes

        kernel = ctypes.WinDLL("kernel32", use_last_error=True)
        create_file = kernel.CreateFileW
        create_file.argtypes = (
            wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD, wintypes.LPVOID,
            wintypes.DWORD, wintypes.DWORD, wintypes.HANDLE,
        )
        create_file.restype = wintypes.HANDLE
        handle = create_file(str(path), 0xC0000000, 0, None, 4, 0x80, None)
        if handle == ctypes.c_void_p(-1).value:
            raise ctypes.WinError(ctypes.get_last_error())
        try:
            fd = msvcrt.open_osfhandle(handle, os.O_RDWR | os.O_BINARY)
        except BaseException:
            kernel.CloseHandle(wintypes.HANDLE(handle))
            raise
    else:
        import fcntl

        fd = os.open(path, os.O_CREAT | os.O_RDWR | os.O_NOFOLLOW, 0o600)
        try:
            fcntl.flock(fd, fcntl.LOCK_EX | fcntl.LOCK_NB)
        except BaseException:
            os.close(fd)
            raise
    return os.fdopen(fd, "r+b")
