"""K26 storage checks and the Windows handle shared with the VBA edition."""
from __future__ import annotations

import ctypes
import hashlib
import tempfile
from contextlib import contextmanager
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


def _absolute_path(path: Path) -> Path:
    # POSIX absolute() would hide a Windows UNC prefix under the working directory.
    if os.name != "nt" and str(path).startswith(("\\\\", "//")):
        raise OSError("A Windows session is required to verify UNC storage.")
    return path.absolute()


def local_write_path(path: Path) -> Path:
    """Reject remote, reparse, multi-link and known synchronized locations."""
    path = _absolute_path(path)
    if classify_storage_path(path) != "local_ntfs":
        raise OSError("Shared or synchronized writes are not supported; use a local folder.")
    if os.name == "nt" and ctypes.windll.kernel32.GetDriveTypeW(str(path.anchor)) != 3:
        raise OSError("A verified local fixed drive is required.")
    check_links(path)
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
        handle = create_file(str(path), 0xC0000000, 0, None, 4, 0x200080, None)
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
    stream = os.fdopen(fd, "r+b")
    try:
        info = os.fstat(fd)
        if info.st_nlink != 1 or not stat.S_ISREG(info.st_mode) or getattr(info, "st_file_attributes", 0) & 0x400:
            raise OSError("K26: Unsafe sidecar identity.")
        return stream
    except BaseException:
        stream.close()
        raise


def check_links(path: Path) -> None:
    for item in (*reversed(path.parents), path):
        try:
            info = item.lstat()
        except FileNotFoundError:
            continue
        if stat.S_ISLNK(info.st_mode) or getattr(info, "st_file_attributes", 0) & 0x400:
            raise OSError("A reparse point or link prevents verification of the local path.")
        if stat.S_ISREG(info.st_mode) and info.st_nlink != 1:
            raise OSError("A file with multiple directory entries cannot be locked safely.")


def _windows_check(path: Path, *, remote: bool, writable: bool) -> None:
    from ctypes import wintypes as w
    kernel = ctypes.WinDLL("kernel32", use_last_error=True)
    create = kernel.CreateFileW
    create.argtypes = (w.LPCWSTR, w.DWORD, w.DWORD, w.LPVOID, w.DWORD, w.DWORD, w.HANDLE)
    create.restype = w.HANDLE
    # OPEN_EXISTING only. Check DELETE and write sharing before replacing a workbook.
    handle = create(str(path), 0x40010000 if writable else 0x80, 7, None, 3, 0x02000000, None)
    if handle == ctypes.c_void_p(-1).value:
        raise ctypes.WinError(ctypes.get_last_error())
    try:
        if remote:
            info = (w.DWORD * 64)()
            if not kernel.GetFileInformationByHandleEx(w.HANDLE(handle), 13, info, ctypes.sizeof(info)):
                raise ctypes.WinError(ctypes.get_last_error())
            if info[1] != 0x20000:  # FileRemoteProtocolInfo.Protocol == WNNC_NET_LANMAN
                raise OSError("K26: Only verified Windows SMB shares are supported.")
    finally:
        kernel.CloseHandle(w.HANDLE(handle))


def present(path: Path) -> bool:
    try:
        path.lstat()
    except FileNotFoundError:
        return False
    return True


def workbook_path(path: Path) -> Path:
    path = _absolute_path(path)
    storage = classify_storage_path(path)
    if storage == "local_ntfs":
        return local_write_path(path)
    if storage != "smb_unc" or os.name != "nt":
        raise OSError(f"K26: Unsupported workbook storage ({storage}).")
    check_links(path)
    # Resolve the existing directory by handle even for a not-yet-created file.
    parent = path.parent.resolve(strict=True)
    if not parent.drive.startswith("\\\\") or classify_storage_path(parent) != storage:
        raise OSError("K26: Cannot verify the mapped drive's UNC identity.")
    _windows_check(parent, remote=True, writable=False)
    canonical = parent / path.name
    if present(canonical):
        canonical = canonical.resolve(strict=True)
    if canonical.parent != parent or classify_storage_path(canonical) != storage:
        raise OSError("K26: Unexpected share redirection.")
    check_links(canonical)
    return canonical


def check_target(path: Path) -> None:
    for marker in (path.with_suffix(path.suffix + ".aplock"),
                   path.with_name(f".{path.name}.reconcilia.lock"), path.with_name("~$" + path.name)):
        if present(marker):
            raise OSError("K26: Active Excel owner or legacy lock. Close the workbook and review locks.")
    if os.name == "nt" and present(path):
        _windows_check(path, remote=classify_storage_path(path) == "smb_unc", writable=True)


@contextmanager
def report_output(path: Path):
    """Stage exports beside their destination. Never truncate a live report."""
    target = workbook_path(path)
    check_target(target)

    def digest(file: Path):
        if not present(file):
            return None
        with file.open("rb") as stream:
            return hashlib.file_digest(stream, "sha256").digest()

    previous = digest(target)
    with tempfile.NamedTemporaryFile(dir=target.parent, suffix=target.suffix, delete=False) as stream:
        staged = Path(stream.name)
    try:
        yield staged
        intended = digest(staged)
        check_target(target)
        if digest(target) != previous:
            raise OSError("Report destination changed. Choose a new file.")
        if previous is None and os.name == "nt":
            os.rename(staged, target)
        else:
            os.replace(staged, target)
        if digest(target) != intended:
            raise OSError("Report could not be verified. Check the destination before retrying.")
    finally:
        staged.unlink(missing_ok=True)
