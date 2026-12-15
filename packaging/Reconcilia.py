"""Reconcilia Studio offline setup. Distributed as the genuine text file Reconcilia.txt."""
from __future__ import annotations

import argparse
import ctypes
import hashlib
import json
import locale
import os
import platform
import re
import shutil
import stat
import struct
import subprocess
import sys
import uuid
from contextlib import contextmanager
from datetime import datetime, timezone
from pathlib import Path, PurePosixPath


MESSAGES = {
    "en": ("Reconcilia Studio offline setup", "Checks completed", "Studio is ready",
           "Setup or launch blocked. Check the details and contact your installer."),
    "tr": ("Reconcilia Studio çevrimdışı kurulum", "Denetimler tamamlandı", "Studio hazır",
           "Kurulum veya başlatma engellendi. Ayrıntıları kontrol edip kurulum sorumlusuna başvurun."),
    "fr": ("Installation hors ligne de Reconcilia Studio", "Vérifications terminées", "Studio est prêt",
           "Installation ou démarrage bloqué. Consultez les détails et contactez votre responsable."),
}
MANIFEST = "PACKAGE-MANIFEST.txt"
IDENTITY = "installation.json"
LOCKFILE = "requirements-lock.txt"
ID_PATTERN = re.compile(r"[0-9a-f]{32}")
SHA_PATTERN = re.compile(r"[0-9a-f]{64}")
SOURCE_PATTERN = re.compile(r"source/(?:reconcilia_studio/(?:[a-zA-Z0-9_]+/)*[a-zA-Z0-9_]+\.py|requirements-lock\.txt)")


class SetupError(RuntimeError):
    pass


def digest(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def file_digest(path: Path) -> str:
    with path.open("rb") as stream:
        return hashlib.file_digest(stream, "sha256").hexdigest()


def read_text_bytes(path: Path) -> bytes:
    data = path.read_bytes()
    decoded = data.decode("utf-8")
    if any(ord(char) < 32 and char not in "\t\r\n" for char in decoded):
        raise SetupError(f"Invalid text file: {path.name}")
    return data


def checked_path(path: Path, *, local: bool = False) -> Path:
    path = path.absolute()
    if ".." in path.parts:
        raise SetupError("Parent traversal is not allowed.")
    if local and ctypes.windll.kernel32.GetDriveTypeW(str(path.anchor)) != 3:
        raise SetupError("Select a local fixed drive.")
    if local and any(word in str(path).casefold() for word in ("onedrive", "sharepoint", "dropbox", "icloud", "google drive")):
        raise SetupError("Select a local installation outside synchronized folders.")
    for parent in (*reversed(path.parents), path):
        try:
            info = parent.lstat()
        except FileNotFoundError:
            continue
        if stat.S_ISLNK(info.st_mode) or getattr(info, "st_file_attributes", 0) & 0x400:
            raise SetupError(f"Link or reparse point: {parent.name}")
        if stat.S_ISREG(info.st_mode) and info.st_nlink != 1:
            raise SetupError(f"Multiple hard links: {parent.name}")
    return path.resolve()


def package(folder: Path) -> tuple[dict, dict[str, bytes]]:
    folder = checked_path(folder)
    data = json.loads(read_text_bytes(checked_path(folder / MANIFEST)))
    if (
        data["schema_version"] != 1 or data["edition"] != "studio"
        or not re.fullmatch(r"[0-9a-f]{40}", data["source_commit"])
        or not re.fullmatch(r"[0-9]+\.[0-9]+\.[0-9]+(?:rc[0-9]+)?", data["version"])
    ):
        raise SetupError("Unrecognized package version or edition.")
    members: set[str] = set()
    files: dict[str, bytes] = {}
    for entry in data["files"]:
        name, destination = entry["member"], entry.get("destination")
        if not re.fullmatch(r"[A-Za-z0-9_.-]+(?:/[A-Za-z0-9_.-]+)*\.txt", name):
            raise SetupError("Unexpected package member.")
        if any(part in {".", ".."} for part in PurePosixPath(name).parts):
            raise SetupError("Invalid package member path.")
        if name.casefold() in members or name.casefold() == MANIFEST.casefold():
            raise SetupError("Duplicate package member.")
        members.add(name.casefold())
        if destination is not None and (
            not SOURCE_PATTERN.fullmatch(destination) or name != destination + ".txt"
            or destination.casefold() in {key.casefold() for key in files}
        ):
            raise SetupError("Disallowed or duplicate installed path.")
        content = read_text_bytes(checked_path(folder / name))
        if digest(content) != entry["sha256"]:
            raise SetupError(f"SHA-256 mismatch: {name}")
        if destination is not None:
            files[destination] = content
    actual = set()
    for item in folder.rglob("*"):
        checked_path(item)
        if not item.is_dir():
            actual.add(item.relative_to(folder).as_posix().casefold())
    if actual != members | {MANIFEST.casefold()} or "reconcilia.txt" not in members:
        raise SetupError("Unexpected or missing extracted files. Extract into a new folder.")
    if not {f"source/{LOCKFILE}", "source/reconcilia_studio/__init__.py",
            "source/reconcilia_studio/ui/app.py"}.issubset(files):
        raise SetupError("Application sources or runtime lock are incomplete.")
    return data, files


@contextmanager
def installation_lock(root: Path):
    import msvcrt

    path = checked_path(root / ".setup.lock", local=True)
    with path.open("a+b") as stream:
        stream.seek(0)
        try:
            msvcrt.locking(stream.fileno(), msvcrt.LK_NBLCK, 1)
        except OSError as exc:
            raise SetupError("Another Studio setup is running.") from exc
        yield


def load_identity(root: Path) -> dict | None:
    path = checked_path(root / IDENTITY, local=True)
    if not path.exists():
        if any(item.name != ".setup.lock" for item in root.iterdir()):
            raise SetupError("Installation identity is missing. Preserve the directory and contact your installer.")
        return None
    info = json.loads(read_text_bytes(path))
    if (
        info["schema_version"] != 1 or info["edition"] != "studio" or info["mode"] != "local"
        or os.path.normcase(info["canonical_root"]) != os.path.normcase(str(root))
        or not ID_PATTERN.fullmatch(info["installation_id"]) or not ID_PATTERN.fullmatch(info["generation"])
    ):
        raise SetupError("Installation identity is invalid or bound to a different root.")
    return info


def write_identity(root: Path, info: dict) -> None:
    temporary = root / f".identity-{uuid.uuid4().hex}.tmp"
    try:
        with temporary.open("x", encoding="utf-8") as stream:
            json.dump(info, stream, indent=2)
            stream.flush()
            os.fsync(stream.fileno())
        os.replace(temporary, root / IDENTITY)
    finally:
        temporary.unlink(missing_ok=True)


def verified_wheels(wheelhouse: Path, lock: bytes) -> list[Path]:
    wheelhouse = checked_path(wheelhouse)
    whls = sorted(wheelhouse.glob("*.whl"))
    if not whls:
        subdirs = sorted(p for p in wheelhouse.iterdir() if p.is_dir())
        if len(subdirs) == 1:
            whls = sorted(checked_path(subdirs[0]).glob("*.whl"))
    required = {}
    for line in lock.decode("utf-8").splitlines():
        if not line.strip() or line.startswith("#"):
            continue
        match = re.fullmatch(r"([\w-]+)==([\w.]+) --hash=sha256:([a-f0-9]{64})", line)
        if match is None:
            raise SetupError("Invalid offline runtime lock entry.")
        name, version, checksum = match.groups()
        required[checksum] = (name.replace("-", "_").lower(), version)
    found = {}
    for path in whls:
        checksum = file_digest(checked_path(path))
        if checksum in required:
            name, version = required[checksum]
            if not path.name.lower().startswith(f"{name}-{version}-") or checksum in found:
                raise SetupError("Unexpected name or duplicate approved wheel.")
            found[checksum] = path
    if not required or found.keys() != required.keys():
        raise SetupError("The approved wheelhouse is missing a required hash-locked wheel.")
    return list(found.values())


def runtime_path(root: Path, info: dict) -> Path:
    return checked_path(root / ("runtime-" + info["generation"]), local=True)


def verify_runtime(root: Path, info: dict, files: dict[str, bytes]) -> Path:
    runtime = runtime_path(root, info)
    for name, content in files.items():
        if file_digest(checked_path(runtime / name, local=True)) != digest(content):
            raise SetupError(f"Installed source changed: {name}. Run --repair.")
    expected = {n for n in files if n.startswith("source/reconcilia_studio/")}
    actual = {p.relative_to(runtime).as_posix() for p in (runtime / "source/reconcilia_studio").rglob("*")
              if not checked_path(p, local=True).is_dir()}
    if actual != expected:
        raise SetupError("Installed sources contain unexpected files. Run --repair.")
    python = checked_path(runtime / ".venv/Scripts/python.exe", local=True)
    if not python.is_file():
        raise SetupError("Isolated runtime is missing. Run --repair.")
    return runtime


def prepare_runtime(root: Path, info: dict, files: dict[str, bytes], wheelhouse: Path) -> None:
    wheels = verified_wheels(wheelhouse, files[f"source/{LOCKFILE}"])
    required_bytes = max(512 * 1024**2, 4 * sum(path.stat().st_size for path in wheels))
    if shutil.disk_usage(root).free < required_bytes:
        raise SetupError("Insufficient installation disk space.")
    runtime = runtime_path(root, info)
    runtime.mkdir()
    try:
        for name, content in files.items():
            path = runtime / name
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_bytes(content)
        wheel_stage = runtime / "wheelhouse"
        wheel_stage.mkdir()
        for wheel in wheels:
            shutil.copyfile(wheel, wheel_stage / wheel.name)
        work = runtime / "temp"
        work.mkdir()
        env = {key: value for key, value in os.environ.items() if not key.startswith(("PIP_", "PYTHON"))}
        env.update(TMP=str(work), TEMP=str(work), PYTHONDONTWRITEBYTECODE="1", PIP_CONFIG_FILE=os.devnull)
        subprocess.run(
            [sys.executable, "-I", "-B", "-m", "venv", str(runtime / ".venv")],
            env=env, check=True, capture_output=True, text=True,
        )
        python = runtime / ".venv/Scripts/python.exe"
        subprocess.run(
            [str(python), "-I", "-B", "-m", "pip", "--isolated", "--disable-pip-version-check", "install",
             "--no-index", "--require-hashes", "--only-binary=:all:", "--no-cache-dir", "--no-compile",
             "--find-links", str(wheel_stage), "-r", str(runtime / "source" / LOCKFILE)],
            env=env, check=True, capture_output=True, text=True,
        )
        subprocess.run(
            [str(python), "-I", "-B", "-c", "import PySide6.QtWidgets, polars, fastexcel, xlsxwriter, openpyxl"],
            env=env, check=True, capture_output=True, text=True,
        )
        write_identity(root, info)
    except BaseException:
        shutil.rmtree(runtime)
        raise


def log_failure(root: Path, error: Exception) -> None:
    # Verbose subprocess errors can contain local paths. Keep details on the operator console.
    try:
        folder = checked_path(root / "install-logs", local=True)
        folder.mkdir(exist_ok=True)
        record = {"timestamp": datetime.now(timezone.utc).isoformat(), "error": type(error).__name__}
        with (folder / f"{uuid.uuid4().hex}.json").open("x", encoding="utf-8") as stream:
            json.dump(record, stream)
    except OSError:
        pass


def main() -> int:
    # Windows uses the system code page for redirected streams by default.
    # Keep localized setup outcomes readable and prevent encoding errors after install.
    for stream in (sys.stdout, sys.stderr):
        if stream is not None and not stream.isatty():
            stream.reconfigure(encoding="utf-8", errors="backslashreplace")
    locale_name = (locale.getlocale()[0] or "en").split("_")[0].lower()
    system_lang = {"turkish": "tr", "french": "fr", "english": "en"}.get(locale_name, locale_name)
    parser = argparse.ArgumentParser(description=MESSAGES.get(system_lang, MESSAGES["en"])[0])
    parser.add_argument("--lang", choices=tuple(MESSAGES))
    parser.add_argument("--install-dir", type=Path)
    parser.add_argument("--wheelhouse", type=Path)
    modes = parser.add_mutually_exclusive_group()
    for mode in ("check", "repair", "version", "install-only"):
        modes.add_argument("--" + mode, action="store_true")
    args = parser.parse_args()
    _, checked, ready, failure = MESSAGES.get(args.lang or system_lang, MESSAGES["en"])
    root = None
    info = None
    try:
        metadata, files = package(Path(__file__).parent)
        if args.version:
            print(metadata["version"])
            return 0
        if sys.platform != "win32" or struct.calcsize("P") != 8 or platform.machine().upper() not in {"AMD64", "X86_64"}:
            raise SetupError("Windows x64 is required.")
        if sys.version_info[:2] not in {(3, 12), (3, 13), (3, 15)}:
            raise SetupError("Approved Windows x64 CPython 3.12, 3.13, or 3.15 is required.")
        legacy = Path(os.environ["LOCALAPPDATA"]) / "Reconcilia/Studio"
        root = checked_path(args.install_dir or legacy.with_name("Studio-v3"), local=True)
        if root.resolve().is_relative_to(legacy.resolve()):
            raise SetupError("Choose a separate Studio-v3 installation directory.")
        nearby = Path(__file__).resolve().parent.parent / "wheels"
        if args.wheelhouse is None and nearby.is_dir():
            args.wheelhouse = nearby
        if not args.check:
            root.mkdir(parents=True, exist_ok=True)
        if args.check and not root.exists():
            if not args.wheelhouse:
                raise SetupError("Provide --wheelhouse from the approved binary supply.")
            verified_wheels(args.wheelhouse, files[f"source/{LOCKFILE}"])
            print(checked)
            return 0
        with installation_lock(root):
            info = load_identity(root)
            if info and info["version"].split(".")[0] != metadata["version"].split(".")[0]:
                raise SetupError("This installation belongs to another major version.")
            current = info and (info["source_commit"], info["version"]) == (metadata["source_commit"], metadata["version"])
            if args.repair and not info:
                raise SetupError("Run initial setup before repair.")
            if not current and info and not args.repair:
                raise SetupError(f"Reconcilia {info.get('version', '?')} is installed here. Use --repair to upgrade to {metadata['version']}.")
            if current and not args.repair:
                runtime = verify_runtime(root, info, files)
            else:
                if not args.wheelhouse:
                    raise SetupError("Provide --wheelhouse from the approved binary supply.")
                if args.check:
                    verified_wheels(args.wheelhouse, files[f"source/{LOCKFILE}"])
                    print(checked)
                    return 0
                new_info = {
                    "schema_version": 1, "edition": "studio", "mode": "local", "canonical_root": str(root),
                    "installation_id": info["installation_id"] if info else uuid.uuid4().hex,
                    "generation": uuid.uuid4().hex, "version": metadata["version"], "source_commit": metadata["source_commit"],
                }
                prepare_runtime(root, new_info, files, args.wheelhouse)
                info = new_info
                runtime = verify_runtime(root, info, files)
            if args.check or args.install_only or args.repair:
                print(checked if args.check else ready)
                return 0
            command = (
                "import runpy,sys; sys.path.insert(0,sys.argv.pop(1));"
                "runpy.run_module('reconcilia_studio.ui.app',run_name='__main__')"
            )
            workspace = checked_path(root / "workspace" if args.install_dir else root.with_name("Workspace-v3"), local=True)
            gui_python = runtime / ".venv/Scripts" / ("pythonw.exe" if sys.executable.lower().endswith("pythonw.exe") else "python.exe")
            gui_args = ["--workspace", str(workspace)]
            if args.lang:
                gui_args += ["--lang", args.lang]
            subprocess.run(
                [str(gui_python), "-I", "-B", "-c", command, str(runtime / "source"), *gui_args],
                cwd=runtime, check=True,
                env={**os.environ, "RECONCILIA_INSTALL_ROOT": str(root)},
            )
        return 0
    except (OSError, ValueError, KeyError, TypeError, SetupError, subprocess.CalledProcessError) as exc:
        if root is not None and info is not None and not args.check:
            log_failure(root, exc)
        print(f"{failure}\n{exc}", file=sys.stderr)
        if isinstance(exc, subprocess.CalledProcessError) and exc.stderr:
            print(exc.stderr, file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
