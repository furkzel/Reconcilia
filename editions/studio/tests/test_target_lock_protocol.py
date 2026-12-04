"""Exercise K26 with the same target identity in independent Studio processes."""
from __future__ import annotations

import subprocess
import sys
from pathlib import Path

import pytest

from reconcilia_studio.tx.engine import ReconciliaTxEngine, TargetLockError


_PROBE = """
import os
import sys
from pathlib import Path
from reconcilia_studio.tx.engine import ReconciliaTxEngine, TargetLockError

engine = ReconciliaTxEngine(Path(sys.argv[1]))
try:
    lock, token = engine.acquire_lock(Path(sys.argv[2]))
except TargetLockError as exc:
    print(exc)
    sys.exit(3)
if len(sys.argv) > 3 and sys.argv[3] == "crash":
    print(lock.name, flush=True)
    os._exit(17)
engine.release_lock(lock, token)
print(lock.name)
"""


def test_target_sidecar_survives_replace_and_serializes_processes(tmp_path: Path) -> None:
    target = tmp_path / "Master.xlsx"
    target.write_bytes(b"original synthetic target")
    alias = tmp_path / "alias"
    alias.mkdir()
    target_alias = alias / ".." / target.name
    owner = ReconciliaTxEngine(tmp_path / "owner")
    peer = ReconciliaTxEngine(tmp_path / "peer")
    command = [sys.executable, "-B", "-c", _PROBE, str(tmp_path / "child"), str(target_alias)]

    lock, token = owner.acquire_lock(target)
    try:
        assert lock == tmp_path / ".Master.xlsx.reconcilia-v1.lock"
        with pytest.raises(TargetLockError, match="K26"):
            peer.acquire_lock(target_alias)

        staged = tmp_path / "staging.xlsx"
        staged.write_bytes(b"replacement synthetic target")
        staged.replace(target)
        owner.release_lock(lock, "unrelated-token")
        blocked = subprocess.run(command, capture_output=True, text=True, timeout=25)
        assert blocked.returncode == 3, blocked.stderr or blocked.stdout
        assert "K26" in blocked.stdout
    finally:
        owner.release_lock(lock, token)

    assert lock.is_file()
    acquired = subprocess.run(command, capture_output=True, text=True, timeout=25)
    assert acquired.returncode == 0, acquired.stderr or acquired.stdout
    assert acquired.stdout.strip() == lock.name
    assert lock.is_file()
    assert target.read_bytes() == b"replacement synthetic target"


def test_target_lock_releases_on_process_exit_without_deleting_sidecar(tmp_path: Path) -> None:
    target = tmp_path / "Master.xlsx"
    target.write_bytes(b"untouched synthetic target")
    command = [sys.executable, "-B", "-c", _PROBE, str(tmp_path / "child"), str(target), "crash"]
    crashed = subprocess.run(command, capture_output=True, text=True, timeout=25)
    assert crashed.returncode == 17, crashed.stderr or crashed.stdout
    sidecar = tmp_path / crashed.stdout.strip()
    assert sidecar.name == ".Master.xlsx.reconcilia-v1.lock"
    assert sidecar.is_file()

    engine = ReconciliaTxEngine(tmp_path / "replacement-session")
    lock, token = engine.acquire_lock(target)
    try:
        assert lock == sidecar
        assert target.read_bytes() == b"untouched synthetic target"
    finally:
        engine.release_lock(lock, token)
