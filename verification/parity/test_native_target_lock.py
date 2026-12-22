"""Verify the same Windows sidecar is exclusive across Excel and Studio processes."""
from __future__ import annotations

import json
import shutil
import subprocess
import sys
from pathlib import Path

import pytest
from openpyxl import Workbook

from reconcilia_studio.tx.engine import ReconciliaTxEngine
from verification.parity.native_inputs import REPO_ROOT, candidate_workbook, excel_python


_EXCEL_LOCK_PROBE = r'''
import json
import subprocess
import sys

req = json.loads(sys.stdin.read())
sys.path.insert(0, req["excel_tools"])
import xlauto

with xlauto.ExcelSession() as session:
    app = session.xl.Workbooks.Open(req["panel"], UpdateLinks=0)
    target = session.xl.Workbooks.Open(req["target"], UpdateLinks=0)
    try:
        assert not target.ReadOnly, "Excel opened the disposable target read-only"
        if not req["studio_owned"]:
            assert session.run(app, "K26DepolamaUygunMu", target, ""), "K26 rejected writable target"
            proc = subprocess.run(req["owner_probe"], capture_output=True, text=True, timeout=25)
            assert proc.returncode == 0, proc.stderr or proc.stdout
        reason = str(session.run(app, "KilitAl", target) or "")
        if req["studio_owned"]:
            if not reason:
                session.run(app, "KilitBirak", target)
                raise AssertionError("Excel acquired a sidecar already held by Studio")
            print(json.dumps({"excel_blocked": reason}))
        else:
            assert not reason, reason
            try:
                proc = subprocess.run(req["studio_probe"], capture_output=True, text=True, timeout=25)
                assert proc.returncode == 32, proc.stderr or proc.stdout
                print(json.dumps({"studio_sharing_violation": proc.stdout.strip()}))
            finally:
                session.run(app, "KilitBirak", target)
    finally:
        target.Close(False)
        app.Close(False)
'''

# Test the sidecar directly so Excel's independent ~$ workbook-owner file
# cannot account for the failure under test.
_STUDIO_SIDE_CAR_PROBE = """
import sys
from pathlib import Path
from reconcilia_studio.tx.locking import open_exclusive

try:
    with open_exclusive(Path(sys.argv[1])):
        pass
except OSError as exc:
    assert exc.winerror == 32, exc
    print(exc.winerror)
    sys.exit(32)
"""


@pytest.mark.skipif(sys.platform != "win32", reason="Windows Excel COM and Win32 sharing required")
def test_native_excel_studio_target_contention(tmp_path: Path) -> None:
    panel = candidate_workbook()
    if panel is None:
        pytest.skip("Set RECONCILIA_XLSM to the candidate native workbook")
    python = excel_python()
    assert python.is_file(), "Set RECONCILIA_EXCEL_PYTHON to the pywin32-enabled interpreter"

    panel_copy = tmp_path / "Reconcilia_Lock_Test.xlsm"
    shutil.copy2(panel, panel_copy)
    target = tmp_path / "Master.xlsx"
    workbook = Workbook()
    workbook.save(target)
    workbook.close()
    owner = ReconciliaTxEngine(tmp_path / "studio")

    def excel_probe(studio_owned: bool, sidecar: Path) -> dict:
        request = {
            "excel_tools": str(REPO_ROOT / "editions" / "excel" / "tools"),
            "panel": str(panel_copy),
            "target": str(target),
            "studio_owned": studio_owned,
            "owner_probe": [sys.executable, "-B", "-c", """
import sys
from pathlib import Path
from reconcilia_studio.tx.locking import check_target
try:
    check_target(Path(sys.argv[1]))
except OSError:
    sys.exit(0)
sys.exit(1)
""", str(target)],
            "studio_probe": [sys.executable, "-B", "-c", _STUDIO_SIDE_CAR_PROBE, str(sidecar)],
        }
        process = subprocess.run(
            [str(python), "-B", "-c", _EXCEL_LOCK_PROBE],
            input=json.dumps(request), capture_output=True, text=True, timeout=120,
        )
        assert process.returncode == 0, process.stderr or process.stdout
        return json.loads(process.stdout.strip().splitlines()[-1])

    lock, token = owner.acquire_lock(target)
    try:
        assert excel_probe(studio_owned=True, sidecar=lock)["excel_blocked"]
    finally:
        owner.release_lock(lock, token)

    assert excel_probe(studio_owned=False, sidecar=lock)["studio_sharing_violation"] == "32"
    reopened, token = owner.acquire_lock(target)
    assert reopened == lock and lock.is_file()
    owner.release_lock(reopened, token)
