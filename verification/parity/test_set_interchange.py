"""UX-05 Cross-Edition Transfer Set Interchange Verification (Excel COM <-> Studio .rset.json v2)."""
from __future__ import annotations

import json
import shutil
import subprocess
import sys
from pathlib import Path

import pytest

from reconcilia_studio.core.profiles import ProfileStore
from reconcilia_studio.core.sets import (
    SetConflictError,
    SetValidationError,
    TransferSetManager,
    _upgrade_legacy_control_set,
    check_set_compatibility,
    make_transfer_set,
)
from verification.parity.native_inputs import REPO_ROOT, candidate_workbook, excel_python

EXCEL_PYTHON = excel_python()
RC3_XLSM = REPO_ROOT / ".local" / "build" / "Reconcilia_Excel_v2.0_RC3.xlsm"
FALLBACK_XLSM = REPO_ROOT / ".local" / "build" / "Reconcilia_Excel_v2.0.xlsm"


def _xlsm_path() -> Path:
    return candidate_workbook() or (RC3_XLSM if RC3_XLSM.is_file() else FALLBACK_XLSM)


_COM_INTERCHANGE_SCRIPT = r'''
import json, sys
from pathlib import Path
sys.path.insert(0, str(Path(r"''' + str(REPO_ROOT / "editions" / "excel" / "tools") + r'''")))
import xlauto

req = json.loads(sys.stdin.read())
out = {}
with xlauto.ExcelSession() as session:
    wb = session.xl.Workbooks.Open(req["xlsm"])
    try:
        st = wb.Worksheets("Setler")
        prf = wb.Worksheets("Profiller")
        # Prepare a multi-panel set + profile inside Setler & Profiller for Scenarios 1, 9, 10
        wb.Application.Run(f"'{wb.Name}'!SayfaAc", prf)
        p_row = prf.Cells(prf.Rows.Count, 1).End(-4162).Row + 1
        prf.Cells(p_row, 1).Value = "AUTO_EXC_P1"
        prf.Cells(p_row, 2).Value = "POLNO"
        prf.Cells(p_row, 3).Value = "POLICE NO"
        prf.Cells(p_row, 6).Value = 1
        prf.Cells(p_row, 7).Value = "METIN"
        prf.Cells(p_row + 1, 1).Value = "AUTO_EXC_P1"
        prf.Cells(p_row + 1, 2).Value = "TUTAR"
        prf.Cells(p_row + 1, 3).Value = "TUTAR"
        prf.Cells(p_row + 1, 6).Value = 2
        prf.Cells(p_row + 1, 7).Value = "TUTAR"
        wb.Application.Run(f"'{wb.Name}'!SayfaKilitle", prf)

        wb.Application.Run(f"'{wb.Name}'!SayfaAc", st)
        s_row = st.Cells(st.Rows.Count, 1).End(-4162).Row + 1
        for p_idx, w_mode in ((1, "Sutunun kendi sonu"), (2, "Sayfanin en alti")):
            r = s_row + p_idx - 1
            st.Cells(r, 1).Value = "EXCEL_MP_SET"
            st.Cells(r, 2).Value = p_idx
            st.Cells(r, 3).Value = "C:\\Temp\\Ana_Master.xlsx"
            st.Cells(r, 4).Value = "Ana"
            st.Cells(r, 5).Value = "AUTO_EXC_P1"
            st.Cells(r, 8).Value = "TUTAR"
            st.Cells(r, 9).Value = "HASAR"
            st.Cells(r, 10).Value = "IHBAR"
            st.Cells(r, 11).Value = w_mode
            st.Cells(r, 12).Value = "RAPOR_DONEMI\tEYLUL 2026"
            st.Cells(r, 13).Value = "POLNO"
            st.Cells(r, 15).Value = "2026-09-30"
            st.Cells(r, 16).Value = 2
        wb.Application.Run(f"'{wb.Name}'!SayfaKilitle", st)

        # Scenario 1 & 9 & 10: Export multi-panel & unsupported-rule Excel set to .rset.json
        out["export_res"] = wb.Application.Run(
            f"'{wb.Name}'!SetDisaAktar", req["excel_export_path"], "EXCEL_MP_SET"
        )

        # Scenario 2: Seed OKIZ|1 fingerprint then import valid Studio .rset.json -> clears OKIZ|1 (Scenario 14)
        wb.Application.Run(f"'{wb.Name}'!BellekYaz", "OKIZ|1", "STALE_HASH_123")
        out["import_studio_ok"] = wb.Application.Run(
            f"'{wb.Name}'!SetIceAktar", req["studio_export_path"], "error"
        )
        # Re-read Bellek OKIZ|1 and check Setler / Profiller
        out["okiz_after_import"] = str(wb.Application.Run(f"'{wb.Name}'!BellekOku", "OKIZ|1") or "")
        # Also test conflict handling (duplicate name)
        out["import_dup_error"] = wb.Application.Run(
            f"'{wb.Name}'!SetIceAktar", req["studio_export_path"], "error"
        )
        out["import_dup_rename"] = wb.Application.Run(
            f"'{wb.Name}'!SetIceAktar", req["studio_export_path"], "rename"
        )
        out["import_dup_overwrite"] = wb.Application.Run(
            f"'{wb.Name}'!SetIceAktar", req["studio_export_path"], "overwrite"
        )
        # Scenarios 6, 7, 8: Negative imports into Excel COM
        out["import_bad_ver"] = wb.Application.Run(
            f"'{wb.Name}'!SetIceAktar", req["bad_ver_path"], "error"
        )
        out["import_malformed"] = wb.Application.Run(
            f"'{wb.Name}'!SetIceAktar", req["malformed_path"], "error"
        )
        out["import_secret"] = wb.Application.Run(
            f"'{wb.Name}'!SetIceAktar", req["secret_path"], "error"
        )

        # Verify Setler rows written for STUDIO_EXPORTED and version bumped on overwrite
        versions = []
        target_sheets = []
        last_s = st.Cells(st.Rows.Count, 1).End(-4162).Row
        for rr in range(2, last_s + 1):
            nm = str(st.Cells(rr, 1).Value or "")
            if nm == "STUDIO_EXPORTED":
                versions.append(int(st.Cells(rr, 16).Value or 0))
                target_sheets.append(str(st.Cells(rr, 4).Value or ""))
        out["studio_imported_versions"] = versions
        out["studio_imported_sheets"] = target_sheets

        # Verify Profiller rows restored
        mapped_pairs = []
        last_p = prf.Cells(prf.Rows.Count, 1).End(-4162).Row
        for rr in range(2, last_p + 1):
            if str(prf.Cells(rr, 1).Value or "") == "STUDIO_P1":
                mapped_pairs.append((str(prf.Cells(rr, 2).Value), str(prf.Cells(rr, 3).Value)))
        out["studio_profile_pairs"] = mapped_pairs
    finally:
        wb.Close(SaveChanges=False)

print(json.dumps(out))
'''


@pytest.mark.skipif(not EXCEL_PYTHON.is_file() or not _xlsm_path().is_file(), reason="Excel COM or built .xlsm unavailable")
def test_set_interchange_14_scenarios(tmp_path: Path) -> None:
    wb_copy = tmp_path / "Reconcilia_Interchange_Test.xlsm"
    shutil.copy2(_xlsm_path(), wb_copy)

    excel_export_path = tmp_path / "from_excel.rset.json"
    studio_export_path = tmp_path / "from_studio.rset.json"
    bad_ver_path = tmp_path / "bad_ver.rset.json"
    malformed_path = tmp_path / "malformed.rset.json"
    secret_path = tmp_path / "secret.rset.json"

    mgr = TransferSetManager(ProfileStore(tmp_path / "studio_sets.sqlite3"))

    # Studio multi-panel export fixture (Scenario 2, 10, 13)
    studio_set = make_transfer_set(
        "STUDIO_EXPORTED",
        [
            {
                "panel_index": 1,
                "profile_name": "STUDIO_P1",
                "write_mode": "append_sheet_bottom",
                "target_sheet": "Ana",
                "optional_paths_metadata": {"target_name": "Master.xlsx"},
                "column_mappings": [
                    {"source_header": "POLNO", "target_header": "POLICE NO", "transfer_mode": "value", "preserve_text_code": True},
                    {"source_header": "TUTAR", "target_header": "TUTAR", "transfer_mode": "formula", "preserve_text_code": False},
                ],
                "constants": [{"target_header": "__K7_TOLERANS__", "value": "0.005"}],
                "filters": [{"column_name_or_index": "SIRKET", "expression": "AXA"}],
                "period_semantics": {"accounting_period": "2026-09"},
            }
        ],
        version=1,
        source_edition="studio",
    )
    mgr.save_set(studio_set)
    mgr.export_set_file("STUDIO_EXPORTED", studio_export_path)

    # Negative fixtures (Scenarios 6, 7, 8)
    bad_ver = dict(studio_set)
    bad_ver["schema_version"] = "99.0.0"
    bad_ver_path.write_text(json.dumps(bad_ver), encoding="utf-8")
    malformed_path.write_text("{not valid json", encoding="utf-8")
    bad_secret = dict(studio_set)
    bad_secret["api_token"] = "SHOULD_NEVER_BE_STORED"
    secret_path.write_text(json.dumps(bad_secret), encoding="utf-8")

    # Also test Studio rejections directly (Scenarios 5, 6, 7, 8)
    with pytest.raises(SetValidationError):
        mgr.import_set_file(bad_ver_path)
    with pytest.raises(SetValidationError):
        mgr.import_set_file(malformed_path)
    with pytest.raises(SetValidationError):
        mgr.import_set_file(secret_path)
    with pytest.raises(SetConflictError):
        mgr.import_set_file(studio_export_path, conflict_mode="error")

    # Run Excel COM side of interchange
    req = {
        "xlsm": str(wb_copy),
        "excel_export_path": str(excel_export_path),
        "studio_export_path": str(studio_export_path),
        "bad_ver_path": str(bad_ver_path),
        "malformed_path": str(malformed_path),
        "secret_path": str(secret_path),
    }
    proc = subprocess.run(
        [str(EXCEL_PYTHON), "-B", "-c", _COM_INTERCHANGE_SCRIPT],
        input=json.dumps(req),
        text=True,
        capture_output=True,
        timeout=120,
    )
    assert proc.returncode == 0, proc.stderr or proc.stdout
    res = json.loads(proc.stdout.strip().splitlines()[-1])

    # Verify Excel export -> Studio import & round-trip (Scenarios 1, 3, 9, 10)
    assert Path(res["export_res"]).is_file()
    imported_excel = mgr.import_set_file(excel_export_path, conflict_mode="error")
    assert imported_excel["set_name"] == "EXCEL_MP_SET"
    assert len(imported_excel["panels"]) == 2
    assert any(u["rule_type"] == "excel_column_tail_mode" for u in imported_excel["unsupported_rules"])
    # Round-trip export from Studio preserves unsupported_rules explicitly (Scenario 9)
    rt_path = tmp_path / "roundtrip.rset.json"
    mgr.export_set_file("EXCEL_MP_SET", rt_path)
    rt_raw = json.loads(rt_path.read_text(encoding="utf-8"))
    assert any(u["rule_type"] == "excel_column_tail_mode" for u in rt_raw["unsupported_rules"])

    # Verify Excel import of Studio set + conflict rules + stale approval invalidation (Scenarios 2, 5, 6, 7, 8, 14)
    assert res["import_studio_ok"] == "OK:STUDIO_EXPORTED"
    assert res["okiz_after_import"] == ""
    assert res["import_dup_error"].startswith("CAKISMA:")
    assert res["import_dup_rename"].startswith("OK:STUDIO_EXPORTED_IMP")
    assert res["import_dup_overwrite"] == "OK:STUDIO_EXPORTED"
    assert res["studio_imported_versions"] == [2]
    assert res["studio_imported_sheets"] == ["Ana"]
    assert ["POLNO", "POLICE NO"] in res["studio_profile_pairs"]
    assert ["TUTAR", "TUTAR"] in res["studio_profile_pairs"]
    assert res["import_bad_ver"].startswith("HATA:")
    assert res["import_malformed"].startswith("HATA:")
    assert res["import_secret"].startswith("HATA:")

    # Scenario 4: Legacy v1.1 / v2.0 control_set upgrade
    upgraded = _upgrade_legacy_control_set(
        "LEGACY_SET",
        {
            "target_sheet": "Ana",
            "profile_name": "P_OLD",
            "column_mappings": [{"source_header": "POLNO", "target_header": "POLICE NO"}],
        },
    )
    assert upgraded["schema_version"] == "2.0.0"

    # Scenarios 11 & 12: Missing mappings / schema drift & invalid target binding / unsupported write_mode
    compat_warn = check_set_compatibility(imported_excel, source_headers=["UNRELATED_COL"], target_headers=["OTHER_COL"], panel_index=1)
    assert compat_warn["compatible_clean"] is False
    assert compat_warn["missing_source_headers"]
    assert compat_warn["missing_target_headers"]
    assert compat_warn["warnings"]

    with pytest.raises(SetValidationError):
        make_transfer_set("BAD_WRITE_MODE", [{"panel_index": 1, "write_mode": "drop_database", "target_sheet": "Ana"}])
