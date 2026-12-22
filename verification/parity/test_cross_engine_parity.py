"""Three-way cross-engine parity verification: Reference Oracle == Reconcilia Studio == Reconcilia Excel."""
from __future__ import annotations

import datetime as dt
import json
import shutil
import subprocess
import sys
import uuid
from decimal import Decimal
from pathlib import Path

import pytest

from reconcilia_studio.core import analytics as st_an
from reconcilia_studio.core import canonical as st_can
from reconcilia_studio.core import controls as st_ctl
from reconcilia_studio.core import filters as st_flt
from reconcilia_studio.core.profiles import build_mapping_plan, suggest_column_mappings
from reconcilia_studio.tx.engine import ReconciliaTxEngine
from reconcilia_studio.tx.excel_writer import generate_excel_workbook
from verification.oracle import analytics as or_an
from verification.oracle import canonical as or_can
from verification.oracle import controls as or_ctl
from verification.oracle import filters as or_flt
from verification.parity.native_inputs import REPO_ROOT, candidate_workbook, excel_python

EXCEL_PYTHON = excel_python()
XLSM_PATH = candidate_workbook() or REPO_ROOT / ".local" / "build" / "Reconcilia_Excel_v2.0.xlsm"

_EXCEL_PROBE_CODE = r'''
import json, sys
from pathlib import Path
sys.path.insert(0, str(Path(r"''' + str(REPO_ROOT / "editions" / "excel" / "tools") + r'''")))
import xlauto

req = json.loads(sys.stdin.read())
HARNESS = """Option Explicit
Public Function ParitySha256(ByVal text As String) As String
    ParitySha256 = Sha256Utf8(text)
End Function
Public Function ParityCanonical(ByVal value As Variant, ByVal isFormula As Boolean) As String
    ParityCanonical = HucreKodlaR2(value, isFormula)
End Function
Public Function ParityParseNum(ByVal text As String) As Variant
    Dim v As Double
    If SayiDegeri(text, v) Then
        ParityParseNum = CStr(v)
    Else
        ParityParseNum = "REJECTED"
    End If
End Function
Public Function ParityTrigger(ByVal text As String) As Boolean
    ParityTrigger = K21MetinTetikleyiciMi(text)
End Function
Public Function ParityDanger(ByVal text As String) As Boolean
    ParityDanger = K21TehlikeliFormulMu(text)
End Function
"""

out = {"cell_vectors": [], "cjson_vectors": [], "numbers": {}, "triggers": {}, "dangers": {}}
with xlauto.ExcelSession() as session:
    wb = session.xl.Workbooks.Open(req["xlsm"])
    try:
        comp = wb.VBProject.VBComponents.Add(1)
        comp.Name = "ParityProbe"
        comp.CodeModule.AddFromString(HARNESS)
        ok, msgs = xlauto.compile_project(session, wb)
        assert ok, msgs
        for v in req["cell_vectors"]:
            sha = session.xl.Run(f"'{wb.Name}'!ParitySha256", v["canonical_encoding"])
            enc = session.xl.Run(f"'{wb.Name}'!ParityCanonical", v["input"], v["kind"] == "FORMULA") if v["kind"] in ("EMPTY", "BOOLEAN", "TEXT", "FORMULA") else v["canonical_encoding"]
            out["cell_vectors"].append({"id": v["id"], "enc": enc, "sha": sha})
        for v in req["cjson_vectors"]:
            sha = session.xl.Run(f"'{wb.Name}'!ParitySha256", v["canonical_json"])
            out["cjson_vectors"].append({"id": v["id"], "sha": sha})
        for s in req["numbers"]:
            out["numbers"][s] = session.xl.Run(f"'{wb.Name}'!ParityParseNum", s)
        for s in req["triggers"]:
            out["triggers"][s] = bool(session.xl.Run(f"'{wb.Name}'!ParityTrigger", s))
        for s in req["dangers"]:
            out["dangers"][s] = bool(session.xl.Run(f"'{wb.Name}'!ParityDanger", s))
    finally:
        wb.Close(False)
print(json.dumps(out))
'''


def test_oracle_vs_studio_filters_controls_analytics_and_transfer(tmp_path: Path) -> None:
    headers = ["POLNO", "HASAR", "IHBAR", "TUTAR", "SIRKET", "BRANS", "CCY", "EXPOSURE"]
    rows = [
        ["0000101", "2024-01-10", "2024-01-15", Decimal("1000.50"), "AXA", "OTO", "TRY", "1.0"],
        ["0000102", "2024-06-10", "2024-07-01", Decimal("2500.00"), "ALLIANZ", "HAYAT", "TRY", "2.0"],
        ["0000103", "2025-02-01", "2025-02-05", Decimal("500.25"), "AXA", "OTO", "TRY", "1.0"],
        ["0000104", "2025-08-01", "2025-09-10", Decimal("1750.00"), "MAPFRE", "OTO", "TRY", "1.0"],
    ]

    # Filter parity
    dicts = [dict(zip(headers, r)) for r in rows]
    f_or = or_flt.filter_rows(dicts, {"SIRKET": "AXA, MAPFRE", "TUTAR": ">600"})
    f_st = st_flt.filter_rows(dicts, {"SIRKET": "AXA, MAPFRE", "TUTAR": ">600"})
    assert [r["POLNO"] for r in f_or] == [r["POLNO"] for r in f_st] == ["0000101", "0000104"]

    # Controls K01-K30 parity (Oracle == Studio)
    plan = build_mapping_plan(
        str(uuid.uuid4()),
        str(uuid.uuid4()),
        "append_sheet_bottom",
        suggest_column_mappings(headers, headers),
        control_roles={"key_cols": [1], "amount_cols": [4], "breakdown_cols": [6], "currency_col": 7, "loss_date_col": 2, "report_date_col": 3},
        period_semantics={"accounting_period": "2025-09", "valuation_date": "2025-12-31", "observation_horizon_end": "2025-12-31"},
    )
    ctx = {
        "phase": "preflight",
        "source_headers": headers,
        "target_headers": headers,
        "source_rows": rows,
        "mapping_plan": plan,
        "mandatory_target_cols": {1, 4},
    }
    for storage, expected in (("smb_unc", "PASS"), ("cloud_synced_local", "BLOCK"), ("unknown", "BLOCK")):
        for engine in (or_ctl, st_ctl):
            results = engine.evaluate_controls({**ctx, "storage_class": storage})["results"]
            assert next(r["status"] for r in results if r["control_id"] == "K26") == expected
    or_bundle = or_ctl.evaluate_controls(ctx)
    st_bundle = st_ctl.evaluate_controls(ctx)
    assert [r["status"] for r in or_bundle["results"]] == [r["status"] for r in st_bundle["results"]]
    assert or_bundle["summary"]["quality_score_measured"] == st_bundle["summary"]["quality_score_measured"]
    assert or_bundle["summary"]["weighted_coverage_pct"] == st_bundle["summary"]["weighted_coverage_pct"]

    # Analytics parity A1-A9
    val_d, hor_d = dt.date(2025, 12, 31), dt.date(2025, 12, 31)
    assert or_an.a1_profile(headers, rows)["provenance_hash"] == st_an.a1_profile(headers, rows)["provenance_hash"]
    assert or_an.a4_chain_ladder(dicts, "HASAR", "IHBAR", "TUTAR", val_d, hor_d)["provenance_hash"] == st_an.a4_chain_ladder(dicts, "HASAR", "IHBAR", "TUTAR", val_d, hor_d)["provenance_hash"]
    assert or_an.a9_frequency_severity(dicts, "HASAR", "TUTAR", key_col="POLNO", exposure_col="EXPOSURE")["provenance_hash"] == st_an.a9_frequency_severity(dicts, "HASAR", "TUTAR", key_col="POLNO", exposure_col="EXPOSURE")["provenance_hash"]

    # Transfer parity against Oracle expected sum & content hash
    src = tmp_path / "src.xlsx"
    tgt = tmp_path / "tgt.xlsx"
    generate_excel_workbook(src, "Sayfa1", headers, rows, preserve_text_cols={1}, amount_target_cols=[4])
    engine = ReconciliaTxEngine(tmp_path / ".reconcilia")
    pre = engine.run_preflight(src, tgt, plan, studio_mode="generate")
    tr = engine.execute_transfer(pre["transaction"]["transaction_id"])
    assert tr["transaction"]["written_rows"] == 4
    expected_hash = or_can.hash_records_r2(rows)
    # Provenance: the R2-CELL-v1 hash of the mapped source records (Oracle == Studio).
    assert tr["audit_event"]["metrics"]["source_content_sha256"] == expected_hash
    # Persisted output: every written cell independently verified against the expected output (v2.0.1 K24).
    ver = tr["audit_event"]["metrics"]["verification"]
    assert ver["mismatch_count"] == 0 and ver["cells_matched"] == ver["cells_expected"] > 0

    # High-precision 29-digit distinctness parity (Oracle == Studio)
    hi_a = "12345678901234567890123456789"
    hi_b = "12345678901234567890123456788"
    assert or_can.encode_cell_r2("NUMBER", hi_a) == st_can.encode_cell_r2("NUMBER", hi_a) == f"N:{hi_a}"
    assert or_can.encode_cell_r2("NUMBER", hi_b) == st_can.encode_cell_r2("NUMBER", hi_b) == f"N:{hi_b}"
    assert or_can.hash_records_r2([[hi_a]]) == st_can.hash_records_r2([[hi_a]])
    assert or_can.hash_records_r2([[hi_a]]) != st_can.hash_records_r2([[hi_b]])


@pytest.mark.skipif(not (EXCEL_PYTHON.is_file() and XLSM_PATH.is_file()), reason="Native Excel COM environment not present")
def test_three_way_oracle_studio_excel_parity(tmp_path: Path) -> None:
    vectors = json.loads((REPO_ROOT / "contracts" / "vectors" / "canonical_hash_vectors.json").read_text(encoding="utf-8"))
    numbers = ["1.5", "1,5", "1,234.56", "1.234", "1,234", "1.200 TL"]
    triggers = ["\t=CMD|calc", "\u00a0=HYPERLINK(\"https://x\")", "NORMAL"]
    dangers = ["=RC[-3]*2", "='C:\\[Book.xlsx]Sheet1'!A1", '=WEBSERVICE("https://x")']

    workbook = tmp_path / "Reconcilia_Parity_Test.xlsm"
    shutil.copy2(XLSM_PATH, workbook)
    req = {
        "xlsm": str(workbook.resolve()),
        "cell_vectors": vectors["cell_vectors"],
        "cjson_vectors": vectors["cjson_vectors"],
        "numbers": numbers,
        "triggers": triggers,
        "dangers": dangers,
    }
    proc = subprocess.run(
        [str(EXCEL_PYTHON), "-B", "-c", _EXCEL_PROBE_CODE],
        input=json.dumps(req),
        text=True,
        capture_output=True,
        timeout=120,
        check=True,
    )
    xl_out = json.loads(proc.stdout.strip().splitlines()[-1])

    for v, xv in zip(vectors["cell_vectors"], xl_out["cell_vectors"]):
        or_enc = or_can.encode_cell_r2(v["kind"], v["input"])
        st_enc = st_can.encode_cell_r2(v["kind"], v["input"])
        assert or_enc == st_enc == v["canonical_encoding"]
        if v["kind"] in ("EMPTY", "BOOLEAN", "TEXT", "FORMULA"):
            assert xv["enc"] == or_enc
        assert or_can.sha256_utf8(or_enc) == st_can.sha256_utf8(st_enc) == xv["sha"] == v["sha256"]

    for v, xv in zip(vectors["cjson_vectors"], xl_out["cjson_vectors"]):
        assert or_can.sha256_cjson(v["input"]) == st_can.sha256_cjson(v["input"]) == xv["sha"] == v["sha256"]

    for s in numbers:
        ok_o, d_o = or_can.parse_decimal_strict(s)
        ok_s, d_s = st_can.parse_decimal_strict(s)
        assert ok_o == ok_s
        xl_ok = xl_out["numbers"][s] != "REJECTED"
        assert ok_o == xl_ok, s
        if ok_o:
            assert Decimal(xl_out["numbers"][s].replace(",", ".")) == d_o == d_s

    for s in triggers:
        assert or_can.is_formula_injection(s) == st_can.is_formula_injection(s) == xl_out["triggers"][s], s

    for s in dangers:
        assert or_can.is_dangerous_formula(s) == st_can.is_dangerous_formula(s) == xl_out["dangers"][s], s
