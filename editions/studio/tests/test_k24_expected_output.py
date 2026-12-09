"""v2.0.1: K24 verifies the approved expected output cell by cell against an independent raw read-back.

Legitimate representations pass; genuine unintended changes (changed cell, constant, row order, extra or
missing rows, type/precision corruption, changed untouched content) block and are rolled back with located
evidence. Source workbooks are produced independently with openpyxl (not Reconcilia's writer).
"""
from __future__ import annotations

import datetime as dt
import zipfile
from decimal import Decimal
from pathlib import Path

import openpyxl
import pytest

from reconcilia_studio.core.profiles import build_mapping_plan, header_is_identifier, suggest_column_mappings
from reconcilia_studio.tx import engine as engine_mod
from reconcilia_studio.tx import excel_writer
from reconcilia_studio.tx.engine import ReconciliaTxEngine, TransferFailedError, error_kind
from reconcilia_studio.tx.output_model import (
    OutputColumn,
    PlannedCell,
    RepresentationError,
    plan_cell,
    read_sheet_cells,
)

UUID_A = "11111111-1111-4111-8111-111111111111"
UUID_B = "22222222-2222-4222-8222-222222222222"


def _patch_xml_number(path: Path, old: str, new: str) -> None:
    """Hand-edit the OOXML (independent producer) to hold a 17-significant-digit double as Excel writes it."""
    with zipfile.ZipFile(path) as zin:
        items = [(i, zin.read(i.filename)) for i in zin.infolist()]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for info, data in items:
            if info.filename.startswith("xl/worksheets/sheet"):
                data = data.replace(f"<v>{old}</v>".encode(), f"<v>{new}</v>".encode())
            zout.writestr(info, data)


def _book(path: Path, headers, rows, sheet="Veri", fmt=None) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet
    ws.append(headers)
    for r in rows:
        ws.append(r)
    for col, code in (fmt or {}).items():
        for r in range(2, len(rows) + 2):
            ws.cell(row=r, column=col).number_format = code
    wb.save(path)
    if any(isinstance(v, float) and v == 0.1 + 0.2 for r in rows for v in r):
        _patch_xml_number(path, "0.3", "0.30000000000000004")
    return path


def _plan(src_h, tgt_h, roles=None, constants=None, expected=None):
    maps = suggest_column_mappings(src_h, tgt_h)
    for m in maps:
        m["approval_state"] = "approved_manual"
        if expected and m["source_header_normalized"] in expected:
            m["expected_data_type"] = expected[m["source_header_normalized"]]
    return build_mapping_plan(UUID_A, UUID_B, "append_sheet_bottom", maps, constant_assignments=constants or [],
                              control_roles=roles or {}, period_semantics={"accounting_period": "2026-09"})


def _run(tmp: Path, headers, rows, *, mode="generate", tgt_headers=None, tgt_rows=None, roles=None, constants=None,
         expected=None):
    eng = ReconciliaTxEngine(tmp / ".ws")
    src = _book(tmp / "src.xlsx", headers, rows)
    tgt = tmp / "out.xlsx"
    th = tgt_headers or headers
    if mode == "preserve_update":
        _book(tgt, th, tgt_rows or [], sheet="Ana")
    plan = _plan(headers, th, roles, constants, expected)
    pre = eng.run_preflight(src, tgt, plan, studio_mode=mode, target_sheet="Ana")
    return eng, pre, tgt


def _transfer(eng, pre):
    warns = [{"control_id": c, "justification": "synthetic test"} for c in (pre["manifest"] or {}).get("warn_evidence", {})]
    return eng.execute_transfer(pre["transaction"]["transaction_id"], overridden_warnings=warns)


# ------------------------------------------------------------------------------------- reported incident
def test_reported_k24_false_rejection_classes_now_verify(tmp_path: Path) -> None:
    headers = ["PARTNER_NO", "PAID_AMOUNT", "NOTE", "WHEN"]
    rows = [[101, 10.5, "-", dt.date(2026, 1, 2)], [102, 0.1 + 0.2, "+90 555 000", dt.datetime(2026, 1, 3, 4, 5, 6, 789000)],
            [103, -0.0, "@SUM(A1)", None]]
    eng, pre, tgt = _run(tmp_path, headers, rows, roles={"amount_cols": [2]})
    assert pre["manifest"], pre["evaluation"]["summary"]
    res = _transfer(eng, pre)
    tx = res["transaction"]
    assert tx["state"] == "COMMITTED_VERIFIED"
    assert tx["verification"]["mismatch_count"] == 0 and tx["verification"]["cells_matched"] == 12
    # Independent check of persisted values and kinds (openpyxl, not the product reader).
    ws = openpyxl.load_workbook(tgt)["Ana"]
    assert ws["A2"].value == 101 and isinstance(ws["A2"].value, int)       # number stays a number
    assert ws["B3"].value == 0.1 + 0.2                                      # 17th digit kept
    assert ws["C2"].value == "-" and ws["C4"].value == "@SUM(A1)" and ws["C4"].data_type == "s"  # literal text, unchanged
    assert ws["C4"].quotePrefix                                             # protected against re-evaluation
    assert ws["D3"].value == dt.datetime(2026, 1, 3, 4, 5, 6, 789000)


def test_header_identifier_heuristic_is_token_based() -> None:
    assert header_is_identifier("PARTNER_NO") and header_is_identifier("Police No") and header_is_identifier("PolicyNo")
    assert not header_is_identifier("PAID_AMOUNT") and not header_is_identifier("PROVIDER")


# ------------------------------------------------------------------------------------- representation
def test_unrepresentable_values_block_at_preflight_with_text_resolution(tmp_path: Path) -> None:
    col = OutputColumn(0, 1, 1, "ID", "mapped")
    with pytest.raises(RepresentationError):
        plan_cell(12345678901234567, col)
    with pytest.raises(RepresentationError):
        plan_cell(Decimal("12345678901234.567"), col)
    text_col = OutputColumn(0, 1, 1, "ID", "mapped", text=True)
    assert plan_cell(12345678901234567, text_col) == PlannedCell("T", "12345678901234567")
    assert plan_cell(101.0, text_col) == PlannedCell("T", "101")
    assert plan_cell("", col).kind == "E"
    # In the engine: K05 blocks before any write, then an explicit Text interpretation resolves it.
    eng, pre, _ = _run(tmp_path, ["KEY", "BIG"], [["a", "x"]])
    from reconcilia_studio.tx.output_model import build_expected_output, build_output_plan
    plan = pre["transaction"]["plan"]
    out = build_output_plan(plan, "generate", ["KEY", "BIG"])
    _, issues, total = build_expected_output(out, [["a", Decimal("1234567890123456789")]], [2])
    assert total == 1 and issues[0].code == "NUMBER_PRECISION" and issues[0].source_row == 2


def test_explicit_text_interpretation_writes_and_verifies_text(tmp_path: Path) -> None:
    eng, pre, tgt = _run(tmp_path, ["KEY", "ACENTE"], [["a", 501], ["b", 502]], expected={"ACENTE": "text"})
    res = _transfer(eng, pre)
    assert res["transaction"]["state"] == "COMMITTED_VERIFIED"
    ws = openpyxl.load_workbook(tgt)["Ana"]
    assert ws["B2"].value == "501" and ws["B2"].data_type == "s"


# ------------------------------------------------------------------------------------- corruption detection
def _corrupting_append(mutator):
    orig = excel_writer._build_append_rows_xml

    def patched(start_row, expected, style_ids, date1904):
        return mutator(orig(start_row, expected, style_ids, date1904), start_row, expected)
    return patched


@pytest.mark.parametrize("label,mutate", [
    ("changed_cell", lambda b, s, e: b.replace(b"<v>2</v>", b"<v>3</v>", 1)),
    ("changed_constant", lambda b, s, e: b.replace(b"KONST", b"KONSX", 1)),
    ("swapped_rows", lambda b, s, e: b.replace(f'<row r="{s}">'.encode(), b'<row r="TMP">').replace(
        f'<row r="{s + 1}">'.encode(), f'<row r="{s}">'.encode()).replace(b'<row r="TMP">', f'<row r="{s + 1}">'.encode())
        .replace(f'r="A{s}"'.encode(), b'r="AX"').replace(f'r="A{s + 1}"'.encode(), f'r="A{s}"'.encode()).replace(b'r="AX"', f'r="A{s + 1}"'.encode())
        .replace(f'r="B{s}"'.encode(), b'r="BX"').replace(f'r="B{s + 1}"'.encode(), f'r="B{s}"'.encode()).replace(b'r="BX"', f'r="B{s + 1}"'.encode())
        .replace(f'r="C{s}"'.encode(), b'r="CX"').replace(f'r="C{s + 1}"'.encode(), f'r="C{s}"'.encode()).replace(b'r="CX"', f'r="C{s + 1}"'.encode())),
    ("extra_row", lambda b, s, e: b + f'<row r="{s + len(e.rows)}"><c r="A{s + len(e.rows)}"><v>9</v></c></row>'.encode()),
    ("missing_row", lambda b, s, e: b[: b.rfind(b"<row ")]),
    ("number_to_text", lambda b, s, e: b.replace(b'<c r="B%d"><v>2</v></c>' % (s + 1), b'<c r="B%d" t="inlineStr"><is><t>2</t></is></c>' % (s + 1))),
    ("precision_loss", lambda b, s, e: b.replace(b"0.30000000000000004", b"0.3")),
])
def test_genuine_corruption_blocks_and_rolls_back(tmp_path: Path, monkeypatch, label, mutate) -> None:
    rows = [["a", 1], ["b", 2], ["c", 0.1 + 0.2]]
    consts = [{"target_col_index": 3, "target_header": "K", "canonical_value": "KONST"}]
    eng, pre, tgt = _run(tmp_path, ["KEY", "V"], rows, mode="preserve_update", tgt_rows=[["x", 0]], constants=consts)
    before = tgt.read_bytes()
    monkeypatch.setattr(excel_writer, "_build_append_rows_xml", _corrupting_append(mutate))
    with pytest.raises(TransferFailedError) as ei:
        _transfer(eng, pre)
    assert ei.value.outcome == "ROLLED_BACK_VERIFIED" and ei.value.cause_kind == "verification_failed", label
    assert error_kind(ei.value) == "transfer_failed"
    assert tgt.read_bytes() == before, label  # target restored byte-for-byte
    tx = eng.get_transaction(pre["transaction"]["transaction_id"])
    assert tx["state"] == "ROLLED_BACK_VERIFIED" and tx["written_rows"] == 0
    f = tx["failure"]
    assert f["outcome"] == "ROLLED_BACK_VERIFIED" and f["target_restored"] and f["controls"].get("K24") == "BLOCK", (label, f)
    assert f["mismatch_count"] >= 1 and f["mismatches"], label
    assert tx["report"]["failed"] and tx["report"]["rows"]["written"] == 0
    # Journal is consistent with the ledger outcome.
    import sqlite3
    with sqlite3.connect(eng.db_path) as conn:
        assert conn.execute("SELECT state FROM recovery_journals WHERE transaction_id = ?",
                            (tx["transaction_id"],)).fetchone()[0] == "ROLLED_BACK_VERIFIED"


def test_mismatch_evidence_locates_the_exact_cell(tmp_path: Path, monkeypatch) -> None:
    eng, pre, tgt = _run(tmp_path, ["KEY", "V"], [["a", 1], ["b", 2]], mode="preserve_update", tgt_rows=[["x", 0]])
    monkeypatch.setattr(excel_writer, "_build_append_rows_xml",
                        _corrupting_append(lambda b, s, e: b.replace(b"<v>2</v>", b"<v>7</v>", 1)))
    with pytest.raises(TransferFailedError):
        _transfer(eng, pre)
    m = eng.get_transaction(pre["transaction"]["transaction_id"])["failure"]["mismatches"][0]
    assert m["cell"] == "B4" and m["source_row"] == 3 and m["category"] == "numeric_value_changed"
    assert "expected_preview" not in m  # values are not part of the exportable evidence


def test_failed_attempt_then_corrected_explicit_attempt_succeeds(tmp_path: Path, monkeypatch) -> None:
    eng, pre, tgt = _run(tmp_path, ["KEY", "V"], [["a", 1], ["b", 2]], mode="preserve_update", tgt_rows=[["x", 0]])
    with monkeypatch.context() as mp:
        mp.setattr(excel_writer, "_build_append_rows_xml", _corrupting_append(lambda b, s, e: b.replace(b"<v>2</v>", b"<v>5</v>", 1)))
        with pytest.raises(TransferFailedError):
            _transfer(eng, pre)
    # The consumed approval cannot be reused, a new explicit preflight + approval succeeds.
    with pytest.raises(Exception) as stale:
        _transfer(eng, pre)
    assert error_kind(stale.value) == "approval_stale"
    eng2 = ReconciliaTxEngine(tmp_path / ".ws")  # restart: failed receipt survives
    assert eng2.get_transaction(pre["transaction"]["transaction_id"])["failure"]["outcome"] == "ROLLED_BACK_VERIFIED"
    plan = pre["transaction"]["plan"]
    pre2 = eng2.run_preflight(tmp_path / "src.xlsx", tgt, plan, studio_mode="preserve_update", target_sheet="Ana")
    assert _transfer(eng2, pre2)["transaction"]["state"] == "COMMITTED_VERIFIED"
    ws = openpyxl.load_workbook(tgt)["Ana"]
    assert [ws.cell(row=r, column=2).value for r in range(2, 5)] == [0, 1, 2]


# ------------------------------------------------------------------------------------- roles & counts
def test_reordered_sparse_mapping_with_constant_reconciles_independently(tmp_path: Path) -> None:
    headers = ["KEY", "SKIP", "TUTAR", "BRANS"]
    rows = [["a", "z", Decimal("10.25"), "OTO"], ["b", "z", Decimal("5.00"), "HAYAT"], ["c", "z", Decimal("1.75"), "OTO"]]
    tgt_h = ["BRANS", "TUTAR", "KEY", "SABIT"]
    eng = ReconciliaTxEngine(tmp_path / ".ws")
    src = _book(tmp_path / "src.xlsx", headers, rows)
    tgt = _book(tmp_path / "out.xlsx", tgt_h, [["OTO", 100, "old", "x"]], sheet="Ana")
    maps = [m for m in suggest_column_mappings(headers, tgt_h)]
    for m in maps:
        m["approval_state"] = "approved_manual"
    plan = build_mapping_plan(UUID_A, UUID_B, "append_sheet_bottom", maps,
                              constant_assignments=[{"target_col_index": 4, "target_header": "SABIT", "canonical_value": "2026Q3"}],
                              control_roles={"amount_cols": [3], "breakdown_cols": [4]}, period_semantics={"accounting_period": "2026-09"})
    pre = eng.run_preflight(src, tgt, plan, studio_mode="preserve_update", target_sheet="Ana")
    assert pre["manifest"], [(r["control_id"], r["findings"]) for r in pre["evaluation"]["results"] if r["status"] in ("BLOCK", "ERROR")]
    res = _transfer(eng, pre)
    tx = res["transaction"]
    statuses = {r["control_id"]: r["status"] for r in res["post_controls"]["results"]}
    assert statuses["K07"] == statuses["K13"] == statuses["K24"] == "PASS"
    assert Decimal(tx["reconciliation"]["pre_totals"]["3"]) == Decimal("100")
    assert Decimal(tx["reconciliation"]["post_totals"]["3"]) == Decimal("117.00")
    ws = openpyxl.load_workbook(tgt)["Ana"]
    assert [ws.cell(row=3, column=c).value for c in range(1, 5)] == ["OTO", 10.25, "a", "2026Q3"]


def test_no_amount_role_still_reconciles_counts(tmp_path: Path) -> None:
    eng, pre, _ = _run(tmp_path, ["KEY", "V"], [["a", 1], ["b", 2]])
    k07 = next(r for r in pre["evaluation"]["results"] if r["control_id"] == "K07")
    assert k07["status"] == "PASS" and k07["metrics"]["financial"] == "not_configured"
    res = _transfer(eng, pre)
    post = {r["control_id"]: r for r in res["post_controls"]["results"]}
    assert post["K07"]["status"] == "PASS" and post["K07"]["metrics"]["written_row_count"] == 2
    assert post["K24"]["status"] == "PASS"


def test_unmapped_amount_role_blocks_at_preflight(tmp_path: Path) -> None:
    eng = ReconciliaTxEngine(tmp_path / ".ws")
    src = _book(tmp_path / "src.xlsx", ["KEY", "TUTAR"], [["a", 1]])
    maps = [m for m in suggest_column_mappings(["KEY", "TUTAR"], ["KEY", "TUTAR"]) if m["source_col_index"] == 1]
    plan = build_mapping_plan(UUID_A, UUID_B, "append_sheet_bottom", maps, control_roles={"amount_cols": [2]})
    pre = eng.run_preflight(src, tmp_path / "o.xlsx", plan, studio_mode="generate", target_sheet="Ana")
    k07 = next(r for r in pre["evaluation"]["results"] if r["control_id"] == "K07")
    assert k07["status"] == "BLOCK" and k07["findings"][0]["code"] == "K07_ROLE_UNMAPPED"


def test_generate_never_overwrites_existing_file(tmp_path: Path) -> None:
    eng = ReconciliaTxEngine(tmp_path / ".ws")
    src = _book(tmp_path / "src.xlsx", ["KEY"], [["a"]])
    existing = _book(tmp_path / "exists.xlsx", ["X"], [["keep"]])
    pre = eng.run_preflight(src, existing, _plan(["KEY"], ["KEY"]), studio_mode="generate", target_sheet="Ana")
    assert pre["manifest"] is None
    k01 = next(r for r in pre["evaluation"]["results"] if r["control_id"] == "K01")
    assert any(f["code"] == "K01_TARGET_EXISTS" for f in k01["findings"])


def test_duplicate_partner_headers_map_by_occurrence_in_update_mode(tmp_path: Path) -> None:
    headers = ["KEY", "partner", "V", "partner"]
    eng, pre, tgt = _run(tmp_path, headers, [["a", "first", 1, "second"]], mode="preserve_update", tgt_rows=[])
    assert _transfer(eng, pre)["transaction"]["state"] == "COMMITTED_VERIFIED"
    ws = openpyxl.load_workbook(tgt)["Ana"]
    assert ws["B2"].value == "first" and ws["D2"].value == "second"


def test_1904_target_dates_are_stored_in_the_target_epoch(tmp_path: Path) -> None:
    eng = ReconciliaTxEngine(tmp_path / ".ws")
    src = _book(tmp_path / "src.xlsx", ["KEY", "D"], [["a", dt.date(2026, 5, 1)]])
    wb = openpyxl.Workbook()
    wb.epoch = openpyxl.utils.datetime.CALENDAR_MAC_1904
    ws = wb.active
    ws.title = "Ana"
    ws.append(["KEY", "D"])
    tgt = tmp_path / "mac.xlsx"
    wb.save(tgt)
    pre = eng.run_preflight(src, tgt, _plan(["KEY", "D"], ["KEY", "D"]), studio_mode="preserve_update", target_sheet="Ana")
    assert _transfer(eng, pre)["transaction"]["state"] == "COMMITTED_VERIFIED"
    cells = read_sheet_cells(tgt, "Ana", 2, 2)
    assert cells.date1904 and cells.cells[2][2] == PlannedCell("D", dt.date(2026, 5, 1))
    assert openpyxl.load_workbook(tgt)["Ana"]["B2"].value.date() == dt.date(2026, 5, 1)
