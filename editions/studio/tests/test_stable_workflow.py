"""Stable 2.0.0 workflow guarantees: explicit preflight, real warning approval, evidence binding and reports.

All fixtures are synthetic and generated inside pytest's temporary directory.
"""
from __future__ import annotations

import datetime as dt
import json
import random
import sqlite3
from decimal import Decimal
from pathlib import Path

import openpyxl
import polars as pl
import pytest

from reconcilia_studio.core import canonical
from reconcilia_studio.core.controls import OVERRIDE_ELIGIBLE, PHASE_CONTROLS, build_evaluation_bundle, evaluate_controls
from reconcilia_studio.core.diagnostics import DiagnosticFinding
from reconcilia_studio.core.profiles import build_mapping_plan, suggest_column_mappings
from reconcilia_studio.core.readers import _safe_polars_column_values, read_dataset_bundle
from reconcilia_studio.core.reporting import format_report_csv, format_report_text, write_report_xlsx
from reconcilia_studio.tx import engine as engine_mod
from reconcilia_studio.tx.engine import (
    ReconciliaTxEngine,
    TransactionError,
    WarningAcknowledgementError,
    split_overrides,
)
from reconcilia_studio.tx.excel_writer import generate_excel_workbook

ROOT = Path(__file__).resolve().parents[3]
HEADERS = ["POLNO", "TUTAR", "BRANS", "CCY"]


def _source(path: Path, rows: list[list[object]] | None = None) -> Path:
    generate_excel_workbook(
        path, "Veri", HEADERS,
        rows or [["000201", Decimal("1000.00"), "OTO", "TRY"], ["000202", Decimal("2500.50"), "HAYAT", "TRY"],
                 ["000203", Decimal("7000000.00"), "OTO", "TRY"]],
        preserve_text_cols={1}, amount_target_cols=[2],
    )
    return path


def _plan(roles: dict | None = None, mappings: list | None = None) -> dict:
    return build_mapping_plan(
        "11111111-1111-4111-8111-111111111111", "22222222-2222-4222-8222-222222222222", "append_sheet_bottom",
        mappings or suggest_column_mappings(HEADERS, HEADERS),
        control_roles=roles or {"key_cols": [1], "amount_cols": [2], "currency_col": 4},
        period_semantics={"accounting_period": "2026-09"},
    )


def _warn_preflight(tmp_path: Path) -> tuple[ReconciliaTxEngine, dict, Path]:
    engine = ReconciliaTxEngine(tmp_path / ".reconcilia")
    src = _source(tmp_path / "src.xlsx")
    tgt = tmp_path / "out.xlsx"
    pre = engine.run_preflight(src, tgt, _plan(), studio_mode="generate")  # 7,000,000 >= K11 large-claim cutoff
    assert pre["transaction"]["state"] == "PREFLIGHT_WARN"
    assert [r["control_id"] for r in pre["evaluation"]["results"] if r["status"] == "WARN"] == ["K11"]
    return engine, pre, tgt


# ---------------------------------------------------------------- catalog
def test_phase_and_override_tables_mirror_contract_catalog() -> None:
    catalog = json.loads((ROOT / "contracts/catalog/controls_k01_k30.json").read_text(encoding="utf-8"))
    for phase, ids in PHASE_CONTROLS.items():
        assert ids == {c["control_id"] for c in catalog if phase in c["execution_phases"]}, phase
    assert OVERRIDE_ELIGIBLE == {c["control_id"] for c in catalog if c["override_eligible"]}


# ---------------------------------------------------------------- S03
def test_blocking_diagnostics_rebuild_a_schema_valid_bundle() -> None:
    jsonschema = pytest.importorskip("jsonschema")
    schema = json.loads((ROOT / "contracts/schemas/control_result.schema.json").read_text(encoding="utf-8"))
    ctx = {"phase": "preflight", "source_rows": [["1", "10.00"]], "source_headers": ["A", "B"], "target_headers": ["A", "B"],
           "mapping_plan": _plan({"amount_cols": [2]}, suggest_column_mappings(["A", "B"], ["A", "B"]))}
    bundle = evaluate_controls(ctx)
    before_k05 = next(r for r in bundle["results"] if r["control_id"] == "K05")
    finding = DiagnosticFinding(stage="data_validation", severity="blocking", category="ambiguous_date_column",
                                column_name="B", row_indices=[3], technical_detail="mixed column")
    rebuilt = ReconciliaTxEngine._apply_blocking_diagnostics(bundle, [finding])
    jsonschema.validate(rebuilt, schema)
    k05 = next(r for r in rebuilt["results"] if r["control_id"] == "K05")
    assert k05["status"] == "BLOCK" and k05["evidence_hash"] != before_k05["evidence_hash"]
    assert rebuilt["summary"]["critical_controls_status"] == "HAS_BLOCK"
    assert rebuilt["summary"]["release_eligibility"] == "BLOCKED"
    assert sum(rebuilt["summary"]["counts_by_status"].values()) == 30
    assert rebuilt["summary"] == build_evaluation_bundle(rebuilt["results"], "preflight")["summary"]


# ---------------------------------------------------------------- warning approval
def test_prepared_manifest_records_no_approval(tmp_path: Path) -> None:
    engine, pre, _ = _warn_preflight(tmp_path)
    assert pre["manifest"]["approved_by"] is None and pre["manifest"]["approval_timestamp_utc"] is None
    assert pre["manifest"]["warn_evidence"].keys() == {"K11"}
    assert not [e for e in engine.list_audit_events() if e["event_type"] == "APPROVAL"]


def test_warnings_require_explicit_reasoned_acknowledgement(tmp_path: Path) -> None:
    engine, pre, tgt = _warn_preflight(tmp_path)
    tx_id = pre["transaction"]["transaction_id"]
    with pytest.raises(WarningAcknowledgementError):
        engine.execute_transfer(tx_id)
    with pytest.raises(WarningAcknowledgementError):
        engine.execute_transfer(tx_id, overridden_warnings=[{"control_id": "K11", "justification": "ok"}])
    with pytest.raises(WarningAcknowledgementError):
        engine.execute_transfer(tx_id, overridden_warnings=[{"control_id": "K07", "justification": "not a warn"}])
    assert not tgt.exists()
    assert engine.get_transaction(tx_id)["state"] == "PREFLIGHT_WARN"  # nothing consumed

    res = engine.execute_transfer(
        tx_id, overridden_warnings=[{"control_id": "K11", "justification": "Known large claim, reviewed"}],
    )
    assert res["transaction"]["state"] == "COMMITTED_VERIFIED"
    with sqlite3.connect(tmp_path / ".reconcilia" / "ledger.sqlite3") as conn:
        stored = json.loads(conn.execute("SELECT payload_json FROM approval_manifests").fetchone()[0])
    assert stored["approved_by"] and stored["approval_timestamp_utc"]
    assert stored["overridden_warnings"][0]["evidence_hash"] == pre["manifest"]["warn_evidence"]["K11"]
    body = {k: v for k, v in stored.items() if k not in ("manifest_hash", "manifest_id")}
    assert canonical.sha256_cjson(body) == stored["manifest_hash"] == res["transaction"]["manifest_hash"]
    approval = [e for e in engine.list_audit_events() if e["event_type"] == "APPROVAL"]
    assert len(approval) == 1 and approval[0]["metrics"]["approved_warnings"][0]["control_id"] == "K11"
    assert res["transaction"]["report"]["approved_warnings"] == [
        {"control_id": "K11", "justification": "Known large claim, reviewed"}
    ]
    ok, errors, _ = engine.verify_audit_chain()
    assert ok, errors
    with pytest.raises(TransactionError):  # single use: replay is refused
        engine.execute_transfer(tx_id, overridden_warnings=[{"control_id": "K11", "justification": "again please"}])


def test_expired_prepared_approval_is_refused(tmp_path: Path) -> None:
    engine, pre, tgt = _warn_preflight(tmp_path)
    with sqlite3.connect(tmp_path / ".reconcilia" / "ledger.sqlite3") as conn:
        row = json.loads(conn.execute("SELECT payload_json FROM approval_manifests").fetchone()[0])
        row["expires_at_utc"] = "2000-01-01T00:00:00Z"
        conn.execute("UPDATE approval_manifests SET payload_json = ?", (json.dumps(row),))
    with pytest.raises(TransactionError, match="expired"):
        engine.execute_transfer(pre["transaction"]["transaction_id"],
                                overridden_warnings=[{"control_id": "K11", "justification": "reviewed"}])
    assert not tgt.exists()


# ---------------------------------------------------------------- evidence reuse & fresh checks
def test_transfer_reuses_snapshot_only_for_identical_source(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    calls: list[str] = []
    real = engine_mod.read_dataset_bundle
    monkeypatch.setattr(engine_mod, "read_dataset_bundle", lambda p, *a, **k: (calls.append(k.get("role", "?")), real(p, *a, **k))[1])
    engine = ReconciliaTxEngine(tmp_path / ".reconcilia")
    src = _source(tmp_path / "src.xlsx", [["000201", Decimal("10.00"), "OTO", "TRY"]])
    pre = engine.run_preflight(src, tmp_path / "out.xlsx", _plan(), studio_mode="generate")
    assert calls == ["source"]
    calls.clear()
    res = engine.execute_transfer(pre["transaction"]["transaction_id"])
    assert res["transaction"]["state"] == "COMMITTED_VERIFIED"
    # Source parse reused (SHA-256 identical under lock). The read-back is an independent raw OOXML parse
    # (tx/output_model.read_sheet_cells), never the inferring dataset reader, so no dataset read happens.
    assert calls == []
    assert res["transaction"]["report"]["source_snapshot_reused"] is True
    pre_eval = res["post_controls"]
    k09 = next(r for r in pre_eval["results"] if r["control_id"] == "K09")
    assert k09["status"] == "NOT_APPLICABLE" and "post_commit" in k09["na_justification"]


def test_source_mutation_after_preflight_is_reread_and_blocked(tmp_path: Path) -> None:
    engine = ReconciliaTxEngine(tmp_path / ".reconcilia")
    src = _source(tmp_path / "src.xlsx", [["000201", Decimal("10.00"), "OTO", "TRY"]])
    tgt = tmp_path / "out.xlsx"
    pre = engine.run_preflight(src, tgt, _plan(), studio_mode="generate")
    _source(src, [["000201", Decimal("99.00"), "OTO", "TRY"]])  # same shape, different content
    with pytest.raises(engine_mod.SourceChangedError, match="K14"):
        engine.execute_transfer(pre["transaction"]["transaction_id"])
    assert not tgt.exists()
    assert engine.get_transaction(pre["transaction"]["transaction_id"])["state"] == "FAILED_SAFE"


def test_cancel_before_write_changes_nothing(tmp_path: Path) -> None:
    engine = ReconciliaTxEngine(tmp_path / ".reconcilia")
    src = _source(tmp_path / "src.xlsx", [["000201", Decimal("10.00"), "OTO", "TRY"]])
    tgt = tmp_path / "out.xlsx"
    pre = engine.run_preflight(src, tgt, _plan(), studio_mode="generate")
    with pytest.raises(TransactionError):
        engine.execute_transfer(pre["transaction"]["transaction_id"], cancel_check=lambda: True)
    tx = engine.get_transaction(pre["transaction"]["transaction_id"])
    assert tx["state"] == "FAILED_SAFE" and tx["error_code"] == "TransactionCancelled"
    assert not tgt.exists()


def test_post_write_mismatch_rolls_back_verified(tmp_path: Path) -> None:
    engine = ReconciliaTxEngine(tmp_path / ".reconcilia")
    src = _source(tmp_path / "src.xlsx", [["000201", Decimal("10.00"), "OTO", "TRY"]])
    tgt = tmp_path / "out.xlsx"
    pre = engine.run_preflight(src, tgt, _plan(), studio_mode="generate")

    def tamper(stage: str) -> None:
        if stage == "after_write_before_verify":
            _source(tgt, [["000201", Decimal("11.00"), "OTO", "TRY"]])

    with pytest.raises(TransactionError):
        engine.execute_transfer(pre["transaction"]["transaction_id"], fault_injector=tamper)
    tx = engine.get_transaction(pre["transaction"]["transaction_id"])
    assert tx["state"] in ("ROLLED_BACK_VERIFIED", "UNCERTAIN_REQUIRES_RECOVERY")
    assert tx["state"] != "COMMITTED_VERIFIED"


def test_report_ledger_and_exports_use_exact_persisted_evidence(tmp_path: Path) -> None:
    engine = ReconciliaTxEngine(tmp_path / ".reconcilia")
    src = _source(tmp_path / "src.xlsx", [["000201", Decimal("10.10"), "OTO", "TRY"], ["000202", Decimal("0.20"), "OTO", "TRY"]])
    pre = engine.run_preflight(src, tmp_path / "out.xlsx", _plan(), studio_mode="generate", set_ref={"name": "S", "version": 2})
    res = engine.execute_transfer(pre["transaction"]["transaction_id"])
    report = engine.get_transaction(pre["transaction"]["transaction_id"])["report"]
    assert report["rows"] == {"read": 2, "excluded_by_filters": 0, "eligible": 2, "planned": 2, "written": 2, "verified": 2}
    assert Decimal(report["amounts"][0]["source_total"]) == Decimal("10.30") and report["amounts"][0]["currency"] == "TRY"
    assert Decimal(report["amounts"][0]["difference"]) == 0
    assert report["set"] == {"name": "S", "version": 2}
    with sqlite3.connect(tmp_path / ".reconcilia" / "ledger.sqlite3") as conn:
        assert Decimal(conn.execute("SELECT source_sum FROM active_transfers").fetchone()[0]) == Decimal("10.30")
    for lang in ("tr", "en", "fr"):
        assert report["amounts"][0]["source_total"] in format_report_text(report, lang)
        assert report["amounts"][0]["source_total"] in format_report_csv(report, lang)
    out = write_report_xlsx(report, tmp_path / "r.xlsx", "en")
    assert openpyxl.load_workbook(out).active.max_row > 10
    assert res["transaction"]["state"] == "COMMITTED_VERIFIED"


def test_fuzzy_suggestions_are_never_silently_approved(tmp_path: Path) -> None:
    mappings = suggest_column_mappings(["POL_NUMARASI", "TUTAR"], ["POLNUMARA", "TUTAR"])
    states = {m["source_header_normalized"]: m["approval_state"] for m in mappings}
    assert states == {"TUTAR": "approved_exact", "POLNUMARASI": "suggested"}
    ctx = {"phase": "preflight", "source_rows": [["1", "2"]], "source_headers": ["A", "B"], "target_headers": ["A", "B"],
           "mapping_plan": _plan({}, mappings), "unapproved_suggestions": 1}
    k01 = next(r for r in evaluate_controls(ctx)["results"] if r["control_id"] == "K01")
    assert k01["status"] == "BLOCK"


def test_override_scoping_by_workbook_role() -> None:
    assert split_overrides({"POLNO": "text", "target::POLNO": "numeric_id"}) == ({"POLNO": "text"}, {"POLNO": "numeric_id"})


# ---------------------------------------------------------------- readers / canonical
def test_fast_cell_encoder_is_byte_identical() -> None:
    rnd = random.Random(7)
    values = [None, "", "#N/A", " #div/0! ", "0012", 0, -0.0, 1e-7, 1e22, 10**20, True, Decimal("1.50"),
              dt.date(2020, 1, 1), dt.datetime(2020, 1, 1, 3, 4, 5)]
    values += [rnd.random() * 10 ** rnd.randint(-8, 20) for _ in range(3000)] + [rnd.randint(-10**18, 10**18) for _ in range(3000)]
    for v in values:
        assert canonical.encode_auto_cell_r2(v) == canonical._encode_auto_cell_r2_general(v)
    vectors = json.loads((ROOT / "contracts/vectors/canonical_hash_vectors.json").read_text(encoding="utf-8"))
    assert vectors  # contract vectors are exercised by test_canonical.py; this guards the file exists


@pytest.mark.parametrize("date1904", [False, True])
def test_polars_dates_use_unix_epoch_regardless_of_workbook_system(date1904: bool) -> None:
    valid = (dt.date(2025, 3, 15) - dt.date(1970, 1, 1)).days
    s = pl.Series("d", [valid, 3299600 - 25569, None], dtype=pl.Int32).cast(pl.Date)  # 2nd ~ year 10934
    vals, bad = _safe_polars_column_values(s, is_datetime=False, date1904=date1904)
    assert vals[0] == dt.date(2025, 3, 15)
    assert bad == [1] and vals[2] is None
    expected_serial = "3299600" if not date1904 else str(3299600 - 25569 + 24107)
    assert vals[1] == expected_serial


@pytest.mark.parametrize("unit", ["ms", "us", "ns"])
def test_datetime_units_and_subsecond_precision(unit: str) -> None:
    base = dt.datetime(2025, 3, 15, 0, 0, 0, 500000)
    scale = {"ms": 1_000, "us": 1_000_000, "ns": 1_000_000_000}[unit]
    raw = int((base - dt.datetime(1970, 1, 1)).total_seconds() * scale)
    # Year ~10934 fits int64 in ms/us; in ns int64 cannot represent it, so test precision only there.
    data = [raw, 3299600 * 86_400 * scale] if unit != "ns" else [raw]
    s = pl.Series("t", data, dtype=pl.Int64).cast(pl.Datetime(unit))
    vals, bad = _safe_polars_column_values(s, is_datetime=True)
    if unit == "ns":
        assert vals == [base] and bad == []  # no bad index: plain Polars materialization
    else:
        assert vals[0] == base  # sub-second midnight value is not truncated to a date
        assert bad == [1]


def test_1904_workbook_dates_long_ids_and_errors_read_exactly(tmp_path: Path) -> None:
    from openpyxl.utils.datetime import CALENDAR_MAC_1904

    p = tmp_path / "mac.xlsx"
    wb = openpyxl.Workbook()
    wb.epoch = CALENDAR_MAC_1904
    ws = wb.active
    ws.title = "Data"
    ws.append(["POLNO", "TARIH", "TUTAR"])
    ws.append(["0012345678901234567", dt.date(2024, 2, 29), Decimal("1.10")])
    ws.append(["0000000000000000001", dt.date(1999, 12, 31), Decimal("2.20")])
    for r in (2, 3):
        ws.cell(r, 2).number_format = "dd.mm.yyyy"
    wb.save(p)
    bundle = read_dataset_bundle(p, "Data")
    assert bundle.workbook_meta["date1904"] is True
    assert [r[0] for r in bundle.rows] == ["0012345678901234567", "0000000000000000001"]
    as_dates = [v.date() if isinstance(v, dt.datetime) else v for v in (r[1] for r in bundle.rows)]
    assert as_dates == [dt.date(2024, 2, 29), dt.date(1999, 12, 31)]  # midnight datetimes encode as D:<date>


# ---------------------------------------------------------------- UI: one explicit preflight
def test_ui_runs_heavy_preflight_only_on_explicit_request(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    pytest.importorskip("PySide6")
    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication
    from reconcilia_studio.ui.main_window import MainWindow

    app = QApplication.instance() or QApplication([])
    src = _source(tmp_path / "src.xlsx", [["000201", Decimal("10.00"), "OTO", "TRY"]])
    tgt = tmp_path / "out.xlsx"
    calls = {"n": 0}
    win = MainWindow(workspace=tmp_path / ".reconcilia", lang="en")
    real = win.engine.run_preflight

    def counting(*a, **k):
        calls["n"] += 1
        return real(*a, **k)

    win.engine.run_preflight = counting
    win.view_sources.set_source_path(str(src))
    win.view_sources.set_target_path(str(tgt))
    win.run_inspect()
    win.run_preflight()
    assert calls["n"] == 1 and win.preflight_run_count == 1
    assert win.view_transfer.btn_transfer.isEnabled()

    # Navigation, theme, language, guide and report/diagnostic views never run a preflight.
    for section in ("overview", "analytics", "history", "sets", "settings", "transfer"):
        win.navigate_to(section)
    win.set_theme("dark")
    win.set_language("fr")
    win.set_language("en")
    win.start_guided_tour()
    win.guided_tour.next_step()
    win.guided_tour.stop()
    win.run_health_check_now()
    app.processEvents()
    assert calls["n"] == 1
    assert not win.view_preflight.is_stale and win.view_transfer.btn_transfer.isEnabled()

    # A meaningful change marks the result stale (kept for reference); reverting restores it.
    win.view_filters.ed_tol.setText("0.005")
    assert win.view_preflight.is_stale and not win.view_transfer.btn_transfer.isEnabled()
    win.view_filters.ed_tol.setText("0.01")
    assert not win.view_preflight.is_stale and win.view_transfer.btn_transfer.isEnabled()
    assert calls["n"] == 1

    # Approval consumes the snapshot: one transfer, then the result is no longer usable.
    win.run_transfer("ONAYLIYORUM")
    assert win.view_transfer_ws.receipt_transaction["state"] == "COMMITTED_VERIFIED"
    assert not win.view_transfer.btn_transfer.isEnabled()
    assert win.view_transfer_ws.export_report("txt", tmp_path / "report.txt").read_text(encoding="utf-8")
    win.close()


def test_csv_leading_zero_and_long_ids_stay_text_and_transfer_verifies(tmp_path: Path) -> None:
    src = tmp_path / "ids.csv"
    src.write_text("POLNO,TCKN,TUTAR\n000123,12345678901234567890,10.50\n000124,00000000000000000001,1.00\n", encoding="utf-8")
    bundle = read_dataset_bundle(src)
    assert [r[0] for r in bundle.rows] == ["000123", "000124"]
    assert [r[1] for r in bundle.rows] == ["12345678901234567890", "00000000000000000001"]
    engine = ReconciliaTxEngine(tmp_path / ".reconcilia")
    hdrs = ["POLNO", "TCKN", "TUTAR"]
    plan = build_mapping_plan("a", "b", "append_sheet_bottom", suggest_column_mappings(hdrs, hdrs),
                              control_roles={"amount_cols": [3]}, period_semantics={"accounting_period": "2026-09"})
    pre = engine.run_preflight(src, tmp_path / "out.xlsx", plan, studio_mode="generate")
    res = engine.execute_transfer(pre["transaction"]["transaction_id"])
    assert res["transaction"]["state"] == "COMMITTED_VERIFIED"  # K24 read-back matches exactly
