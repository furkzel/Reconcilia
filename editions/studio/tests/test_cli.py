"""CLI end-to-end integration tests with contract schema validation."""
from __future__ import annotations

import json
from decimal import Decimal
from pathlib import Path

import jsonschema
from referencing import Registry, Resource

from reconcilia_studio.cli import main
from reconcilia_studio.tx.excel_writer import generate_excel_workbook

REPO_ROOT = Path(__file__).resolve().parents[3]
SCHEMAS_DIR = REPO_ROOT / "contracts" / "schemas"


def _local_registry() -> Registry:
    reg = Registry()
    for p in SCHEMAS_DIR.glob("*.schema.json"):
        data = json.loads(p.read_text(encoding="utf-8"))
        res = Resource.from_contents(data)
        reg = reg.with_resource(data["$id"], res).with_resource(f"./{p.name}", res)
    return reg


_REG = _local_registry()
CTRL_SCHEMA = json.loads((SCHEMAS_DIR / "control_result.schema.json").read_text(encoding="utf-8"))
AN_SCHEMA = json.loads((SCHEMAS_DIR / "analytical_output.schema.json").read_text(encoding="utf-8"))
DATASET_SCHEMA = json.loads((SCHEMAS_DIR / "dataset_schema.schema.json").read_text(encoding="utf-8"))


def test_cli_inspect_preflight_transfer_analyze_audit_and_rollback(tmp_path: Path, capsys) -> None:
    src = tmp_path / "src.xlsx"
    tgt = tmp_path / "tgt.xlsx"
    ws = tmp_path / ".reconcilia"
    generate_excel_workbook(
        src,
        "Sayfa1",
        ["POLNO", "HASAR", "IHBAR", "TUTAR", "SIRKET"],
        [
            ["P001", "2026-01-01", "2026-01-05", Decimal("1000.00"), "AXA"],
            ["P002", "2026-02-01", "2026-02-10", Decimal("2500.50"), "ALLIANZ"],
        ],
        preserve_text_cols={1},
        amount_target_cols=[4],
    )

    assert main(["--workspace", str(ws), "--json", "inspect", str(src)]) == 0
    ins = json.loads(capsys.readouterr().out)
    jsonschema.Draft202012Validator(DATASET_SCHEMA, registry=_REG).validate(ins["schema"])

    assert main(["--workspace", str(ws), "--json", "preflight", str(src), str(tgt)]) == 0
    pre = json.loads(capsys.readouterr().out)
    jsonschema.Draft202012Validator(CTRL_SCHEMA, registry=_REG).validate(pre["evaluation"])

    assert main(["--workspace", str(ws), "--json", "transfer", str(src), str(tgt), "--ack", "YES"]) == 0
    tr = json.loads(capsys.readouterr().out)
    assert tr["transaction"]["state"] == "COMMITTED_VERIFIED"
    tx_id = tr["transaction"]["transaction_id"]

    assert main(["--workspace", str(ws), "--json", "analyze", str(src), "--template", "A1"]) == 0
    an = json.loads(capsys.readouterr().out)
    jsonschema.validate(instance=an, schema=AN_SCHEMA)

    assert main(["--workspace", str(ws), "--json", "audit-verify"]) == 0
    aud = json.loads(capsys.readouterr().out)
    assert aud["valid"] is True

    assert main(["--workspace", str(ws), "--json", "rollback", tx_id]) == 0
    rb = json.loads(capsys.readouterr().out)
    assert rb["transaction"]["state"] == "ROLLED_BACK_VERIFIED"
