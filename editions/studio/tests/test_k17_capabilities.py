"""v2.0.1 K17 capability model: hard security/protection blocks stay hard; ordinary features are preserved
byte-for-byte (proven after the write) or extended correctly; unsupported cases block with a reason."""
from __future__ import annotations

import zipfile
from pathlib import Path

import openpyxl
import pytest
import xlsxwriter

from reconcilia_studio.core.profiles import build_mapping_plan, suggest_column_mappings
from reconcilia_studio.tx.capabilities import assess_update_capability, package_digest, verify_package
from reconcilia_studio.tx.engine import ReconciliaTxEngine


def _target_with_chart(path: Path) -> None:
    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet("Ana")
    ws.write_row(0, 0, ["KEY", "V"])
    ws.write_row(1, 0, ["x", 1])
    other = wb.add_worksheet("Grafik")
    other.write_column(0, 0, [1, 2, 3])
    chart = wb.add_chart({"type": "line"})
    chart.add_series({"values": "=Grafik!$A$1:$A$3"})
    other.insert_chart("C1", chart)
    wb.define_name("Fixed", "=Grafik!$A$1:$A$3")
    wb.close()


def _source(path: Path) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["KEY", "V"])
    ws.append(["a", 5])
    ws.append(["b", 6])
    wb.save(path)
    return path


def _plan() -> dict:
    maps = suggest_column_mappings(["KEY", "V"], ["KEY", "V"])
    return build_mapping_plan("11111111-1111-4111-8111-111111111111", "22222222-2222-4222-8222-222222222222",
                              "append_sheet_bottom", maps, period_semantics={"accounting_period": "2026-09"})


def _transfer(tmp: Path, tgt: Path) -> dict:
    eng = ReconciliaTxEngine(tmp / ".ws")
    pre = eng.run_preflight(_source(tmp / "src.xlsx"), tgt, _plan(), studio_mode="preserve_update", target_sheet="Ana")
    return {"pre": pre, "engine": eng}


def test_unrelated_chart_and_names_are_preserved_byte_for_byte(tmp_path: Path) -> None:
    tgt = tmp_path / "chart.xlsx"
    _target_with_chart(tgt)
    before = package_digest(tgt)
    r = _transfer(tmp_path, tgt)
    k17 = next(x for x in r["pre"]["evaluation"]["results"] if x["control_id"] == "K17")
    assert k17["status"] == "PASS", k17
    res = r["engine"].execute_transfer(r["pre"]["transaction"]["transaction_id"])
    assert res["transaction"]["state"] == "COMMITTED_VERIFIED"
    after = package_digest(tgt)
    for name in before:
        if name.startswith(("xl/charts/", "xl/drawings/", "xl/worksheets/sheet2")) or name == "xl/workbook.xml":
            assert after[name] == before[name], name
    ws = openpyxl.load_workbook(tgt)["Ana"]
    assert [ws["A3"].value, ws["A4"].value] == ["a", "b"]


def test_protected_target_sheet_blocks_but_protected_other_sheet_does_not(tmp_path: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Ana"
    ws.append(["KEY", "V"])
    other = wb.create_sheet("Locked")
    other.protection.sheet = True
    wb.save(tmp_path / "a.xlsx")
    assert assess_update_capability(tmp_path / "a.xlsx", "Ana", [1, 2]).allowed
    ws.protection.sheet = True
    wb.save(tmp_path / "b.xlsx")
    cap = assess_update_capability(tmp_path / "b.xlsx", "Ana", [1, 2])
    assert not cap.allowed and [i.code for i in cap.blocking] == ["K17_SHEET_PROTECTED"]


def test_table_totals_row_blocks_and_plain_table_extends_and_verifies(tmp_path: Path) -> None:
    from openpyxl.worksheet.table import Table

    for totals, expect_allowed in ((True, False), (False, True)):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Ana"
        ws.append(["KEY", "V"])
        ws.append(["x", 1])
        if totals:
            ws.append(["Total", "=SUBTOTAL(109,[V])"])
        t = Table(displayName="T1", ref="A1:B3" if totals else "A1:B2")
        if totals:
            t.totalsRowCount = 1
        ws.add_table(t)
        p = tmp_path / f"t{int(totals)}.xlsx"
        wb.save(p)
        cap = assess_update_capability(p, "Ana", [1, 2])
        assert cap.allowed is expect_allowed, cap.summary()
    r = _transfer(tmp_path, tmp_path / "t0.xlsx")
    res = r["engine"].execute_transfer(r["pre"]["transaction"]["transaction_id"])
    assert res["transaction"]["state"] == "COMMITTED_VERIFIED"
    assert openpyxl.load_workbook(tmp_path / "t0.xlsx")["Ana"].tables["T1"].ref == "A1:B4"


def test_autofilter_and_filter_database_name_are_extended(tmp_path: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Ana"
    ws.append(["KEY", "V"])
    ws.append(["x", 1])
    ws.auto_filter.ref = "A1:B2"
    p = tmp_path / "f.xlsx"
    wb.save(p)
    r = _transfer(tmp_path, p)
    res = r["engine"].execute_transfer(r["pre"]["transaction"]["transaction_id"])
    assert res["transaction"]["state"] == "COMMITTED_VERIFIED"
    with zipfile.ZipFile(p) as zf:
        wbx = zf.read("xl/workbook.xml").decode()
    assert "$A$1:$B$4" in wbx and openpyxl.load_workbook(p)["Ana"].auto_filter.ref == "A1:B4"


@pytest.mark.parametrize("member,code", [
    ("_xmlsignatures/sig1.xml", "K17_SIGNED_PACKAGE"),
    ("xl/activeX/activeX1.xml", "K17_ACTIVEX"),
    ("xl/embeddings/oleObject1.bin", "K17_EMBEDDED_OBJECTS"),
])
def test_security_sensitive_parts_remain_hard_blocks(tmp_path: Path, member: str, code: str) -> None:
    base = tmp_path / "base.xlsx"
    openpyxl.Workbook().save(base)
    p = tmp_path / "x.xlsx"
    with zipfile.ZipFile(base) as zin, zipfile.ZipFile(p, "w") as zout:
        for i in zin.infolist():
            zout.writestr(i, zin.read(i.filename))
        zout.writestr(member, b"<x/>")
    cap = assess_update_capability(p, "Sheet", [1])
    assert not cap.allowed and code in [i.code for i in cap.blocking]


def test_verify_package_detects_undeclared_member_change(tmp_path: Path) -> None:
    p = tmp_path / "c.xlsx"
    _target_with_chart(p)
    before = package_digest(p)
    q = tmp_path / "d.xlsx"
    with zipfile.ZipFile(p) as zin, zipfile.ZipFile(q, "w") as zout:
        for i in zin.infolist():
            data = zin.read(i.filename)
            if i.filename.startswith("xl/charts/"):
                data = data.replace(b"line", b"bar")
            zout.writestr(i, data)
    assert any(n.startswith("xl/charts/") for n in verify_package(before, q, ["xl/worksheets/sheet1.xml"]))
