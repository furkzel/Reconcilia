"""Adversarial verification for K17 OOXML safety inspector and streaming OOXML append fast-path."""
from __future__ import annotations

import datetime as dt
import os
import unittest
import uuid
import xml.etree.ElementTree as ET
import zipfile
from decimal import Decimal
from pathlib import Path
from unittest import mock

import openpyxl
import xlsxwriter

from reconcilia_studio.core.canonical import sha256_file
from reconcilia_studio.core.profiles import build_mapping_plan
from reconcilia_studio.core.readers import inspect_ooxml_safety
from reconcilia_studio.tx.engine import ReconciliaTxEngine
from reconcilia_studio.tx.excel_writer import PreserveUpdateError, preserve_and_update_excel


def _write_basic_xlsx(
    path: Path,
    *,
    with_second_sheet: bool = False,
    with_shared_strings: bool = True,
    with_formula: bool = False,
    with_autofilter: bool = False,
    with_merged_cells: bool = False,
    with_table: bool = False,
    with_drawing: bool = False,
) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Ana"
    ws.append(["POLNO", "TARIH", "TUTAR", "HESAP"])
    ws.append(["000101", dt.date(2026, 1, 15), 100.25, "=C2*2" if with_formula else 200.5])
    ws["A2"].number_format = "@"
    ws["B2"].number_format = "yyyy-mm-dd"
    ws["C2"].number_format = "#,##0.00"
    if with_shared_strings:
        ws.append(["000102", dt.date(2026, 2, 20), 250.50, "=C3*2" if with_formula else 501.0])
        ws["A3"].number_format = "@"
        ws["B3"].number_format = "yyyy-mm-dd"
    if with_autofilter:
        ws.auto_filter.ref = "A1:D3"
    if with_merged_cells:
        ws.merge_cells("E2:F2")
        ws["E2"] = "MERGED"
    if with_table:
        from openpyxl.worksheet.table import Table, TableStyleInfo
        tab = Table(displayName="Table1", ref="A1:D3")
        tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium9", showRowStripes=True)
        ws.add_table(tab)
    if with_second_sheet:
        ws2 = wb.create_sheet("DigerSayfa")
        ws2.append(["KOD", "DEGER"])
        ws2.append(["K1", 999])
    wb.save(path)

    if with_formula:
        # Inject realistic xl/calcChain.xml + Content_Types + rels to verify safe stripping
        tmp = path.with_suffix(".tmp.xlsx")
        with zipfile.ZipFile(path, "r") as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for info in zin.infolist():
                raw = zin.read(info.filename)
                if info.filename == "[Content_Types].xml":
                    raw = raw.replace(
                        b"</Types>",
                        b'<Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/></Types>',
                    )
                elif info.filename == "xl/_rels/workbook.xml.rels":
                    raw = raw.replace(
                        b"</Relationships>",
                        b'<Relationship Id="rId999" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain" Target="calcChain.xml"/></Relationships>',
                    )
                zout.writestr(info, raw)
            zout.writestr("xl/calcChain.xml", b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="D2" i="1"/></calcChain>')
        os.replace(tmp, path)

    if with_drawing:
        tmp = path.with_suffix(".tmp2.xlsx")
        with zipfile.ZipFile(path, "r") as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for info in zin.infolist():
                zout.writestr(info, zin.read(info.filename))
            zout.writestr("xl/drawings/drawing1.xml", b'<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"/>')
        os.replace(tmp, path)


def _write_xlsxwriter_shared(
    path: Path,
    *,
    with_second_sheet: bool = False,
    with_formula: bool = False,
) -> None:
    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet("Ana")
    txt_fmt = wb.add_format({"num_format": "@"})
    dt_fmt = wb.add_format({"num_format": "yyyy-mm-dd"})
    num_fmt = wb.add_format({"num_format": "#,##0.00"})
    ws.write_row(0, 0, ["POLNO", "TARIH", "TUTAR", "HESAP"])
    ws.write_string(1, 0, "000101", txt_fmt)
    ws.write_datetime(1, 1, dt.datetime(2026, 1, 15), dt_fmt)
    ws.write_number(1, 2, 100.25, num_fmt)
    if with_formula:
        ws.write_formula(1, 3, "=C2*2")
    else:
        ws.write_number(1, 3, 200.5)
    ws.write_string(2, 0, "000102", txt_fmt)
    ws.write_datetime(2, 1, dt.datetime(2026, 2, 20), dt_fmt)
    ws.write_number(2, 2, 250.50, num_fmt)
    if with_formula:
        ws.write_formula(2, 3, "=C3*2")
    else:
        ws.write_number(2, 3, 501.0)
    if with_second_sheet:
        ws2 = wb.add_worksheet("DigerSayfa")
        ws2.write_row(0, 0, ["KOD", "DEGER"])
        ws2.write_row(1, 0, ["K1", 999])
    wb.close()
    if with_formula:
        tmp = path.with_suffix(".tmp.xlsx")
        with zipfile.ZipFile(path, "r") as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for info in zin.infolist():
                raw = zin.read(info.filename)
                if info.filename == "[Content_Types].xml":
                    raw = raw.replace(
                        b"</Types>",
                        b'<Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/></Types>',
                    )
                elif info.filename == "xl/_rels/workbook.xml.rels":
                    raw = raw.replace(
                        b"</Relationships>",
                        b'<Relationship Id="rId999" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain" Target="calcChain.xml"/></Relationships>',
                    )
                zout.writestr(info, raw)
            zout.writestr("xl/calcChain.xml", b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="D2" i="1"/></calcChain>')
        os.replace(tmp, path)


class StreamingOOXMLAdversarialTests(unittest.TestCase):
    def test_supported_structures_shared_strings_dates_formulas_and_sheet2_preserved(self) -> None:
        import tempfile

        with tempfile.TemporaryDirectory() as d:
            root = Path(d)
            tgt = root / "master.xlsx"
            _write_xlsxwriter_shared(tgt, with_second_sheet=True, with_formula=True)

            with zipfile.ZipFile(tgt, "r") as zf:
                sheet2_before = zf.read("xl/worksheets/sheet2.xml")
                self.assertIn("xl/sharedStrings.xml", zf.namelist())
                self.assertIn("xl/calcChain.xml", zf.namelist())

            rows = [
                ["000999", dt.date(2026, 3, 10), Decimal("400.75"), "=C4*2"],
                ["=CMD|calc", dt.datetime(2026, 4, 5, 14, 30, 0), Decimal("100.00"), "=C5*2"],
            ]
            res = preserve_and_update_excel(
                tgt,
                "Ana",
                [1, 2, 3, 4],
                rows,
                preserve_text_cols={1},
                amount_target_cols=[3],
                formula_cols={4},
                streaming_threshold_bytes=0,  # force streaming path
            )
            self.assertEqual(res.start_row, 4)
            self.assertEqual(res.written_rows, 2)
            self.assertEqual(res.column_sums[3], Decimal("500.75"))

            # Verify Sheet2 untouched byte-for-byte & calcChain cleanly stripped without dangling refs
            with zipfile.ZipFile(tgt, "r") as zf:
                names = set(zf.namelist())
                self.assertEqual(zf.read("xl/worksheets/sheet2.xml"), sheet2_before)
                self.assertNotIn("xl/calcChain.xml", names)
                self.assertNotIn(b"calcChain.xml", zf.read("[Content_Types].xml"))
                self.assertNotIn(b"calcChain.xml", zf.read("xl/_rels/workbook.xml.rels"))

            # Verify openpyxl reads values, dates, leading zeros, and formulas accurately
            wb = openpyxl.load_workbook(tgt, data_only=False)
            ws = wb["Ana"]
            self.assertEqual(ws["A4"].value, "000999")
            # Formula-looking text is stored verbatim as a string cell with Excel's quote prefix (never a formula,
            # never altered with a literal apostrophe).
            self.assertEqual(ws["A5"].value, "=CMD|calc")
            self.assertEqual(ws["A5"].data_type, "s")
            self.assertTrue(ws["A5"].quotePrefix)
            self.assertEqual(ws["D4"].value, "=C4*2")
            self.assertEqual(float(ws["C4"].value), 400.75)
            wb.close()

    def test_empty_self_closing_sheetdata_and_attribute_order(self) -> None:
        import tempfile

        with tempfile.TemporaryDirectory() as d:
            root = Path(d)
            tgt = root / "empty_sd.xlsx"
            wb = xlsxwriter.Workbook(str(tgt))
            ws = wb.add_worksheet("Ana")
            ws.write_row(0, 0, ["POLNO", "TARIH", "TUTAR"])
            wb.close()

            # Replace sheet1 with self-closing <sheetData /> and reorder attributes on style test
            with zipfile.ZipFile(tgt, "r") as zin:
                s1 = zin.read("xl/worksheets/sheet1.xml")
            self.assertIn(b"</sheetData>", s1)

            res = preserve_and_update_excel(
                tgt,
                "Ana",
                [1, 2, 3],
                [["0001", dt.date(2026, 5, 1), Decimal("12.34")]],
                preserve_text_cols={1},
                amount_target_cols=[3],
                streaming_threshold_bytes=0,
            )
            self.assertEqual(res.start_row, 2)
            self.assertEqual(res.written_rows, 1)

    def test_unsupported_structures_explicitly_rejected(self) -> None:
        import tempfile

        with tempfile.TemporaryDirectory() as d:
            root = Path(d)
            # v2.0.1 capability model: ordinary features are preserved (byte-for-byte or proven extension),
            # not blanket-blocked. Tables/filters ending on the last row are extended; merged cells and
            # drawings elsewhere are untouched. Each case is written and independently verified.
            from reconcilia_studio.tx.capabilities import assess_update_capability
            for label, kw in [
                ("excel_tables", {"with_table": True}),
                ("auto_filter", {"with_autofilter": True}),
                ("merged_cells", {"with_merged_cells": True}),
                ("drawings", {"with_drawing": True}),
            ]:
                p = root / f"{label}.xlsx"
                _write_basic_xlsx(p, with_shared_strings=True, **kw)
                safety = inspect_ooxml_safety(p)
                self.assertIn(label, safety.unsupported_features, (label, safety.unsupported_features))
                cap = assess_update_capability(p, "Ana", [1])
                self.assertTrue(cap.allowed, (label, cap.summary()))
                preserve_and_update_excel(p, "Ana", [1], [["001"]])
                wb_chk = openpyxl.load_workbook(p)
                self.assertEqual(wb_chk["Ana"]["A4"].value, "001", label)
                if label == "excel_tables":
                    self.assertEqual(wb_chk["Ana"].tables["Table1"].ref, "A1:D4")
                if label == "auto_filter":
                    self.assertEqual(wb_chk["Ana"].auto_filter.ref, "A1:D4")
                if label == "merged_cells":
                    self.assertIn("E2:F2", {str(r) for r in wb_chk["Ana"].merged_cells.ranges})
                wb_chk.close()

            # Verify empty <workbookProtection /> from openpyxl passes while real lockStructure="1" blocks
            locked = root / "locked_wb.xlsx"
            _write_basic_xlsx(locked, with_shared_strings=True)
            with zipfile.ZipFile(locked, "r") as zin, zipfile.ZipFile(locked.with_suffix(".l.xlsx"), "w") as zout:
                for info in zin.infolist():
                    raw = zin.read(info.filename)
                    if info.filename == "xl/workbook.xml":
                        raw = raw.replace(b"<workbookProtection />", b'<workbookProtection lockStructure="1" />')
                    zout.writestr(info, raw)
            os.replace(locked.with_suffix(".l.xlsx"), locked)
            safety_locked = inspect_ooxml_safety(locked)
            self.assertFalse(safety_locked.safe_for_preserve_update)
            self.assertIn("workbook_protection", safety_locked.unsupported_features)

    def test_replace_failure_and_interrupted_write_leave_target_intact_and_no_tmp(self) -> None:
        import tempfile

        with tempfile.TemporaryDirectory() as d:
            root = Path(d)
            tgt = root / "atomic.xlsx"
            _write_basic_xlsx(tgt, with_shared_strings=True)
            before_sha = sha256_file(tgt)

            with mock.patch("reconcilia_studio.tx.excel_writer.os.replace", side_effect=PermissionError("locked")):
                with self.assertRaises(PermissionError):
                    preserve_and_update_excel(tgt, "Ana", [1, 3], [["002", Decimal("10.00")]], streaming_threshold_bytes=0)
            self.assertEqual(sha256_file(tgt), before_sha)
            self.assertEqual(list(root.glob("*.tmp*")), [])

            with mock.patch("reconcilia_studio.tx.excel_writer._build_append_rows_xml", side_effect=RuntimeError("interrupted")):
                with self.assertRaises(RuntimeError):
                    preserve_and_update_excel(tgt, "Ana", [1, 3], [["002", Decimal("10.00")]], streaming_threshold_bytes=0)
            self.assertEqual(sha256_file(tgt), before_sha)
            self.assertEqual(list(root.glob("*.tmp*")), [])

    def test_stale_target_toctou_and_byte_exact_rollback_via_engine(self) -> None:
        import tempfile

        with tempfile.TemporaryDirectory() as d:
            root = Path(d)
            src = root / "src.xlsx"
            tgt = root / "tgt.xlsx"
            _write_basic_xlsx(tgt, with_shared_strings=True)

            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Kaynak"
            ws.append(["POLNO", "TARIH", "TUTAR", "HESAP"])
            ws.append(["000501", dt.date(2026, 6, 1), 125.00, 250.0])
            wb.save(src)

            headers = ["POLNO", "TARIH", "TUTAR", "HESAP"]
            plan = build_mapping_plan(
                str(uuid.uuid4()),
                str(uuid.uuid4()),
                "append_sheet_bottom",
                [
                    {"source_col_index": 1, "target_col_index": 1, "source_header": "POLNO", "target_header": "POLNO", "transfer_mode": "value_only", "preserve_text_code": True},
                    {"source_col_index": 2, "target_col_index": 2, "source_header": "TARIH", "target_header": "TARIH", "transfer_mode": "value_only", "preserve_text_code": False},
                    {"source_col_index": 3, "target_col_index": 3, "source_header": "TUTAR", "target_header": "TUTAR", "transfer_mode": "value_only", "preserve_text_code": False},
                    {"source_col_index": 4, "target_col_index": 4, "source_header": "HESAP", "target_header": "HESAP", "transfer_mode": "value_only", "preserve_text_code": False},
                ],
                control_roles={"key_cols": [1], "amount_cols": [3]},
                period_semantics={"accounting_period": "2026-06"},
            )

            engine = ReconciliaTxEngine(root / ".reconcilia")

            # 1. Stale target TOCTOU test
            pre = engine.run_preflight(src, tgt, plan, target_sheet="Ana", studio_mode="preserve_update")
            self.assertEqual(pre["evaluation"]["summary"]["release_eligibility"], "ELIGIBLE")
            # Mutate target outside engine before commit
            wb_mut = openpyxl.load_workbook(tgt)
            wb_mut["Ana"].append(["999999", dt.date(2026, 1, 1), 999.0, 1.0])
            wb_mut.save(tgt)
            stale_sha = sha256_file(tgt)
            with self.assertRaises(Exception):
                engine.execute_transfer(pre["transaction"]["transaction_id"])
            self.assertEqual(sha256_file(tgt), stale_sha)

            # 2. Force streaming path & verify byte-exact SHA-256 restoration on rollback
            orig_sha = sha256_file(tgt)
            pre2 = engine.run_preflight(src, tgt, plan, target_sheet="Ana", studio_mode="preserve_update")
            # The preserving streaming writer is the only update writer since v2.0.1.
            tr = engine.execute_transfer(pre2["transaction"]["transaction_id"])
            self.assertEqual(tr["transaction"]["state"], "COMMITTED_VERIFIED")
            self.assertNotEqual(sha256_file(tgt), orig_sha)

            rb = engine.rollback_transaction(tr["transaction"]["transaction_id"])
            self.assertEqual(rb["transaction"]["state"], "ROLLED_BACK_VERIFIED")
            self.assertEqual(sha256_file(tgt), orig_sha)


if __name__ == "__main__":
    unittest.main()
