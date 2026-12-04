"""Three-way A1 Data Profile semantic parity: Independent Expected == Oracle == Studio == Excel COM A1Profil."""
from __future__ import annotations

import json
import subprocess
import tempfile
import unittest
from decimal import Decimal
from pathlib import Path

from reconcilia_studio.core import analytics as st_an
from reconcilia_studio.core.readers import df_to_headers_rows, read_dataset_df
from verification.oracle import analytics as or_an
from verification.parity.native_inputs import REPO_ROOT, candidate_workbook, excel_python

EXCEL_PYTHON = excel_python()


def _resolve_xlsm() -> Path | None:
    candidate = candidate_workbook()
    if candidate:
        return candidate
    candidates = [
        p for p in (
            REPO_ROOT / ".local" / "build" / "Reconcilia_Excel_v2.0.xlsm",
            REPO_ROOT / ".local" / "experience-refinement-rc3" / "reconcilia_patch_test.xlsm",
        )
        if p.is_file()
    ]
    if not candidates:
        return None
    return max(candidates, key=lambda p: p.stat().st_mtime)


_EXCEL_A1_PROBE = r'''
import datetime as dt
import json, shutil, sys, tempfile
from pathlib import Path
sys.path.insert(0, str(Path(r"''' + str(REPO_ROOT / "editions" / "excel" / "tools") + r'''")))
import xlauto

req = json.loads(sys.stdin.read())
xlsm_copy_dir = Path(tempfile.mkdtemp(prefix="a1_parity_"))
src_path = xlsm_copy_dir / "src.xlsx"
tgt_path = xlsm_copy_dir / "tgt.xlsx"
panel_copy = xlsm_copy_dir / "Reconcilia_A1_Parity_Test.xlsm"
shutil.copy2(req["xlsm"], panel_copy)

with xlauto.ExcelSession() as s:
    wb_src = s.xl.Workbooks.Add()
    ws = wb_src.Worksheets(1)
    ws.Name = "Veri"
    headers = req["headers"]
    rows = req["rows"]
    for j, h in enumerate(headers, start=1):
        ws.Cells(1, j).Value = h
    for i, row in enumerate(rows, start=2):
        for j, val in enumerate(row, start=1):
            cell = ws.Cells(i, j)
            hdr = headers[j - 1]
            if hdr in req["text_format_headers"]:
                cell.NumberFormat = "@"
                cell.Value = str(val)
            elif hdr == "HASAR_TARIHI":
                y, m, d = [int(p) for p in str(val).split("-")]
                cell.Value = dt.datetime(y, m, d)
                cell.NumberFormat = "dd.mm.yyyy"
            elif isinstance(val, str) and val.isdigit() and (val.startswith("0") or len(val) >= 16):
                cell.NumberFormat = "@"
                cell.Value = val
            else:
                cell.Value = float(val) if "." in str(val) else int(val)
    wb_src.SaveAs(str(src_path), 51)

    wb_tgt = s.xl.Workbooks.Add()
    ws_t = wb_tgt.Worksheets(1)
    ws_t.Name = "Ana"
    for j, h in enumerate(headers, start=1):
        ws_t.Cells(1, j).Value = h
    wb_tgt.SaveAs(str(tgt_path), 51)

    wb = s.xl.Workbooks.Open(str(panel_copy))
    try:
        pnl = wb.Worksheets("Panel")
        pnl.Cells(10, 3).Value = wb_src.Name
        pnl.Cells(11, 3).Value = "Veri"
        pnl.Cells(14, 3).Value = wb_tgt.Name
        pnl.Cells(15, 3).Value = "Ana"
        s.run(wb, "Yenile")

        an = wb.Worksheets("Analiz")
        s.run(wb, "AnalizAc")
        an.Range("D5").Value = next(
            an.Cells(r, 30).Value for r in range(1, 20)
            if str(an.Cells(r, 30).Value or "").startswith("A1")
        )
        an.Range("D6").Value = next(
            (
                an.Cells(r, c).Value
                for c in range(24, 36)
                for r in range(1, 20)
                if "PANEL 1" in str(an.Cells(r, c).Value or "").upper() and "AYL" in str(an.Cells(r, c).Value or "").upper()
            ),
            "PANEL 1  \u00b7  Ayl\u0131k dosya",
        )
        for j in range(7, 15):
            an.Cells(j, 4).ClearContents()
        s.run(wb, "AnalizCalistir")

        hdr_row = next(r for r in range(18, 30) if str(an.Cells(r, 3).Value or "").strip().upper() in ("TIP", "TİP", "TYPE"))
        out = {}
        for r in range(hdr_row + 1, hdr_row + 1 + len(headers)):
            col_label = str(an.Cells(r, 2).Value or "")
            raw_hdr = col_label.split(" - ", 1)[1] if " - " in col_label else col_label
            out[raw_hdr] = {
                "type": str(an.Cells(r, 3).Value or ""),
                "distinct": an.Cells(r, 5).Value,
                "min": an.Cells(r, 6).Value,
                "p50": an.Cells(r, 7).Value,
                "p95": an.Cells(r, 8).Value,
                "max": an.Cells(r, 9).Value,
                "sum": an.Cells(r, 10).Value,
            }
        print(json.dumps(out, default=str))
    finally:
        wb.Close(False)
        wb_src.Close(False)
        wb_tgt.Close(False)
'''


class A1SemanticParityTests(unittest.TestCase):
    def test_schema_overrides_and_leading_zero_preservation(self) -> None:
        headers = [
            "POLICY_PREMIUM_AMOUNT",
            "CLAIM_COUNT_NO",
            "KOD_TUTARI",
            "ID_SHARE",
            "POLICE_NO",
            "LONG_ACCOUNT_REF",
            "TCKN",
            "EXPLICIT_CODE",
            "HASAR_TARIHI",
        ]
        rows = [
            ["1000.25", "10", "500.50", "0.25", "00012345", "123456789012345678", "10000000146", "42", "2025-01-15"],
            ["2000.50", "20", "750.25", "0.50", "00012346", "123456789012345679", "10000000238", "43", "2025-02-20"],
            ["3000.75", "30", "249.25", "0.25", "00012347", "123456789012345680", "10000000310", "44", "2025-03-10"],
        ]
        schemas = {
            "EXPLICIT_CODE": {"role": "identifier", "data_type": "TEXT_CODE", "preserve_text_code": True},
        }
        or_res = or_an.a1_profile(headers, rows, column_schemas=schemas)
        st_res = st_an.a1_profile(headers, rows, column_schemas=schemas)
        self.assertEqual(or_res["provenance_hash"], st_res["provenance_hash"])

        by_hdr = {r[0]: r for r in st_res["rows"]}
        # Measure-token numeric columns must NEVER be misclassified as identifiers
        self.assertEqual(by_hdr["POLICY_PREMIUM_AMOUNT"][1], "DECIMAL")
        self.assertEqual(by_hdr["POLICY_PREMIUM_AMOUNT"][8], "6001.50")
        self.assertEqual(by_hdr["CLAIM_COUNT_NO"][1], "DECIMAL")
        self.assertEqual(by_hdr["CLAIM_COUNT_NO"][8], "60")
        self.assertEqual(by_hdr["KOD_TUTARI"][1], "DECIMAL")
        self.assertEqual(by_hdr["KOD_TUTARI"][8], "1500.00")
        self.assertEqual(by_hdr["ID_SHARE"][1], "DECIMAL")
        self.assertEqual(by_hdr["ID_SHARE"][8], "1.00")

        # Identifiers must classify as TEXT_CODE with suppressed numeric metrics
        for id_col in ("POLICE_NO", "LONG_ACCOUNT_REF", "TCKN", "EXPLICIT_CODE"):
            self.assertEqual(by_hdr[id_col][1], "TEXT_CODE", id_col)
            self.assertIsNone(by_hdr[id_col][4], id_col)
            self.assertIsNone(by_hdr[id_col][8], id_col)

        # Date column
        self.assertEqual(by_hdr["HASAR_TARIHI"][1], "DATE")
        self.assertEqual(by_hdr["HASAR_TARIHI"][4], "2025-01-15")
        self.assertEqual(by_hdr["HASAR_TARIHI"][7], "2025-03-10")
        self.assertIsNone(by_hdr["HASAR_TARIHI"][8])

        # Schema override beats header heuristic both ways (force numeric vs force identifier)
        override_schemas = {
            "POLICE_NO": {"role": "amount", "data_type": "DECIMAL", "preserve_text_code": False},
            "CUSTOM_TAG": {"role": "identifier", "data_type": "TEXT_CODE", "preserve_text_code": True},
        }
        ov_headers = ["POLICE_NO", "CUSTOM_TAG"]
        ov_rows = [["100", "900"], ["200", "901"]]
        ov_or = or_an.a1_profile(ov_headers, ov_rows, column_schemas=override_schemas)
        ov_st = st_an.a1_profile(ov_headers, ov_rows, column_schemas=override_schemas)
        self.assertEqual(ov_or["provenance_hash"], ov_st["provenance_hash"])
        ov_map = {r[0]: r for r in ov_st["rows"]}
        self.assertEqual(ov_map["POLICE_NO"][1], "DECIMAL")
        self.assertEqual(ov_map["POLICE_NO"][8], "300")
        self.assertEqual(ov_map["CUSTOM_TAG"][1], "TEXT_CODE")
        self.assertIsNone(ov_map["CUSTOM_TAG"][8])

    def test_three_way_excel_com_parity_and_xlsx_roundtrip(self) -> None:
        xlsm = _resolve_xlsm()
        if not (EXCEL_PYTHON.is_file() and xlsm is not None):
            self.skipTest("Native Excel COM or built .xlsm not available")

        headers = [
            "POLICY_PREMIUM_AMOUNT",
            "CLAIM_COUNT_NO",
            "KOD_TUTARI",
            "ID_SHARE",
            "POLICE_NO",
            "LONG_ACCOUNT_REF",
            "TCKN",
            "EXPLICIT_CODE",
            "HASAR_TARIHI",
        ]
        rows = [
            ["1000.25", "10", "500.50", "0.25", "00012345", "123456789012345678", "10000000146", "42", "2025-01-15"],
            ["2000.50", "20", "750.25", "0.50", "00012346", "123456789012345679", "10000000238", "43", "2025-02-20"],
            ["3000.75", "30", "249.25", "0.25", "00012347", "123456789012345680", "10000000310", "44", "2025-03-10"],
        ]
        schemas = {"EXPLICIT_CODE": {"role": "identifier", "data_type": "TEXT_CODE", "preserve_text_code": True}}
        or_res = or_an.a1_profile(headers, rows, column_schemas=schemas)
        st_res = st_an.a1_profile(headers, rows, column_schemas=schemas)
        self.assertEqual(or_res["provenance_hash"], st_res["provenance_hash"])

        # Also verify Studio's reader preserves leading zeros and 18-digit refs from a real .xlsx
        with tempfile.TemporaryDirectory() as td_s:
            import openpyxl
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Veri"
            ws.append(headers)
            for row in rows:
                out_row = []
                for h, v in zip(headers, row):
                    if h in ("EXPLICIT_CODE", "POLICE_NO", "LONG_ACCOUNT_REF"):
                        out_row.append(str(v))
                    else:
                        out_row.append(v)
                ws.append(out_row)
            for r_idx in range(2, len(rows) + 2):
                for c_idx in (5, 6, 8):
                    ws.cell(row=r_idx, column=c_idx).number_format = "@"
            xlsx_p = Path(td_s) / "fixture.xlsx"
            wb.save(xlsx_p)
            df, _ = read_dataset_df(xlsx_p, "Veri")
            r_hdrs, r_rows = df_to_headers_rows(df)
            self.assertEqual(r_rows[0][headers.index("POLICE_NO")], "00012345")
            self.assertEqual(r_rows[0][headers.index("LONG_ACCOUNT_REF")], "123456789012345678")
            st_xlsx = st_an.a1_profile(r_hdrs, r_rows, column_schemas=schemas)
            st_map_x = {r[0]: r for r in st_xlsx["rows"]}
            self.assertEqual(st_map_x["POLICE_NO"][1], "TEXT_CODE")
            self.assertEqual(st_map_x["LONG_ACCOUNT_REF"][1], "TEXT_CODE")

        proc = subprocess.run(
            [str(EXCEL_PYTHON), "-B", "-c", _EXCEL_A1_PROBE],
            input=json.dumps({
                "xlsm": str(xlsm.resolve()),
                "headers": headers,
                "rows": rows,
                "text_format_headers": ["EXPLICIT_CODE"],
            }),
            text=True,
            capture_output=True,
            timeout=120,
        )
        if proc.returncode != 0:
            self.fail(f"Excel A1 COM probe failed ({proc.returncode}):\nSTDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}")
        excel_res = json.loads(proc.stdout.strip().splitlines()[-1])
        st_map = {r[0]: r for r in st_res["rows"]}

        type_map = {"DECIMAL": "SAYI", "TEXT_CODE": "METIN_KOD", "DATE": "TARIH", "TEXT": "METIN", "EMPTY": "BOS"}
        for h in headers:
            exp_xl_type = type_map[st_map[h][1]]
            self.assertEqual(excel_res[h]["type"], exp_xl_type, f"{h}: {excel_res[h]}")
            self.assertEqual(int(excel_res[h]["distinct"]), st_map[h][3], h)
            if st_map[h][8] is None:
                self.assertIsNone(excel_res[h]["sum"], f"{h} expected suppressed sum, got {excel_res[h]['sum']}")
            else:
                self.assertAlmostEqual(float(excel_res[h]["sum"]), float(Decimal(st_map[h][8])), places=2, msg=h)


if __name__ == "__main__":
    unittest.main()
