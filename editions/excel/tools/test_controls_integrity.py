"""Native Excel COM regression tests for K01-K30 control-result integrity."""
from __future__ import annotations

import argparse
import datetime as dt
import shutil
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import xlauto  # noqa: E402

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

EXPECTED_CODES = [f"K{i:02d}" for i in range(1, 31)]


def _read_catalog(wb) -> dict[str, dict]:
    ws = wb.Worksheets("Kontroller")
    out: dict[str, dict] = {}
    for idx in range(30):
        r = 6 + idx
        code = str(ws.Cells(r, 2).Value or "").strip()
        raw_status = str(ws.Cells(r, 6).Value or "").strip()
        status = raw_status
        for token in ("NOT_APPLICABLE", "NOT_RUN", "PASS", "WARN", "BLOCK", "ERROR"):
            if token in raw_status:
                status = token
                break
        out[code] = {
            "row": r,
            "code": code,
            "name": str(ws.Cells(r, 3).Value or "").strip(),
            "phase": str(ws.Cells(r, 4).Value or "").strip(),
            "severity": str(ws.Cells(r, 5).Value or "").strip(),
            "status": status,
            "raw_status": raw_status,
            "findings": int(ws.Cells(r, 7).Value or 0),
            "desc": str(ws.Cells(r, 8).Value or "").strip(),
            "evidence": str(ws.Cells(r, 9).Value or "").strip(),
        }
    return out


def _make_workbooks(xl, work: Path):
    wb_src = xl.Workbooks.Add()
    ws_s = wb_src.Worksheets(1)
    ws_s.Name = "Kaynak"
    ws_s.Range("A1:G1").Value = [["POL NO", "HASAR TARIHI", "IHBAR TARIHI", "TUTAR", "SIRKET", "PB", "ACIKLAMA"]]
    rows = []
    base = dt.datetime(2026, 3, 1)
    for i in range(12):
        rows.append([
            f"{i + 1:06d}",
            base - dt.timedelta(days=10 + i),
            base - dt.timedelta(days=2 + i),
            round(1000.0 + i * 25.5, 2),
            "AXA" if i % 2 == 0 else "MAPFRE",
            "TRY",
            f"kayit {i + 1}",
        ])
    ws_s.Range("A2:A13").NumberFormat = "@"
    ws_s.Range("A2:G13").Value = rows
    ws_s.Range("B2:C13").NumberFormat = "dd.mm.yyyy"
    ws_s.Range("D2:D13").NumberFormat = "#,##0.00"
    src_path = work / "kaynak.xlsx"
    wb_src.SaveAs(str(src_path), FileFormat=51)

    wb_mst = xl.Workbooks.Add()
    ws_m = wb_mst.Worksheets(1)
    ws_m.Name = "Ana"
    ws_m.Range("A1:G1").Value = [["POLICE NO", "HASAR TARIHI", "IHBAR TARIHI", "TUTAR", "SIRKET", "PB", "ACIKLAMA"]]
    ws_m.Range("A2:A6").NumberFormat = "@"
    m_rows = [
        [f"{900 + i:06d}", dt.datetime(2025, 1, 1 + i), dt.datetime(2025, 1, 5 + i), 500.0 + i,
         "AXA" if i % 2 == 0 else "MAPFRE", "TRY", "onceki"]
        for i in range(5)
    ]
    ws_m.Range("A2:G6").Value = m_rows
    ws_m.Range("B2:C6").NumberFormat = "dd.mm.yyyy"
    ws_m.Range("D2:D6").NumberFormat = "#,##0.00"
    mst_path = work / "ana.xlsx"
    wb_mst.SaveAs(str(mst_path), FileFormat=51)
    return wb_src, ws_s, wb_mst, ws_m


def _panel_row(pnl, prefix: str) -> int:
    for r in range(29, 45):
        v = str(pnl.Cells(r, 1).Value or "")
        if v.startswith(prefix):
            return r
    raise LookupError(f"Panel row for {prefix!r} not found")


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--panel", required=True, type=Path)
    args = ap.parse_args()

    work = Path(tempfile.mkdtemp(prefix="rec_ctrl_int_"))
    panel_copy = work / "Reconcilia_ControlsTest.xlsm"
    shutil.copy2(args.panel, panel_copy)

    with xlauto.ExcelSession() as s:
        wb = s.xl.Workbooks.Open(str(panel_copy.resolve()))
        try:
            comp = wb.VBProject.VBComponents.Add(1)
            comp.Name = "ControlTestHarness"
            comp.CodeModule.AddFromString(
                "Option Explicit\n"
                "Public Sub InjectErrorState()\n"
                "    KontrolCalismaBaslat 1, \"err-run-0001\", \"PREFLIGHT\", \"\"\n"
                "    KontrolSonucYaz 1, \"K27\", \"PREFLIGHT\", \"ERROR\", 1, \"Simule edilen kapasite okuma hatasi\", \"\", \"err-run-0001\"\n"
                "    KontrolKataloguYaz\n"
                "End Sub\n"
            )
            ok, msg = xlauto.compile_project(s, wb)
            assert ok, f"VBA compile failed: {msg}"

            # 1. Fresh state: ZERO false-green PASS allowed
            s.run(wb, "DenetimSessiz")
            cat_fresh = _read_catalog(wb)
            assert list(cat_fresh.keys()) == EXPECTED_CODES, list(cat_fresh.keys())
            for code in EXPECTED_CODES:
                st = cat_fresh[code]["status"]
                if code in ("K17", "K20", "K22"):
                    assert st == "NOT_APPLICABLE", (code, st)
                else:
                    assert st == "NOT_RUN", f"Fresh {code} must be NOT_RUN, got {cat_fresh[code]}"

            # The stored audit text must match the text hashed by OlayYaz.
            # Profile and set messages can start with a literal apostrophe.
            rpr = wb.Worksheets("Rapor")
            for description, decision in (("'Test profili' kaydedildi", "=1+1"), ("0000123", "'Onay'")):
                row = s.run(wb, "OlayYaz", "AUDIT_TEST", 1, 0, 0, description, decision)
                assert row >= 2
                assert rpr.Cells(row, 7).Value2 == description
                assert rpr.Cells(row, 8).Value2 == decision
                assert not rpr.Range(rpr.Cells(row, 7), rpr.Cells(row, 8)).HasFormula

            # Configure valid source + target (without mapping PB or extended dates first)
            wb_src, ws_s, wb_mst, ws_m = _make_workbooks(s.xl, work)
            pnl = wb.Worksheets("Panel")
            pnl.Cells(10, 3).Value = wb_src.Name
            pnl.Cells(11, 3).Value = "Kaynak"
            pnl.Cells(14, 3).Value = wb_mst.Name
            pnl.Cells(15, 3).Value = "Ana"
            pnl.Cells(16, 3).Value = "Sayfanin en alti"
            pnl.Cells(8, 3).Value = "Evet"
            s.run(wb, "Yenile")

            pnl.Cells(_panel_row(pnl, "A - POL NO"), 3).Value = "A - POLICE NO"
            pnl.Cells(_panel_row(pnl, "B - HASAR TARIHI"), 3).Value = "B - HASAR TARIHI"
            pnl.Cells(_panel_row(pnl, "C - IHBAR TARIHI"), 3).Value = "C - IHBAR TARIHI"
            pnl.Cells(_panel_row(pnl, "D - TUTAR"), 3).Value = "D - TUTAR"
            pnl.Cells(_panel_row(pnl, "E - SIRKET"), 3).Value = "E - SIRKET"
            pnl.Cells(_panel_row(pnl, "G - ACIKLAMA"), 3).Value = "G - ACIKLAMA"
            pnl.Cells(19, 3).Value = "D - TUTAR"
            pnl.Cells(20, 3).Value = "B - HASAR TARIHI"
            pnl.Cells(21, 3).Value = "C - IHBAR TARIHI"
            pnl.Cells(22, 3).Value = "A - POLICE NO"
            pnl.Cells(23, 3).Value = "E - SIRKET"
            pnl.Cells(24, 3).Value = "31.12.2026"

            # 2. Clean OnKontrol: commit controls K13/K24/K30 must stay NOT_RUN!
            s.run(wb, "OnKontrol")
            cat_pre = _read_catalog(wb)
            for code in ("K01", "K02", "K03", "K04", "K05", "K07", "K08", "K09", "K10",
                         "K11", "K12", "K14", "K15", "K16", "K19", "K21", "K25", "K26", "K27", "K28", "K29"):
                assert cat_pre[code]["status"] == "PASS", (code, cat_pre[code])
            assert cat_pre["K06"]["status"] == "WARN", cat_pre["K06"]
            for code in ("K17", "K18", "K20", "K22", "K23"):
                assert cat_pre[code]["status"] == "NOT_APPLICABLE", (code, cat_pre[code])
            for code in ("K13", "K24", "K30"):
                assert cat_pre[code]["status"] == "NOT_RUN", f"Commit control {code} leaked status after preflight: {cat_pre[code]}"

            # 3a. K15 BLOCK (uneven columns in Sutunun kendi sonu)
            ws_m.Cells(7, 2).Value = dt.datetime(2025, 2, 1)  # col B ends at 7, col A ends at 6
            pnl.Cells(16, 3).Value = "Sutunun kendi sonu"
            s.run(wb, "OnKontrol")
            cat_k15 = _read_catalog(wb)
            assert cat_k15["K15"]["status"] == "BLOCK" and cat_k15["K15"]["findings"] >= 1, cat_k15["K15"]
            ws_m.Cells(7, 2).Value = None
            pnl.Cells(16, 3).Value = "Sayfanin en alti"

            # 3b. K18 BLOCK (mixed currencies USD vs TRY)
            r_pb = _panel_row(pnl, "F - PB")
            pnl.Cells(r_pb, 3).Value = "F - PB"
            ws_s.Cells(3, 6).Value = "USD"
            s.run(wb, "OnKontrol")
            cat_k18 = _read_catalog(wb)
            assert cat_k18["K18"]["status"] == "BLOCK" and cat_k18["K18"]["findings"] >= 1, cat_k18["K18"]
            ws_s.Cells(3, 6).Value = "TRY"
            s.run(wb, "OnKontrol")
            assert _read_catalog(wb)["K18"]["status"] == "PASS"

            # 3c. K19 BLOCK (unparseable amount text)
            ws_s.Cells(4, 4).Value = "BOZUK_TUTAR"
            s.run(wb, "OnKontrol")
            cat_k19 = _read_catalog(wb)
            assert cat_k19["K19"]["status"] == "BLOCK" and cat_k19["K19"]["findings"] >= 1, cat_k19["K19"]
            ws_s.Cells(4, 4).Value = 1051.0

            # 3d. K21 WARN (escaped formula trigger) & BLOCK (dangerous formula)
            ws_s.Cells(5, 7).Value = "\u00A0=CMD|calc"
            s.run(wb, "OnKontrol")
            cat_k21w = _read_catalog(wb)
            assert cat_k21w["K21"]["status"] == "WARN" and cat_k21w["K21"]["findings"] == 1, cat_k21w["K21"]
            ws_s.Cells(5, 7).Formula = '=HYPERLINK("https://example.invalid","x")'
            r_ack = _panel_row(pnl, "G - ACIKLAMA")
            pnl.Cells(r_ack, 5).Value = "FORMUL"
            s.run(wb, "OnKontrol")
            cat_k21b = _read_catalog(wb)
            assert cat_k21b["K21"]["status"] == "BLOCK" and cat_k21b["K21"]["findings"] >= 1, cat_k21b["K21"]
            pnl.Cells(r_ack, 5).Value = ""
            ws_s.Cells(5, 7).Value = "kayit 4"

            # 3e. K28 BLOCK (tolerance out of [0, 0.01])
            ayar = wb.Worksheets("Ayarlar")
            tol_row = next(r for r in range(6, 26) if str(ayar.Cells(r, 2).Value or "") == "K7_TOLERANS")
            ayar.Cells(tol_row, 4).Value = 0.5
            s.run(wb, "OnKontrol")
            cat_k28 = _read_catalog(wb)
            assert cat_k28["K28"]["status"] == "BLOCK" and cat_k28["K28"]["findings"] >= 1, cat_k28["K28"]
            # Also verify checks downstream of PlanHazirla did not run after K28 abort
            assert cat_k28["K19"]["status"] == "NOT_RUN", cat_k28["K19"]
            ayar.Cells(tol_row, 4).Value = 0.005

            # 4. Commit now saves under the lock and checks a separate disk read-back.
            s.run(wb, "OnKontrol")
            s.run(wb, "Aktar")
            cat_commit = _read_catalog(wb)
            assert cat_commit["K13"]["status"] == "PASS" and cat_commit["K13"]["phase"] == "COMMIT", cat_commit["K13"]
            assert cat_commit["K24"]["status"] == "PASS" and "SHA256=" in cat_commit["K24"]["evidence"], cat_commit["K24"]
            assert cat_commit["K29"]["status"] == "PASS", cat_commit["K29"]
            assert cat_commit["K30"]["status"] == "PASS" and cat_commit["K30"]["phase"] == "COMMIT", cat_commit["K30"]
            assert "SHA-256" in cat_commit["K30"]["evidence"] and wb_mst.Saved, cat_commit["K30"]

            # 5. Stale invalidation after panel edit and Ayarlar edit
            pnl.Cells(24, 3).Value = "30.11.2026"
            s.run(wb, "KontrolKataloguYaz")
            cat_stale1 = _read_catalog(wb)
            assert "BAYAT" in str(wb.Worksheets("Kontroller").Cells(4, 2).Value or "")
            for code in EXPECTED_CODES:
                if code in ("K17", "K20", "K22"):
                    assert cat_stale1[code]["status"] == "NOT_APPLICABLE", cat_stale1[code]
                elif code == "K29":
                    assert cat_stale1[code]["status"] == "PASS", cat_stale1[code]
                else:
                    assert cat_stale1[code]["status"] == "NOT_RUN", f"Stale {code} did not invalidate: {cat_stale1[code]}"

            pnl.Cells(24, 3).Value = "31.12.2026"
            s.run(wb, "OnKontrol")
            ayar.Cells(tol_row, 4).Value = 0.004
            s.run(wb, "KontrolKataloguYaz")
            cat_stale2 = _read_catalog(wb)
            for code in ("K01", "K15", "K18", "K19", "K28"):
                assert cat_stale2[code]["status"] == "NOT_RUN", f"Ayarlar stale missed {code}: {cat_stale2[code]}"

            # 6. ERROR state rendering & K29 audit-chain tamper detection
            s.run(wb, "InjectErrorState")
            cat_err = _read_catalog(wb)
            assert cat_err["K27"]["status"] == "ERROR" and cat_err["K27"]["findings"] == 1, cat_err["K27"]

            rpr = wb.Worksheets("Rapor")
            wb.Run if False else None
            rpr.Unprotect()
            rpr.Cells(2, 7).Value = "KURCALANMIS_DENETIM_OLAYI"
            rpr.Protect(UserInterfaceOnly=True)
            s.run(wb, "KontrolKataloguYaz")
            cat_tamper = _read_catalog(wb)
            assert cat_tamper["K29"]["status"] == "BLOCK" and cat_tamper["K29"]["findings"] >= 1, cat_tamper["K29"]

            wb_src.Close(False)
            wb_mst.Close(False)
            print("Excel K01-K30 control-result integrity tests passed (all 30 controls verified)")
            return 0
        finally:
            wb.Close(False)


if __name__ == "__main__":
    raise SystemExit(main())
