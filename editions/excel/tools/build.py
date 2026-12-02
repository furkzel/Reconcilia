"""
build.py - inject src/ into an Excel workbook, compile it, optionally run the
bootstrapper, and save an .xlsm.

Requirements: Windows, Excel, pywin32, and in Excel
  File > Options > Trust Center > Macro Settings >
  "Trust access to the VBA project object model" (AccessVBOM = 1).

Examples
--------
  # Fresh workbook, built from scratch and set up (Panel, Rapor, Kilavuz ...)
  python editions/excel/tools/build.py --new dist/Reconcilia_Excel.xlsm

  # Upgrade an existing legacy workbook. The input is NEVER modified; a copy is
  # written to --out and SifirdanKur migrates the panel inside the copy.
  python editions/excel/tools/build.py --upgrade path/to/legacy.xlsm --out dist/Reconcilia_upgraded.xlsm

  # Only check that every source file is pure ASCII and passes static gates
  python editions/excel/tools/build.py --check

Exit code 0 = success, 1 = failure (compile error, missing setup, ...).
"""
from __future__ import annotations

import argparse
import os
import shutil
import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from source_checks import SRC, check_sources, check_contrast, check_ascii  # noqa: E402

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass


def clean_log_sheets(s, wb) -> None:
    """A distribution workbook ships with header-only Rapor and Gecmis: the
    KURULUM row written by SifirdanKur carries the builder's user names.
    The hidden Bellek sheet (notifications, pre-check fingerprints) is
    emptied for the same reason; Yedek must not exist in a new workbook."""
    names = [ws.Name for ws in wb.Worksheets]
    for name in ("Rapor", "Gecmis", "Bellek"):
        if name not in names:
            continue
        ws = wb.Worksheets(name)
        ws.Unprotect()
        last = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
        if last >= 2:
            ws.Range(ws.Cells(2, 1), ws.Cells(last, ws.UsedRange.Columns.Count)).EntireRow.Delete()
    s.run(wb, "DenetimSessiz")
    s.run(wb, "KorumalariUygula")


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    g = ap.add_mutually_exclusive_group(required=True)
    g.add_argument("--new", metavar="OUT.xlsm", help="create a new workbook")
    g.add_argument("--upgrade", metavar="IN.xlsm", help="upgrade a copy of an existing workbook")
    g.add_argument("--check", action="store_true", help="run portable source checks")
    ap.add_argument("--out", metavar="OUT.xlsm", help="output path for --upgrade")
    ap.add_argument("--no-setup", action="store_true", help="do not run SifirdanKur after injecting")
    ap.add_argument("--visible", action="store_true", help="show the Excel window while building")
    ap.add_argument("--src", metavar="DIR", default=None,
                    help="VBA source folder (default: src/). Used by the tests to build an older layout.")
    ap.add_argument("--historical-source", action="store_true",
                    help="ASCII-only gate for a pinned historical --src migration fixture")
    args = ap.parse_args(argv)
    if args.historical_source and not args.src:
        ap.error("--historical-source requires --src")

    src_dir = Path(args.src).resolve() if args.src else SRC
    if args.new:
        # Excel inherits this environment: the Denetim stamp shows a neutral name
        os.environ["USERNAME"] = "AKTUERYA"
        os.environ["USER"] = "AKTUERYA"
    problems = check_ascii(src_dir) if args.historical_source else check_sources(src_dir)
    if not problems and not args.historical_source:
        problems.extend(check_contrast(src_dir))
        from vba_lint import lint  # portable static compile checks
        problems.extend(lint(src_dir))
    if problems:
        print("SOURCE CHECK FAILED:")
        print("\n".join(problems))
        return 1
    print("source checks: ok")
    if args.check:
        return 0

    import xlauto  # Windows/COM is needed only for workbook operations.

    if args.upgrade:
        src_wb = Path(args.upgrade).resolve()
        if not args.out:
            ap.error("--upgrade needs --out")
        out = Path(args.out).resolve()
        if out == src_wb:
            ap.error("--out must differ from the input (the input is never modified)")
        out.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(src_wb, out)
    else:
        out = Path(args.new).resolve()
        out.parent.mkdir(parents=True, exist_ok=True)
        if out.exists():
            out.unlink()

    with xlauto.ExcelSession(visible=args.visible) as s:
        if args.upgrade:
            wb = s.xl.Workbooks.Open(str(out), UpdateLinks=0)
        else:
            wb = s.xl.Workbooks.Add()
            # keep a single sheet; SifirdanKur names/creates the rest
            while wb.Worksheets.Count > 1:
                wb.Worksheets(wb.Worksheets.Count).Delete()

        for line in xlauto.inject_sources(wb, src_dir):
            print("  " + line)

        ok, msgs = xlauto.compile_project(s, wb)
        print("compile:", "ok" if ok else "FAILED")
        if not ok:
            print(msgs)
            others = [c.Name for c in wb.VBProject.VBComponents
                      if c.Type in (xlauto.VBEXT_STD, xlauto.VBEXT_CLASS)
                      and not xlauto._is_project_component(c.Name)]
            if others:
                print("Other (non-project) modules in this workbook that may reference removed v33 code:",
                      ", ".join(others))
            return 1

        if not args.no_setup:
            t0 = time.time()
            s.run(wb, "SifirdanKur", timeout=900)
            print(f"SifirdanKur: done in {time.time() - t0:.1f}s")
            print(s.watcher.dump())
            names = [ws.Name for ws in wb.Worksheets]
            print("sheets:", names)
            if "Panel" not in names:
                print("SETUP FAILED: no Panel sheet")
                return 1

        if not args.upgrade and not args.no_setup:
            clean_log_sheets(s, wb)
        if args.upgrade:
            wb.Save()
        else:
            xlauto.scrub_personal_info(wb)
            wb.SaveAs(str(out), FileFormat=xlauto.XL_OPENXML_MACRO)
        print("saved:", out)
    if not args.upgrade:
        xlauto.strip_package_identity(out)
    return 0


if __name__ == "__main__":
    sys.exit(main())
