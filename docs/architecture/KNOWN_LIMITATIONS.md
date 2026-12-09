# Known Limitations & Scope Boundaries — Reconcilia v2.0.1

## Accepted Operational & Platform Boundaries

1. **VBA Engine vs Studio/Oracle Financial Precision Bounds:**
   - Excel cell `Double` and `WorksheetFunction` display remain capped at IEEE-754 15 significant digits; Excel VBA `Decimal` (`CDec`) supports up to 28–29 significant digits. `K06` and `K19` flag 16+ digit identifiers unless stored as explicit text (`@` + `preserve_text_code`).
   - **Reconcilia Studio** and **Reference Oracle** serialize finite `Decimal` values exactly without context-precision truncation (within `|exponent|, |adjusted| <= 1000`) and fail closed (`ValueError`) on non-finite or out-of-bounds values rather than silently rounding.
2. **VBA Protection Trust Boundary (`Reconcilia Excel`):**
   - `UserInterfaceOnly:=True` worksheet protection guards against accidental UI edits (`NEW-03`), not a local user with raw binary write permissions to the `.xlsm` file. Authoritative tamper detection relies on `SHA-256` canonical fingerprints (`K24`, `K29`, `AUDIT_HEAD`) and, in higher-assurance workflows, **Reconcilia Studio**.
3. **Append to Existing Sheet — Capability Gate (`K17`, `Reconcilia Studio`):**
   - Studio decides from what the append would affect on the selected sheet, not from a workbook-wide feature list. **Blocked** (`K17` = `BLOCK`, with a specific reason and a safe alternative): unsafe or malformed packages, digital signatures, ActiveX controls, embedded OLE objects, a write-reservation password, a protected target sheet, a refreshable query table on the target sheet, tables with a totals row or calculated columns that touch the append area, and written columns that fall outside a touching table or filter.
   - **Preserved byte-for-byte and verified after the write:** charts, drawings, pivot tables (not refreshed), defined names (references are not extended), comments, external links (never refreshed), macros (never run), and all other sheets including protected ones.
   - **Extended to the new rows:** table ranges and sheet filter ranges that end on the last row, including the hidden `_FilterDatabase` name.
   - **Not extended to the new rows:** conditional formatting, data validation, defined names and pivot-table sources. Review them in Excel after an append if they must cover new rows.
   - **`calcChain` is removed** from the saved package and rebuilt by Excel when the workbook is next opened.
   - **Append only:** update mode adds rows below the last row. It does not insert rows or patch existing cells.
   - **No in-app native Excel writer:** a COM-based writer inside Studio was evaluated and was **not** added. For a workbook Studio cannot update safely, use **Reconcilia Excel** or write to a new output file (the master workbook is then not updated).
   - Everything else about writing is verified by `K24` against the expected output planned before writing (see [TRANSACTION_PROTOCOL.md](TRANSACTION_PROTOCOL.md)).
4. **Excel Workbook Capacity (`K27`):**
   - `.xlsx`/`.xlsm` targets cannot exceed `1,048,576` rows per sheet; `Reconcilia Studio` supports `1M+` rows via its streaming Polars CSV/Parquet path and caps XLSX exports below sheet limits.
5. **Cross-Commit Legacy Upgrade Scenarios (`[9]`, `[11]` in `test_e2e.py`):**
   - Historical `git archive` upgrade tests targeting upstream commits `7924d1f` and `c5ff829` are intentionally skipped inside this independent repository because upstream git history was excluded at campaign genesis.
6. **Headless Qt UI Testing:**
   - Automated PySide6 UI tests run cleanly with `QT_QPA_PLATFORM=offscreen` (`test_ui_smoke.py`, `test_ui_interactions.py`); live desktop screenshots require an interactive session without `QT_QPA_PLATFORM=offscreen`.
7. **Supported Windows x64 Python Versions (`3.12`, `3.13`, `3.15`):**
   - Offline release bundles support verified Windows x64 CPython `3.12`, `3.13`, and `3.15` (`PySide6-Essentials==6.12.1` declares `<3.16,>=3.10`; `polars-runtime-32` uses `cp311-abi3`; `fastexcel`/`shiboken6` use `cp310-abi3`). Python `3.14` and Python `<3.12` or `>=3.16` are explicitly rejected by `Reconcilia.txt` and `Install-ReconciliaStudio.ps1`.
8. **Organizational Code Signing Pending (`RT-25`):**
   - Native `.xlsm` release bundles require organizational code signing (`RT-25`); `Verify-ReleaseSignatures.ps1` and `Publish-ApprovedRelease.ps1` fail closed for unsigned native binaries while first-party plain-text evaluation packages and `wheels.zip` follow their separate published release channels.
9. **Value Representation Boundaries (`K24`, `Reconcilia Studio`):**
   - Excel stores at most 15 significant digits exactly. Values with more than 15 significant digits and dates before 1900-03-01 are not written as numbers or dates; preflight offers to store the column as text. Blank or empty text is stored as blank; formula-like text keeps Excel's quote-prefix and is never altered; date-times are kept to the millisecond; 1904-date-system workbooks are honoured.
   - A cell correction applies only to the transaction's working data. If the source cell changes after the correction was recorded, the correction is rejected and must be removed and reviewed again.
10. **Managed-Workstation User Acceptance Pending:**
    - Reconcilia v2.0.1 has not been accepted on a managed workstation. The test must be run by an authorized user with a synthetic or non-production copy: select files, resolve issues in Studio, approve, transfer, check the receipt and reports, undo, and confirm that the source file is unchanged (procedure in [TEAM_OPERATIONS.md](../operations/TEAM_OPERATIONS.md)).
11. **Performance Figures:** Measured 2.0.1 timings and their method are in `docs/verification/PERFORMANCE_BENCHMARKS.md` §4. Preflight costs about 20% more than 2.0.0 (every output cell is planned exactly); Create-mode peak memory at 100k rows is higher (946 MB vs 668 MB). Sizes above 100k rows were not measured for 2.0.1.
