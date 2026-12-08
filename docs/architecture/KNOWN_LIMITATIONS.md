# Known Limitations & Scope Boundaries — Reconcilia v2.0

## Accepted Operational & Platform Boundaries

1. **VBA Engine vs Studio/Oracle Financial Precision Bounds:**
   - Excel cell `Double` and `WorksheetFunction` display remain capped at IEEE-754 15 significant digits; Excel VBA `Decimal` (`CDec`) supports up to 28–29 significant digits. `K06` and `K19` flag 16+ digit identifiers unless stored as explicit text (`@` + `preserve_text_code`).
   - **Reconcilia Studio** and **Reference Oracle** serialize finite `Decimal` values exactly without context-precision truncation (within `|exponent|, |adjusted| <= 1000`) and fail closed (`ValueError`) on non-finite or out-of-bounds values rather than silently rounding.
2. **VBA Protection Trust Boundary (`Reconcilia Excel`):**
   - `UserInterfaceOnly:=True` worksheet protection guards against accidental UI edits (`NEW-03`), not a local user with raw binary write permissions to the `.xlsm` file. Authoritative tamper detection relies on `SHA-256` canonical fingerprints (`K24`, `K29`, `AUDIT_HEAD`) and, in higher-assurance workflows, **Reconcilia Studio**.
3. **Preserve & Update OOXML Scope Gate (`K17`, `Reconcilia Studio`):**
   - `Preserve & Update` mode (`.xlsx` in-place append via `openpyxl`) intentionally **blocks** (`K17_UNSUPPORTED_OBJECTS`) workbooks containing VBA macros (`vbaProject.bin`), pivot tables, charts, query tables, external links, defined names, comments, workbook/sheet protection, or XML `<!DOCTYPE`/`<!ENTITY` injections (`XXE`), preventing silent feature destruction. Operators must use `Generate` mode or **Reconcilia Excel** for complex macro/pivot workbooks.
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
