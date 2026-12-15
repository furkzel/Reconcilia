# Third-Party Dependency & Attribution Notice

This notice documents the third-party components evaluated for **Reconcilia Studio** and Windows Excel test automation. **No third-party source code or binary wheels are vendored in this Git repository.**

## Reconcilia Studio Runtime Dependencies (Target Stack)

| Package | Upstream License | Notes & Corporate Compliance Requirements |
|---|---|---|
| `polars` / `polars-runtime-32` | **MIT** | Permissive; retain copyright & MIT permission notice in binary distributions. |
| `fastexcel` (calamine bindings) | **MIT** | Permissive; retain copyright & MIT permission notice in distributions. |
| `XlsxWriter` | **BSD-2-Clause** | Permissive; retain copyright & BSD-2-Clause notice in distributions. |
| `openpyxl` + `et-xmlfile` | **MIT** | Permissive; retain copyright & MIT notice in distributions. |
| `PySide6-Essentials` / `shiboken6` | **LGPL-3.0-only** | **REQUIRED COMPLIANCE REVIEW:** Distributions bundling PySide6/Qt6 must comply with LGPL v3 obligations (dynamic linking of Qt libraries, preserving user ability to relink/replace LGPL components, providing LGPL license text and Qt source offer/notice) or procure a commercial Qt license. |

## Development & Windows Excel Automation Tooling (Non-Runtime)

| Package | Upstream License | Scope |
|---|---|---|
| `pywin32` | **PSF-2.0** | Windows COM automation for `editions/excel/tools/` build and E2E test harness only. |
| `pytest`, `jsonschema` | **MIT** | Development verification and contract schema test tooling only. |
