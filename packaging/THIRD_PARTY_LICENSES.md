# Third-Party Licenses & Notices — Reconcilia v2.0

## Reconcilia Excel
- Zero external runtime dependencies. Runs strictly on native Microsoft Excel VBA + Windows desktop host.

## Reconcilia Studio Runtime Dependencies

| Package | Version | License | Role |
| :--- | :--- | :--- | :--- |
| `polars` / `polars-runtime-32` | `2.2.0` | MIT | High-throughput CSV/Parquet & columnar analytics engine |
| `fastexcel` | `0.21.0` | MIT | Calamine-based fast OOXML/XLSB reader |
| `XlsxWriter` | `3.3.5` | BSD-2-Clause | Streaming `.xlsx` workbook generator (Mode 1) |
| `openpyxl` | `3.1.5` | MIT | K17-gated safe OOXML workbook updater (Mode 2) |
| `et-xmlfile` | `2.0.0` | MIT | XML streaming helper for `openpyxl` |
| `PySide6-Essentials` | `6.12.1` | LGPL-3.0-only | Offline Qt desktop UI (without Chromium/WebEngine) |
| `shiboken6` | `6.12.1` | LGPL-3.0-only | Qt Python binding runtime |

## LGPL-3.0-only Compliance Notice (`PySide6-Essentials` & `shiboken6`)

- `PySide6-Essentials` and `shiboken6` are distributed unmodified as standalone dynamic-linking Python wheels (`pyside6_essentials-6.12.1-cp310-abi3-win_amd64.whl`, `shiboken6-6.12.1-cp310-abi3-win_amd64.whl`) inside the offline wheelhouse.
- Reconcilia Studio (`reconcilia_studio`) is separate application Python code (All Rights Reserved; formal copyright ownership, licensing terms, and redistribution rights pending per `LICENSE_NOTICE.md`) importing those libraries dynamically at runtime; no static linking or binary modification is performed.
- End users retain full rights under LGPL-3.0 to replace, upgrade, or relink the unmodified Qt/`PySide6-Essentials`/`shiboken6` wheels in the target virtual environment. Full Qt LGPL-3.0 license texts ship inside the installed wheel `.dist-info/licenses/` metadata directories.
- **Compliance status:** Formal LGPL-3.0 compliance review (source offer / relinking verification / commercial Qt license determination) remains pending organizational legal approval prior to external distribution.
