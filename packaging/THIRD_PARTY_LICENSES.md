# Third-Party Licenses & Notices — Reconcilia v2.0.0rc5

## Reconcilia Excel
- Zero external runtime dependencies. Runs strictly on native Microsoft Excel VBA + Windows desktop host.

## Reconcilia Studio Runtime Dependencies (`wheels.zip`)

| Package | Version | ABI / Platform Tag | Supported Python | License | Role |
| :--- | :--- | :--- | :--- | :--- | :--- |
| `polars` | `2.2.0` | `py3-none-any` | `>=3.11` (`3.12, 3.13, 3.15`) | MIT | Columnar dataframe & analytics API |
| `polars-runtime-32` | `2.2.0` | `cp311-abi3-win_amd64` | `>=3.11` (`3.12, 3.13, 3.15`) | MIT | Native Rust/Polars runtime |
| `fastexcel` | `0.21.0` | `cp310-abi3-win_amd64` | `>=3.10` (`3.12, 3.13, 3.15`) | MIT | Calamine-based fast OOXML/XLSB reader |
| `XlsxWriter` | `3.3.5` | `py3-none-any` | `>=3.8` (`3.12, 3.13, 3.15`) | BSD-2-Clause | Streaming `.xlsx` workbook generator (Mode 1) |
| `openpyxl` | `3.1.5` | `py2.py3-none-any` | `>=3.8` (`3.12, 3.13, 3.15`) | MIT | K17-gated safe OOXML workbook updater (Mode 2) |
| `et-xmlfile` | `2.0.0` | `py3-none-any` | `>=3.8` (`3.12, 3.13, 3.15`) | MIT | XML streaming helper for `openpyxl` |
| `PySide6-Essentials` | `6.12.1` | `cp310-abi3-win_amd64` | `<3.16,>=3.10` (`3.12, 3.13, 3.15`) | LGPL-3.0-only | Offline Qt desktop UI (without WebEngine) |
| `shiboken6` | `6.12.1` | `cp310-abi3-win_amd64` | `<3.16,>=3.10` (`3.12, 3.13, 3.15`) | LGPL-3.0-only | Qt Python binding runtime |

## LGPL-3.0-only Compliance Materials (`PySide6-Essentials` & `shiboken6`)

- `PySide6-Essentials` and `shiboken6` are distributed unmodified inside `wheels.zip` as standalone dynamic-linking Python wheels (`pyside6_essentials-6.12.1-cp310-abi3-win_amd64.whl`, `shiboken6-6.12.1-cp310-abi3-win_amd64.whl`).
- Reconcilia Studio (`reconcilia_studio`) is separate application Python code (see `LICENSE_NOTICE.md`) importing those libraries dynamically inside the isolated `.venv`; no static linking or upstream Qt modification is performed.
- `wheels.zip` explicitly bundles verbatim `licenses/LGPL-3.0.txt`, `licenses/GPL-3.0.txt`, and `LGPL_SOURCE_OFFER.txt` documenting end-user rights to replace/relink LGPL wheels in `.venv` and linking the official Qt 6.12.1 / PySide6 6.12.1 Corresponding Source archives (with 3-year written source offer on request).
- Upstream permissive license files for `polars`, `polars-runtime-32`, `fastexcel`, `XlsxWriter`, `openpyxl`, and `et-xmlfile` are bundled alongside in `wheels.zip` under `licenses/`.
- Organizational note: Managed corporate environments whose internal legal policies disallow LGPL-3.0 runtime distribution without internal counsel approval must complete that internal legal review prior to enterprise rollout.
