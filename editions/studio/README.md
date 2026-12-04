# Reconcilia Studio (`editions/studio/`)

Offline Python desktop edition of **Reconcilia — Actuarial Data Operations**.

Target environment is Windows x64 with approved Python 3.12 or 3.13, an isolated virtual environment and a local offline wheelhouse. See the [team quick start](../../docs/operations/TEAM_QUICK_START.md) for install and launch instructions.

## Selected Core Stack (`pyproject.toml`)

- **Columnar & Parquet Cache:** `polars` + `polars-runtime-32` (`cp311-abi3`)
- **Excel Ingestion:** `fastexcel` (`cp310-abi3`, Rust Calamine)
- **Excel Generation:** `XlsxWriter` (streaming constant-memory `.xlsx`)
- **Controlled Preserve & Update:** `openpyxl` (strictly gated by `K17` OOXML structural scan)
- **Audit & Journal Store:** Python stdlib `sqlite3` (WAL mode)
- **Desktop UI:** `PySide6-Essentials` with Overview, Transfer, Analytics, History, Sets, Settings and Help in Turkish, English and French.
