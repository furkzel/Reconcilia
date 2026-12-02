# Reconcilia Studio (`editions/studio/`)

Offline Python desktop edition of **Reconcilia — Actuarial Data Operations**.

Target environment: Corporate Windows x64, Python `3.12`–`3.15`, isolated virtual environment / offline wheelhouse.

## Selected Core Stack (`pyproject.toml`)

- **Columnar & Parquet Cache:** `polars` + `polars-runtime-32` (`cp311-abi3`)
- **Excel Ingestion:** `fastexcel` (`cp310-abi3`, Rust Calamine)
- **Excel Generation:** `XlsxWriter` (streaming constant-memory `.xlsx`)
- **Controlled Preserve & Update:** `openpyxl` (strictly gated by `K17` OOXML structural scan)
- **Audit & Journal Store:** Python stdlib `sqlite3` (WAL mode)
- **Desktop UI:** `PySide6-Essentials` (`cp310-abi3`, 9 native views, bilingual `tr-TR` / `en-US`)

Full production implementation begins in Master Prompt II (`WP-06`–`WP-08`).
