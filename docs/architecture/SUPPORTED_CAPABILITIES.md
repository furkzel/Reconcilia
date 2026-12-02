# Reconcilia v2.0 — Supported Capabilities & Studio Architecture

---

## 1. Reconcilia Studio Technology Stack Evaluation (Windows x64, Python 3.12–3.15)

Empirical PyPI wheel availability and transitive size audit conducted 2026-12-02:

| Candidate | Latest Version | Python Compatibility (`win_amd64` / `any`) | Transitive Wheel Size | Decision | Justification |
|---|---|---|---|---|---|
| **`polars` + `polars-runtime-32`** | `2.2.0` | `>=3.11`, `cp311-abi3-win_amd64` + `py3-none-any` | `0.98 + 48.93 MB` | **ADOPT** | Rust/Arrow2-free vectorized columnar engine with bounded-memory lazy/streaming plans, zero PyArrow dependency, `abi3` forward-compatible across Python 3.12–3.15, MIT license. |
| **`fastexcel`** | `0.21.0` | `>=3.10`, `cp310-abi3-win_amd64` | `3.16 MB` | **ADOPT** | Rust Calamine `.xlsx`/`.xlsb`/`.xlsm`/`.xls` reader; high-speed ingestion without Excel COM; `abi3` wheel covers Python 3.12–3.15, MIT license. |
| **`XlsxWriter`** | `3.3.5` | `>=3.8`, `py3-none-any` | `0.18 MB` | **ADOPT** | Streaming constant-memory `.xlsx` generator for **Generate** mode (exact text `@` formatting, charts, tables, frozen headers), BSD-2-Clause. |
| **`openpyxl` + `et-xmlfile`** | `3.1.5` | `>=3.8`, `py2.py3-none-any` | `0.24 + 0.02 MB` | **ADOPT (STRICTLY SCOPED)** | Used **only** for controlled **Preserve & Update** on verified supported workbooks after `K17` OOXML structural scan passes, MIT license. |
| **`sqlite3` (stdlib)** | stdlib | Built-in | `0 MB` | **ADOPT** | Zero-dependency transactional journal (`RecoveryMetadata`), hash-chained `AuditEvent` store, company profiles, and rule catalog (WAL mode). |
| **`Parquet` (via Polars)** | native in Polars | Built-in | `0 MB` | **ADOPT** | Content-addressed local cache keyed by `file_sha256 + sheet + parser_version` without requiring `pyarrow`. |
| **`PySide6-Essentials` + `shiboken6`** | `6.12.1` | `>=3.10,<3.16`, `cp310-abi3-win_amd64` | `78.11 + 1.22 MB` | **ADOPT (LGPL REVIEW)** | Native Windows Qt6 desktop UI (`QtWidgets`/`QtCore`/`QtGui`) without bloated `PySide6-Addons` (`+38.67 MB`) or `WebEngine` (`>140 MB`); `abi3` covers Python 3.12–3.15. Requires LGPL-3.0 dynamic-linking compliance review by owner/legal. |
| **`duckdb`** | `2.0.1` | `cp312-abi3-win_amd64` | `15.39 MB` | **REJECT** | Redundant query engine alongside Polars + stdlib `sqlite3`; adds 15.4 MB native binary surface for zero unique capability. |
| **`pyarrow`** | `26.0.1` | `cp312`–`cp315` per-version wheels | `~27.7–28.5 MB` | **REJECT** | Large per-CPython-version C++ wheel unnecessary when Polars reads/writes Parquet natively and `fastexcel` feeds Polars directly. |

**Total Minimal Runtime Wheel Footprint:** `~131.8 MB` (compact offline corporate wheelhouse; zero `WebEngine`, `DuckDB`, or `PyArrow`).

---

## 2. Reconcilia Studio Three Execution Modes

Studio NEVER silently drops unsupported Excel workbook objects. Every operation runs in one of three explicit modes:

1. **Inspect Mode (Read-Only):**
   - Opens `.xlsx`, `.xlsm`, `.xlsb`, `.xls`, `.csv` read-only without acquiring write locks or modifying files.
   - Performs schema extraction, `K01`–`K28` diagnostics (read-only phases), analytical templates `A1`–`A9`, and content-addressed Parquet caching.
2. **Generate Mode (New Validated Workbook):**
   - Produces a brand-new `.xlsx` workbook via `XlsxWriter` (`constant_memory=True` for large outputs), writing merged/transformed rows, explicit `"@"` text formats for leading-zero/16+ digit codes, `K01`–`K30` control summary sheet, and `Audit` metadata.
   - Writes to staging path and promotes via `os.replace`.
3. **Preserve & Update Mode (Controlled Existing Workbook Update):**
   - Modifies an existing `.xlsx` workbook via scoped `openpyxl` ONLY AFTER **`K17` OOXML Feature Gate** scans the ZIP archive (`[Content_Types].xml`, `xl/workbook.xml`, `xl/worksheets/*.xml`, `xl/drawings/*`, `xl/pivotTables/*`, `xl/connections.xml`, `xl/vbaProject.bin`).
   - **Fail-Closed `K17` Rejection List:** If the target workbook contains ANY of the following features, `Preserve & Update` **BLOCKS (`K17` = `BLOCK`)** and directs the user to **Reconcilia Excel** (native COM preservation) or **Generate Mode**:
     - VBA project (`xl/vbaProject.bin` / `.xlsm`)
     - PivotTables / PivotCaches (`xl/pivotTables/`, `xl/pivotCache/`)
     - PowerQuery / External Data Connections / QueryTables (`xl/connections.xml`, `xl/queryTables/`, `customXml/item*.xml` PQ mashup)
     - Charts, Slicers, Timelines, Form Controls, ActiveX Controls (`xl/drawings/`, `xl/slicers/`, `xl/ctrlProps/`, `xl/activeX/`)
     - External workbook links (`xl/externalLinks/`)
     - Encrypted/IRMed OOXML package or sheet protection incompatible with safe update
     - Unsupported legacy binary formats (`.xlsb`, `.xls`)

---

## 3. File-Format & Workbook Feature Matrix

| Format / Feature | Studio Inspect | Studio Generate | Studio Preserve & Update | Excel Edition (Native COM) |
|---|---|---|---|---|
| `.xlsx` (plain data, styles, number formats, column widths, freeze panes) | Full | Full (output) | **Full** | Full |
| `.xlsx` with Charts / PivotTables / Slicers / ActiveX / PQ | Full (data + `K17` flags) | N/A | **BLOCKED (`K17`)** | Full (native COM preserves) |
| `.xlsm` (macro-enabled) | Full (read-only data) | N/A (outputs `.xlsx`) | **BLOCKED (`K17`)** | Full (host edition) |
| `.xlsb` / `.xls` | Inspect via `fastexcel`/Calamine | N/A | **BLOCKED (`K17`)** | Full (via Excel open) |
| `.csv` (UTF-8 / Windows-1254 Turkish) | Full (source ingestion) | N/A | N/A | Via Excel import |
| Password-encrypted workbook | **BLOCKED** | N/A | **BLOCKED** | Prompted interactive only |

---

## 4. Caching, Memory Bounds, Concurrency & Cancellation Architecture

- **Content-Addressed Parquet Cache:** Keyed by `SHA-256(file_bytes) + sheet_name + header_row + parser_version`. Stored under `%LOCALAPPDATA%\Reconcilia\cache\` with LRU size cap and instant invalidation whenever source `file_sha256` or `mtime`/`size` changes.
- **Bounded-Memory Processing:** Large ingestion, `K09` deduplication, `K13` group sums, and `A1`–`A9` analytics run via streaming Polars LazyFrames / chunked Python `Decimal` accumulators (`chunk_size = 50_000` rows), ensuring peak RSS stays bounded at 870k–1M rows.
- **Background Workers & Safe Cancellation:** UI remains responsive via `QThreadPool` / `QRunnable` workers emitting typed progress signals (`phase`, `rows_processed`, `total_rows`, `elapsed_ms`) and polling a cooperative `CancellationToken`. Cancelling during `PREFLIGHT` aborts cleanly; cancelling during `STAGING_WRITTEN` triggers clean staging deletion (`FAILED_SAFE`); cancelling during `COMMITTING` is blocked until atomic rename completes or rolls back cleanly.
- **Bilingual Localization (`tr-TR` / `en-US`):** All labels, tooltips, control names (`K01`–`K30`), audit messages, and analytical outputs resolve from versioned localization resource dictionaries (`tr.json` / `en.json`) with instant UI switching and locale-invariant internal canonical storage.

---

## 5. Reconcilia Studio Desktop UI Architecture (9 Views)

Preserves the exact 4-step workflow header (`1. Prepare` → `2. Map & Verify` → `3. Transfer & Undo` → `4. Audit & Analytics`) inside a compact native `PySide6-Essentials` desktop shell:

| # | View | Primary Capabilities (Zero Mock Controls) |
|---|---|---|
| 1 | **Overview** | Active workspace summary, recent transactions, unresolved recovery alerts (`UNCERTAIN_REQUIRES_RECOVERY`), quick launch into 4-step pipeline. |
| 2 | **Data Sources** | Source & target workbook pickers, `WorkbookIdentity` verification (`storage_class`, `file_sha256`, `K17` feature badge), header preview, schema/type table. |
| 3 | **Transfer Studio** | Visual column mapping table (auto-match + Levenshtein suggestions + approval), constant assignments, `M14` filter builder, write mode (`append_sheet_bottom`, `patch_existing_range`, `insert_before_tail`), `PeriodSemantics` & `CurrencyPolicy` selectors. |
| 4 | **Control Center** | Live `K01`–`K30` scorecard separating `quality_score_measured`, `weighted_coverage_pct`, `critical_controls_status`, and `release_eligibility`; row-level finding drill-down; explicit WARN override justification modal. |
| 5 | **Reconciliation** | Side-by-side `K07` column totals, `K13` stratified breakdown table, `K24` record-level hash proof, `ApprovalManifest` viewer, and Commit / Dry-Run actions. |
| 6 | **Audit & Recovery** | Hash-chained `AuditEvent` explorer, `K29` chain integrity verifier, `RecoveryMetadata` inspector, safe Rollback / Recovery Wizard for `UNCERTAIN_REQUIRES_RECOVERY`. |
| 7 | **Analytics** | `A1`–`A9` & custom templates with explicit `granularity` (`row`/`claim`/`policy_exposure`), `valuation_date`/`observation_horizon_end` selectors, `null`-safe chain-ladder triangle (`A4`), native charts, CSV/XLSX export. |
| 8 | **Profiles & Rules** | Company Profile editor (`company_profile.schema.json`), mandatory column metadata table, bounded policy threshold editor (`K28` validated + audited). |
| 9 | **Diagnostics** | Offline environment check (Python/Polars/fastexcel/XlsxWriter/openpyxl/SQLite versions), cache inspector/purger, lockfile inspector, benchmark & parity self-check runner. |

---

## 6. Edition Parity Matrix (`Excel` vs `Studio`)

| Capability | Reconcilia Excel (VBA) | Reconcilia Studio (Python) |
|---|---|---|
| Standalone zero-install `.xlsm` operation | **Yes** | No (offline Python app) |
| Modify macro-enabled / chart / pivot workbooks in-place | **Yes (native COM)** | **No (`K17` blocks Preserve & Update; Inspect & Generate allowed)** |
| Exact `Decimal` arithmetic (`>=28` digits) | `Decimal` (`CDec`) + `Currency` | `decimal.Decimal` (`prec=28`) |
| `K01`–`K08`, `K10`, `K11`, `K13`–`K16`, `K18`–`K19`, `K21`–`K23`, `K25`–`K30` | **Full** | **Full** |
| `K09`, `K12`, `K20`, `K24` at 500k–1M rows | **Bounded** (disclosed scan scope) | **Full** (Polars streaming) |
| `K17` OOXML structural protection gate | N/A | **Full** |
| Recoverable atomic single-file commit (`os.replace`) | Coordinated Save + `Yedek` Rollback + `K30` | **Full atomic `os.replace` + SQLite WAL** |
| Bilingual `tr-TR` / `en-US` UI | **Full** | **Full** |
