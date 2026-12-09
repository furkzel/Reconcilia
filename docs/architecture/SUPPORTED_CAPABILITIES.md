# Reconcilia v2.0.1 — Supported Capabilities & Studio Architecture

---

## 1. Reconcilia Studio Technology Stack Evaluation (Windows x64, Python 3.12–3.15)

Empirical PyPI wheel availability and transitive size audit conducted 2026-12-02:

| Candidate | Latest Version | Python Compatibility (`win_amd64` / `any`) | Transitive Wheel Size | Decision | Justification |
|---|---|---|---|---|---|
| **`polars` + `polars-runtime-32`** | `2.2.0` | `>=3.11`, `cp311-abi3-win_amd64` + `py3-none-any` | `0.98 + 48.93 MB` | **ADOPT** | Rust/Arrow2-free vectorized columnar engine with bounded-memory lazy/streaming plans, zero PyArrow dependency, `abi3` forward-compatible across Python 3.12–3.15, MIT license. |
| **`fastexcel`** | `0.21.0` | `>=3.10`, `cp310-abi3-win_amd64` | `3.16 MB` | **ADOPT** | Rust Calamine `.xlsx`/`.xlsb`/`.xlsm`/`.xls` reader; high-speed ingestion without Excel COM; `abi3` wheel covers Python 3.12–3.15, MIT license. |
| **`XlsxWriter`** | `3.3.5` | `>=3.8`, `py3-none-any` | `0.18 MB` | **ADOPT** | Streaming constant-memory `.xlsx` generator for **Generate** mode (exact text `@` formatting, charts, tables, frozen headers), BSD-2-Clause. |
| **`openpyxl` + `et-xmlfile`** | `3.1.5` | `>=3.8`, `py2.py3-none-any` | `0.24 + 0.02 MB` | **RETAINED (NOT ON THE UPDATE PATH)** | Pinned runtime dependency used for diagnostics. As of v2.0.1 the openpyxl update path is retired: the byte-preserving OOXML append writer is the only writer that updates an existing workbook. MIT license. |
| **`sqlite3` (stdlib)** | stdlib | Built-in | `0 MB` | **ADOPT** | Zero-dependency transactional journal (`RecoveryMetadata`), hash-chained `AuditEvent` store, company profiles, and rule catalog (WAL mode). |
| **`Parquet` (via Polars)** | native in Polars | Built-in | `0 MB` | **ADOPT** | Content-addressed local cache keyed by `file_sha256 + sheet + parser_version` without requiring `pyarrow`. |
| **`PySide6-Essentials` + `shiboken6`** | `6.12.1` | `>=3.10,<3.16`, `cp310-abi3-win_amd64` | `78.11 + 1.22 MB` | **ADOPT (LGPL REVIEW)** | Native Windows Qt6 desktop UI (`QtWidgets`/`QtCore`/`QtGui`) without bloated `PySide6-Addons` (`+38.67 MB`) or `WebEngine` (`>140 MB`); `abi3` covers Python 3.12–3.15. Requires LGPL-3.0 dynamic-linking compliance review by owner/legal. |
| **`duckdb`** | `2.0.1` | `cp312-abi3-win_amd64` | `15.39 MB` | **REJECT** | Redundant query engine alongside Polars + stdlib `sqlite3`; adds 15.4 MB native binary surface for zero unique capability. |
| **`pyarrow`** | `26.0.1` | `cp312`–`cp315` per-version wheels | `~27.7–28.5 MB` | **REJECT** | Large per-CPython-version C++ wheel unnecessary when Polars reads/writes Parquet natively and `fastexcel` feeds Polars directly. |

**Total Minimal Runtime Wheel Footprint:** `~131.8 MB` (compact offline corporate wheelhouse; zero `WebEngine`, `DuckDB`, or `PyArrow`).

---

## 2. Reconcilia Studio Execution Modes

Studio never silently drops unsupported workbook objects. Every operation runs in one of these explicit modes:

1. **Inspect Mode (Read-Only):**
   - Opens `.xlsx`, `.xlsm`, `.xlsb`, `.xls`, `.csv` read-only without acquiring write locks or modifying files.
   - Performs schema extraction, read-only control phases, analytical templates `A1`–`A9`, and content-addressed Parquet caching.
2. **Create new workbook (Generate):**
   - Produces a brand-new `.xlsx` workbook via `XlsxWriter`. It **never overwrites an existing file**; when the chosen name is taken, a free name such as `name_2.xlsx` is proposed.
   - Numbers are written exactly (shortest round-trip form, including the 17th significant digit), text is written verbatim with Excel's quote-prefix for formula-like text, and identifier columns chosen as text keep every character.
   - Writes to a staging path and promotes via `os.replace`.
3. **Append to existing sheet (Preserve & Update):**
   - Appends rows below the last row of the selected sheet of an existing `.xlsx`/`.xlsm` workbook using the byte-preserving OOXML writer. Every package member except the target worksheet (and, where required, the style table, `calcChain` and expanded table/filter references) is copied byte-for-byte, and the package is verified afterwards. A verified backup is kept and undo is available.
   - Append only: no row insertion and no patching of existing cells.
   - Gated by the **`K17` capability model** below.

### 2.1 `K17` capability model (what blocks, what is preserved, what is extended)

`K17` evaluates what the append would affect on the selected sheet, not whether a workbook contains a feature somewhere.

| Class | Items |
|---|---|
| **Blocks** (safety and protection) | unsafe or malformed packages; digital signatures; ActiveX controls; embedded OLE objects; write-reservation password; protected target sheet; refreshable query table on the target sheet; tables with a totals row or calculated columns that touch the append area; written columns that fall outside a touching table or filter |
| **Preserved byte-for-byte and verified** | charts; drawings; pivot tables (not refreshed); defined names (references not extended); comments; external links (never refreshed); VBA macros (never run); all other sheets, including protected ones |
| **Extended to the new rows** | table ranges and sheet filter ranges that end on the last row, including the hidden `_FilterDatabase` name |
| **Not extended** | conditional formatting, data validation, defined names, pivot-table sources |
| **Rebuilt by Excel** | `calcChain` is removed from the saved package and recreated when Excel opens the workbook |

When `K17` blocks, the Resolution Center names the feature and the reason and offers *Write to a new output file instead (master NOT updated)*, which is applied only when the operator clicks it, or points to the Excel edition. An in-app native Excel COM writer was evaluated and **not added**; use the Excel edition for workbooks Studio cannot update safely.

### 2.2 Expected-output verification (`K24`)

Before writing, every output cell (mapped columns, constants, explicit type choices, working-data corrections) is planned with its exact Excel representation, and the plan's fingerprint is bound to the approval. After writing, the persisted file is read independently and every written cell, the row count and order, extra rows, unchanged pre-existing rows and untouched workbook parts are compared. Any difference triggers an automatic verified rollback and a failed receipt with exact locations (no values). Details: [TRANSACTION_PROTOCOL.md](TRANSACTION_PROTOCOL.md).

### 2.3 In-app Resolution Center

In the Preflight step Studio shows one grouped issue list with one action per issue: *Interpret column as…* (Text/identifier, Decimal, Date), *Correct cells…* (transaction-local working-data corrections with a reason, original vs proposed value and a single **Apply corrections**; never written to the source file; rejected if the source cell changes), *Choose a new output file*, and the `K17` alternative above. The amount column is suggested and applied only when the operator clicks **Use**; without it, "No amount column selected — record verification still required" is shown and `K07` still reconciles counts. Operator states: Ready for preflight, Checking, Ready to transfer, Review needed, Needs correction, Cannot safely transfer, Results out of date, Writing, Verifying, Transfer verified, Stopped before writing, Failed (restored and verified), Recovery required, Cancelled.

---

## 3. File-Format & Workbook Feature Matrix

| Format / Feature | Studio Inspect | Studio Create new workbook | Studio Append to existing sheet | Excel Edition (Native COM) |
|---|---|---|---|---|
| `.xlsx` (plain data, styles, number formats, column widths, freeze panes) | Full | Full (output) | **Full** | Full |
| `.xlsx` with charts, drawings, pivots, names, comments, external links | Full | N/A | **Preserved byte-for-byte and verified** (pivots not refreshed, names not extended, links not refreshed) | Full |
| `.xlsx` with tables or filters ending on the last row | Full | N/A | **Extended to the new rows** | Full |
| `.xlsx` with a table totals row or calculated columns touching the append area | Full | N/A | **BLOCKED (`K17`)**; new output file or Excel edition | Full |
| `.xlsx` with digital signature, ActiveX, embedded OLE object, write-reservation password, protected target sheet, refreshable query on the target sheet | Full (data + `K17` flags) | N/A | **BLOCKED (`K17`)** | Full |
| `.xlsm` (macro-enabled) | Full (read-only data) | N/A (outputs `.xlsx`) | Macros preserved and never run, subject to the rules above | Full (host edition) |
| `.xlsb` / `.xls` | Inspect via `fastexcel`/Calamine | N/A | **BLOCKED (`K17`)**: format cannot be updated in place | Full (via Excel open) |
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

The desktop shell is a native `PySide6-Essentials` window with a left navigation (Overview, Transfer Workspace, Analytics (A1–A9), History & Recovery, Set Library, Settings & Diagnostics). The Transfer Workspace carries the four-step workflow *Files & sheets → Mapping → Run Preflight → Approve & Transfer*. The table below is the original architecture view catalogue; the shipped navigation above is authoritative for v2.0.1 and some views are combined into the Transfer Workspace.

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
| Append to workbooks with charts, pivots, names, comments, links or macros | **Yes (native COM)** | **Yes, preserved byte-for-byte and verified** (security/protection risks and unsafe table shapes still block; new output file or Excel edition as the alternative) |
| Exact `Decimal` arithmetic (`>=28` digits) | `Decimal` (`CDec`) + `Currency` | `decimal.Decimal` (`prec=28`) |
| `K01`–`K08`, `K10`, `K11`, `K13`–`K16`, `K18`–`K19`, `K21`–`K23`, `K25`–`K30` | **Full** | **Full** |
| `K09`, `K12`, `K20`, `K24` at 500k–1M rows | **Bounded** (disclosed scan scope) | **Full** (Polars streaming) |
| `K17` capability model (what blocks, what is preserved, what is extended) | N/A | **Full** |
| Recoverable atomic single-file commit (`os.replace`) | Coordinated Save + `Yedek` Rollback + `K30` | **Full atomic `os.replace` + SQLite WAL** |
| Expected-output cell-by-cell verification (`K24`) with automatic verified rollback | Target-range evidence verification (`K30`) | **Full (every written cell, row count/order, unchanged rows and parts)** |
| In-app issue resolution (interpret column, working-data corrections) | N/A | **Full (Resolution Center)** |
| Bilingual `tr-TR` / `en-US` UI | **Full** | **Full** |
