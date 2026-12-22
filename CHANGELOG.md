# Reconcilia 3.0.1

## Network Drive Compatibility

Keep Studio, its workspace and the Excel control workbook on a fixed local disk. Use only authorized, tested Windows SMB shares through a mapped drive or UNC path with one writer per target. Both editions use the current Windows session and the same exclusive sidecar. The share must expose Win32 file identity and SMB protocol information, enforce sharing modes and allow same-directory staging and replacement for Studio. Avoid cloud sync, WebDAV, redirected links and coauthoring. A sidecar cannot exclude unrelated writers or guarantee server atomicity. After a disconnect preserve journals and backups, check the persisted workbook and resolve any uncertain transaction before retrying. Never delete a lock to force access.

Studio records the intended output digest before replacement. Excel checks the target identity before Save and keeps SMB recovery evidence beside the local control workbook. Validate each share with synthetic workbooks before use.

# Reconcilia 3.0.0

Studio separates its workspace from legacy installations and uses the verified transaction receipt for post-transfer impact. Source templates are labelled separately. A4 requires an explicit cutoff. The Excel Edition retains the native transfer and control engine. This release includes source kits, a separate hash-locked binary wheelhouse and instructions for Python installation. The Excel kit requires authorized preparation and separate signing for managed use.

# Changelog

All notable changes to **Reconcilia — Actuarial Data Operations** are documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/).

## [2.0.1] — Operational quality release

### Fixed — transfers that passed preflight and then rolled back (K24)
- **Root causes reproduced with synthetic workbooks and fixed:** (1) a header-substring heuristic marked any column whose name contained `NO`, `ID`, `TC`, `POL` or `KOD` (also `PAID_AMOUNT`, `PROVIDER`) as an identifier and wrote its numbers as text; (2) text that starts with `-`, `+`, `=` or `@` (for example a `-` placeholder or a `+90…` phone number) was written with a literal leading apostrophe. Both changed the data, so the post-write check correctly rejected the transfer and rolled it back. Identifier detection is now token-based (`PARTNER_NO`, `Police No`), numbers stay numbers unless the operator chooses the Text interpretation, and formula-like text is stored unchanged with Excel's quote-prefix protection.
- **K24 now verifies the approved expected output, cell by cell.** Before writing, every output cell (mapped columns, constants, explicit type choices, working-data corrections) is planned with its exact Excel representation and the plan's fingerprint is bound to the approval. After writing, the persisted worksheet is parsed independently (not through the inferring reader) and every written cell, the row count and order, extra rows, the unchanged pre-existing rows and the untouched workbook parts are compared. Genuine changes (changed cell or constant, swapped/missing/extra rows, number→text, lost digits, changed existing content) still block and roll back.
- **Exact numbers:** Generate mode no longer drops the 17th significant digit (XlsxWriter's default `%.16G`). Values Excel cannot hold exactly (more than 15 significant digits, dates before 1900‑03‑01) are reported at preflight with a Text-interpretation fix instead of being rounded.
- **1904 workbooks:** dates appended to a 1904-date-system target are stored in that system.
- **Failure evidence:** a failed post-write check records stage, failed checks and up to 50 exact locations (cell, column, header, source row, expected vs found kind — no values) before rollback; the failed receipt survives restart, shows 0 committed rows and whether the target was restored or the new file removed. The recovery journal now records the true rollback outcome.

### Fixed — error presentation (OP01)
- Errors are classified structurally (typed engine errors) instead of by message text. A read-back mismatch is no longer reported as "the target may be locked" (the word "block" contained "lock"). Genuine locks, permission problems, changed source/target, expired approvals, missing recovery evidence, cancellations and verification failures each get their own message and next step.

### Workbook compatibility (K17)
- Capability-based instead of feature-list-based: security and protection risks still block (unsafe packages, digital signatures, ActiveX, embedded OLE objects, write-reservation, protected target sheet, refreshable query on the target sheet). Charts, drawings, pivots, names, comments, links and macros elsewhere are kept byte-for-byte and proven unchanged after the write. Tables and filters ending on the last row are extended to the new rows (including the hidden filter name); tables with totals rows or calculated columns block with a safe alternative. The openpyxl update path was retired; the preserving writer is the only update writer.

### Mapping, roles and reconciliation
- Physical column identity: mapping rows show `letter · header`, repeated headers (two `partner` columns) are paired by occurrence and never share a type choice, and source and target columns are both editable. Explicit sheet selections never fall back to the first sheet.
- K07 always reconciles record counts, also without an amount column ("No amount column selected — record verification still required"). Amount and breakdown roles are source columns resolved to the target columns that receive them; reordered or sparse mappings reconcile correctly and an unwritten amount role blocks.
- Generate mode never overwrites an existing file.

### Type fidelity (found by the packaged-build walkthrough)
- Numbers, dates and booleans in a source column that also contains some text were read as text and written as text; their real Excel type is now restored from the stored cell. Date-formatted numeric identifiers keep their exact number (the year-10934 class stays fixed).
- K05 now checks date and integer target columns too. Invalid values block with exact locations; valid numbers or dates stored as text are a reviewable warning resolved by **Interpret column as Decimal/Date** (converted exactly) or **Keep as text**. The expected target type follows how the target cells are actually stored.

### In-app resolution (Resolution Center)
- One grouped list of issues with location (sheet, column letter, Excel row), affected count and one action each; passing and not-applicable checks are in a collapsed details list. No control IDs or hashes in the main list.
- **Interpret column as…** with a preview, **Correct cells…** (transaction-local corrections with original vs proposed value and a reason, applied together with one **Apply corrections**, bound to the approval and re-validated, never written to the source file), **Choose a new output file**, and the safe K17 alternative **Write to a new output file (the master is not updated)**. All edits mark the result out of date; preflight runs only when the operator clicks it.
- Repeated headers are told apart by column letter; the notice no longer asks to rename columns in Excel.
- Receipts: a failed transfer shows the failed stage, the exact cells and "0 rows committed"; an undone transfer no longer looks like committed rows. Reports (TXT/CSV/XLSX) show counts instead of a coverage percentage, verified cells, and a failure section without cell values.
- Faster theme switching (about 9 s → 1 s), a filters drawer that no longer enlarges the window at 1366×768, Esc closes the guide.

### Performance (same laptop, see `docs/verification/PERFORMANCE_BENCHMARKS.md` §4)
- Append to an existing workbook: 10k rows 16.1 s → 5.1 s, 100k rows 190 s → 80 s (single run) with lower peak memory. Create new workbook: unchanged transfer time. Preflight about 20% slower because every output cell is planned exactly; Create-mode peak memory at 100k rows rose from 668 MB to 946 MB.

### Packaging
- Version `2.0.1`. Dependencies unchanged (same hash-locked wheel set). Verified offline installs on Windows x64 CPython 3.12, 3.13 and 3.15 and an upgrade from 2.0.0 with `--repair` (2.0.0 ledgers stay readable and undoable).

### Not done / limitations
- No in-app native Excel (COM) writer; use the Excel edition for workbooks Studio cannot update safely. Update mode appends only. Named ranges, conditional formats, validations and pivot sources are not extended to new rows. Managed-workstation acceptance by an authorized user is pending.

## [2.0.0] — Reconcilia v2.0 Stable

### Workflow (Studio)
- **Four explicit actions:** Files & sheets → Mapping → one **Run Preflight** → one **Approve & Transfer**. Heavy preflight now runs only when the operator clicks it. Diagnostic type choices, workbook reloads, navigation, theme/language changes, the guide and report views never start it.
- **Stale instead of silently discarded:** after a meaningful change (files, sheets, mode, mappings, type choices, filters, period, roles, currency, policy, set) the last result stays visible, is marked out of date and cannot authorize a transfer until a fresh preflight runs. Reverting the change restores it.
- **Mapping approval:** exact header matches are approved automatically. Fuzzy suggestions stay *suggested* (K01 blocks them) until the operator approves selected or all suggestions. Harmless target-sheet rediscovery keeps the operator's mapping decisions, and header reads run off the UI thread.
- **Real warning approval:** every preflight `WARN` must be acknowledged individually or as an explicit group, with a reason of at least 3 characters. Only catalog `override_eligible` controls can be acknowledged; `BLOCK`, `ERROR` and mandatory `NOT_RUN` cannot. Acknowledgements are bound to the control evidence hash, stored in a re-hashed, single-use approval manifest and recorded in the audit trail. The CLI has parity via `transfer --approve-warning KXX=REASON` (and `--approve-suggestions` for fuzzy mappings).
- **Clear outcomes:** the receipt distinguishes verified transfer, verified undo, stopped before writing (no data changed), cancelled (no data changed) and recovery required.

### Correctness
- **S03:** blocking ingestion diagnostics now rebuild K05 and the whole evaluation summary atomically (valid `critical_controls_status`, consistent counts, fresh evidence hash; validated against `control_result.schema.json`).
- **Prepared vs approved:** the preflight manifest records no approver; the approver, time and acknowledgements are added only at the actual authorization, under the exclusive lock. Expired approvals (12 h) are refused.
- **Phase-scoped gates:** the pre-commit and post-commit gates evaluate only their catalog controls (K01/K02/K14–K17/K21/K26–K29, and K07/K13/K24/K29/K30) and report the others as not applicable for that phase. Mandatory fresh checks still run under the lock: source/target SHA-256, plan/policy/manifest binding, duplicate/replay (K02 against active transfers), unresolved recovery, capacity, read-only/storage, audit chain, and K07/K13/K24/K30 verification against the actual persisted workbook.
- **Evidence reuse only when byte-identical:** the authorized transfer reuses the preflight parse only if the source and target SHA-256, re-verified under the lock, are identical. Any change forces a full re-read and blocks on content drift.
- **Type choices scoped by workbook role:** a source-column choice no longer applies to a same-named target column (`target::<column>` keys for target choices).
- **Dates:** fixed the fallback conversion for date columns containing out-of-range serials in 1904-system workbooks (Polars `Date` values are always Unix-based), honoured `ms`/`us`/`ns` datetime units, and preserved sub-second times at midnight.
- **CSV identifiers:** leading-zero codes and ≥16-digit numbers in CSV sources stay text, so they are no longer turned into integers (previously caught by K24 with a safe rollback).
- **Generate mode:** only configured amount columns get number formatting (identifier-like numeric columns are no longer shown as `1,234.00`), and the ledger's `source_sum` is the exact total of the first amount column instead of the total across all numeric columns.
- **S10:** background failures are attributed to the stage that actually ran (inspect, preflight, transfer, rollback, analytics) and no longer reset unrelated results. Modal dialogs are reserved for write and undo failures.

### Reports
- Each verified transfer stores an immutable operator report: rows read, excluded, eligible, planned, written and verified; exact Decimal source totals, target before/after/change and difference per amount column with tolerance (no cross-currency totals; unavailable values shown as "—"); preflight status counts and applicable coverage; post-write checks; acknowledged warnings; automatic diagnostic corrections; stage times; persisted target SHA-256. Export on demand as TXT, CSV or XLSX (JSON evidence retained).

### Performance (same machine, same interpreter, alternating RC6/Stable runs; see `docs/verification/PERFORMANCE_BENCHMARKS.md`)
- Faster OOXML scan (per-shared-string flags, numeric fast paths, bounded row memory), a byte-identical fast path for the canonical cell encoder, no duplicate source re-read or content hashing at transfer, and phase-scoped gates.
- Faster startup: one consolidated startup refresh, lazy audit history, and deferred `openpyxl`/`XlsxWriter` imports.

### UI polish
- Issue-first preflight table with an expandable all-controls view, a single next-action line, a stale banner, clearer checkbox indicators, a compact receipt with a **New transfer** action, file names instead of local paths on the Overview, and a persisted **Reduce motion** setting (guide transitions ≤120 ms when enabled).

### Packaging
- Version `2.0.0` (display: *Reconcilia v2.0 Stable*). The launcher and Pages tooling accept stable versions and still accept supported `2.0.0rcN` upgrades. `requires-python` now excludes 3.14 explicitly (`>=3.12,!=3.14.*,<3.16`). The verified interpreters are Windows x64 CPython 3.12, 3.13 and 3.15.

## [2.0.0rc6] — Real-World Robustness, Smart Diagnostics & Guided Experience

### Added & Fixed
- **Robust Excel Ingestion & OOXML Recovery (`core/readers.py`, `tx/engine.py`):** Eliminated `ValueError: year must be in 1..9999` on real-world corporate workbooks where numeric identifiers are formatted as Excel dates (reproducing and safely recovering exact values such as `3299600` via read-only OOXML inspection without altering source workbooks or silently dropping/nulling rows). Handles Excel 1904/1900 date systems, serial 60, `>=16`-digit precision, Excel error tokens (`#DIV/0!`, `#N/A`), cached vs. uncached formulas, leading-zero IDs, and duplicate/blank headers.
- **Smart Diagnostics & Contextual Resolution UX (`core/diagnostics.py`, `ui/views/diagnostic_banner.py`, `ui/views/preflight_view.py`, `ui/views/mapping_view.py`):** Added non-modal inline diagnostic banners answering what happened, where (workbook, worksheet, column, Excel cells), data immutability, and recovery status, with single-click contextual overrides (`Use as numeric identifier`, `Preserve as text`, `Interpret as date`, `Review affected cells`, `Reload workbook`) persisted across Transfer Sets.
- **Automatic Read-Only Target Worksheet Discovery (`core/readers.py`, `ui/views/sources_view.py`):** Auto-discovers worksheets for existing target workbooks into a selector matching source sheet UX (tagging hidden/protected/empty sheets and warning explicitly without silent fallback if a saved sheet disappears), switching cleanly to a new-sheet name input for new target creation with stale-safe async generation guards.
- **Local Diagnostics Health Check & 7-Step Guided Workflow (`ui/views/settings_view.py`, `ui/guided_tour.py`):** Added a non-destructive local self-check with sanitized plain-text report copy/export under Settings & Diagnostics, plus an optional toggleable 7-step guided tour across TR/EN/FR and Light/Dark themes.

## [2.0.0rc5] — Python 3.15 Compatibility & Standalone Offline Wheelhouse

### Added & Changed
- **CPython 3.12, 3.13 & 3.15 x64 Verified Support (`editions/studio/pyproject.toml`, `packaging/Reconcilia.py`, `packaging/Install-ReconciliaStudio.ps1`):** Extended Windows x64 runtime compatibility checks to verified CPython 3.12, 3.13, and 3.15 using the exact same SHA-256-locked pure-Python and `cp310-abi3`/`cp311-abi3` dependency set (Python 3.14 excluded). Verified offline venv creation, hash-locked wheel install, GUI startup, and all 40 Studio tests on CPython 3.15.2 x64 alongside 3.12 and 3.13.
- **Deterministic Offline Wheelhouse Archive (`packaging/build_wheelhouse_zip.py`, `wheels.zip`):** Packaged the 8 locked third-party runtime wheels alongside verbatim GNU `LGPL-3.0.txt`, GNU `GPL-3.0.txt`, `LGPL_SOURCE_OFFER.txt`, MIT, and BSD-2-Clause license materials into a flat `wheels.zip` archive directly usable via `--wheelhouse`.
- **Two-ZIP Installer Experience & Pages Separation (`packaging/Reconcilia.py`, `packaging/build_pages_site.py`, `portal/`):** Kept TXT source archives (`Reconcilia-*-2.0.0rc5-TXT.zip`) separate from the binary `wheels.zip` wheelhouse while documenting 2-ZIP PowerShell extraction (`Expand-Archive`) and daily `--wheelhouse`-free execution across TR/EN/FR.

## [2.0.0rc4] — Product Finalization, Text Distribution & Release Hardening

### Added
- **TXT Source Distribution & Offline Bootstrap (`packaging/build_text_release.py`, `packaging/Reconcilia.py`, `docs/operations/RC4_DISTRIBUTION.md`, `docs/operations/INSTALLATION_USER.md`):** Deterministic `.zip`/`.txt` source packaging (`Reconcilia-Excel-2.0.0rc4-TXT.zip`, `Reconcilia-Studio-2.0.0rc4-TXT.zip`), `PACKAGE-MANIFEST.txt` per-member SHA-256 verification, offline `Reconcilia.txt` bootstrap (`--check`, `--install-only`, `--repair`, `--version`, `--lang`), and TR/EN/FR static `portal/` preview (`publication_authorized: false`).
- **Release Gate & Counterexample Coverage (`verification/test_release_gates.py`, `verification/oracle/test_independent_counterexamples.py`):** Independent exact-decimal and release-gate regression coverage across Oracle, Studio, and PowerShell gates.

### Changed & Fixed
- **Studio Rollback Integrity (`editions/studio/src/reconcilia_studio/tx/engine.py`):** Verified `recovery_journals` `backup_sha256` against `target_pre_hash` before explicit `rollback_transaction()`, logged `K29` `RECOVERY_EXECUTED` / `BLOCKED` audit events on missing or corrupted backups, prevented `ROLLED_BACK_VERIFIED` status on failed restores (`UNCERTAIN_REQUIRES_RECOVERY`), and synchronized `recovery_journals` state on verified undo.
- **Exact Canonical Decimal Serialization (`editions/studio/src/reconcilia_studio/core/canonical.py`, `verification/oracle/canonical.py`):** Removed `Decimal.normalize()` context-precision rounding from `_decimal_to_canonical_str()` so distinct 29+ digit numbers never collide while preserving `-0` and trailing-zero normalization and failing closed outside `|exponent|, |adjusted| <= 1000`.
- **Fail-Closed Publication & Offline Installer Gates (`tools/Publish-ApprovedRelease.ps1`, `packaging/Install-ReconciliaStudio.ps1`):** Required `-AcceptanceManifestPath` with `git_tree_hash`, `publication_authorized=true`, and SHA-256 `approval_token_sha256` matching for `-ConfirmPublish`; required trusted `SHA256SUMS.txt` and single-wheel match in `Install-ReconciliaStudio.ps1`.
- **UI/UX Polish (Studio & Excel):** Fixed `QLabel` card/group background transparency, primary/secondary/stepper/badge hierarchy, theme persistence (`studio-ui.ini`), compact chart value formatting with `None` gap preservation, `M11_Analiz.bas` Col C width (`13`) preventing `##` in `A4` triangles, and `M03_Panel.bas` `SATIR_DURUM` `ShrinkToFit`.

## [2.0.0rc3] — Experience, Workflow Refinement & Product Hardening

### Added
- **Unified Functional Minimalism Design System (`docs/design/DESIGN_SYSTEM.md`):** Shared Deep Navy (`#1D3949`), Teal Accent (`#267F70`), Slate/Off-White (`#F5F7FA`) tokens across Reconcilia Excel and Reconcilia Studio (Light default + Dark theme, `Segoe UI` typography).
- **Cross-Edition Portable Transfer Set v2 (`contracts/schemas/transfer_set.schema.json`, `editions/studio/.../core/sets.py`, `editions/excel/src/M20_SetKutuphanesi.bas`):** Versioned `.rset.json` v2 interchange supporting multi-panel sets, search, default pinning, duplicate/rename/archive, legacy upgrade, explicit unsupported-rule preservation (`excel_column_tail_mode`), and stale preflight invalidation.
- **Excel Native Refinements (`M01`–`M20`):** Persistent Row 2 active-set ribbon, full `K01`–`K30` visibility (`Kontroller` worksheet), `A4` development-triangle heatmap shading, and empty-trend safeguards on `Denetim`.
- **Studio UX Overhaul:** 5+1 primary workspace hierarchy (`Overview`, `Transfer Workspace`, `Analytics`, `History & Recovery`, `Set Library`, `Settings & Diagnostics`), real-data KPI dashboard, Financial Transfer Receipt, and dependency-free `QPainter` charts with blank unobserved cells.
- **Packaging & Release Hardening:** Offline-safe `Verify-ReleaseSignatures.ps1`, split `ci.yml` (Linux) + `windows-excel-ci.yml` (`workflow_dispatch` self-hosted COM), `Run-ReconciliaStudio.cmd`, `Check-ReconciliaEnvironment.ps1`, and explicit Python `3.12`/`3.13` `win_amd64` support guard (rejecting unverified Python `3.15`).
- **`A1` ID-Column Numeric Suppression:** High-width/leading-zero identifier columns (`TC`, `VKN`, `POLNO`) are classified as `TEXT_CODE` with suppressed arithmetic summary statistics (`MIN/P50/P95/MAX/SUM = null`) across both Oracle and Studio.

## [2.0.0rc1] — Dual-Engine Release Candidate

### Added
- **Reference Oracle (`verification/oracle/`):** Pure-stdlib reference implementation for `canonical.py`, `filters.py`, `controls.py` (`K01`–`K30`), and `analytics.py` (`A1`–`A9`), validated against JSON Schema contracts and `canonical_hash_vectors.json`.
- **Reconcilia Excel v2.0 Hardening (`editions/excel/`):**
  - Added modules `M17_KontrolMotoru.bas`, `M18_Mutabakat.bas`, and `M19_Kripto.bas` implementing strict decimal/date parsing, `R2-CELL-v1` + `CJSON-R2` + `SHA-256` digests, `K15`–`K30` enforcement, fail-closed `ApprovalManifest` validation (`MAN|` and `MAN_SEC|`), durable pre-write recovery journals, `AUDIT_HEAD` hash chains, and atomic `GeriAlAktarimSessiz` rollback.
  - Resolved `NEW-03` (`COM -2146788248`) via clean `SayfaAc`/`SayfaKilitle` wrappers on protected worksheets.
  - Stripped internal `Gelistirici` worksheet leakage (`0` XML leaks in clean build).
- **Reconcilia Studio v2.0 Desktop & CLI (`editions/studio/`):**
  - Offline Python `3.12`–`3.15` engine built on `Polars 2.2.0`, `fastexcel 0.21.0`, `XlsxWriter 3.3.5`, `K17`-gated `openpyxl 3.1.5`, `sqlite3` WAL, and `PySide6-Essentials 6.12.1`.
  - Full `K01`–`K30` evaluation, `A1`–`A9` analytics, exclusive `.reconcilia.lock` lease management, hash-chained `AuditEvent` ledger, 9-view localized (`tr-TR`/`en-US`) Qt UI, and automation CLI (`inspect`, `preflight`, `transfer`, `rollback`, `analyze`, `audit-verify`, `profile`, `gui`).
- **Parity, Benchmarks & Offline Packaging (`verification/`, `packaging/`, `portal/`):**
  - Three-way parity suite (`Oracle == Studio == Excel COM`), `10k`–`1M` benchmark runner, air-gapped PowerShell wheelhouse builders & offline installers (`requirements-lock.txt`, `sbom.cdx.json`), bilingual static `portal/`, Cloudflare Worker capability-link template, updated CI workflow (`.github/workflows/ci.yml`), and guarded `tools/Publish-ApprovedRelease.ps1`.

## [2.0.0-alpha.0] — Foundation, Legacy Assessment & Reformation Charter

### Added
- Clean monorepo layout, 14 JSON Schema Draft 2020-12 domain contracts, `K01`–`K30` catalog, SHA-256 vectors, 8 architecture documents, governance docs, and repository hygiene/contract gates.
