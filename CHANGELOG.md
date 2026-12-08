# Changelog

All notable changes to **Reconcilia — Actuarial Data Operations** are documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/).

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
