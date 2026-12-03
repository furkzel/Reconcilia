# Changelog

All notable changes to **Reconcilia — Actuarial Data Operations** are documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/).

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
