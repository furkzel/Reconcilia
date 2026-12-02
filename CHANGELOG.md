# Changelog

All notable changes to **Reconcilia — Actuarial Data Operations** are documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/).

## [Unreleased] — 2.0.0-alpha.0 (Foundation, Legacy Assessment & Reformation Charter)

### Added
- Clean monorepo layout separating `editions/excel/`, `editions/studio/`, `contracts/`, `verification/`, `packaging/`, `scripts/`, and `docs/architecture/`.
- Versioned (`2.0.0`) JSON Schema Draft 2020-12 domain contracts in `contracts/schemas/` (14 schemas), machine-readable `K01`–`K30` control catalog (`contracts/catalog/controls_k01_k30.json`), and verified `R2-CELL-v1` / `CJSON-R2` SHA-256 vectors (`contracts/vectors/canonical_hash_vectors.json`).
- Eight binding architecture documents under `docs/architecture/` (`REFORMATION_CHARTER.md`, `LEGACY_TRACEABILITY.md`, `DOMAIN_CONTRACTS.md`, `TRANSACTION_PROTOCOL.md`, `SUPPORTED_CAPABILITIES.md`, `ACCEPTANCE_MATRIX.md`, `PERFORMANCE_PROTOCOL.md`, `DECISION_REGISTER.md`).
- Governance & compliance files: `SECURITY.md`, `LICENSE_NOTICE.md`, `NOTICE.md`, `AGENTS.md`, `CHANGELOG.md`.
- Portable verification scripts (`verification/contracts/test_contracts_valid.py`, `scripts/check_repo_hygiene.py`) and updated CI workflow (`.github/workflows/ci.yml`).
- Preserved legacy CRC-32 regression test in `verification/legacy_regression/test_karma_model.py`.

### Changed / Migrated
- Traceably migrated legacy v1.1 VBA source files (`162f314e978c16a57baeed29b4915dbda9625c18`) byte-for-byte intact to `editions/excel/src/`.
- Migrated Excel build/lint/test tools to `editions/excel/tools/` and sanitized local personal traces, private fixture paths, and MOTW/filter bypass instructions in `release.py`, `build.py`, and `test_e2e.py`.

### Removed from Tracked Repository
- Removed internal LLM planning/review prompts (`plan/*`), generated macro ZIP archive (`docs/v1.1/*`), stale v1.0 screenshots (`docs/*.png`, `docs/index.html`), and broken LibreOffice CI workflow (`source-checks.yml`). Preserved an immutable local ReadOnly copy of the original snapshot outside Git tracking.
