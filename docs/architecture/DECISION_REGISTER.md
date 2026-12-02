# Reconcilia v2.0 — Architecture Decision Register (ADR)

| ADR ID | Title | Status | Summary |
|---|---|---|---|
| **ADR-001** | Dual-Edition Architecture (Excel + Studio) | **Accepted** | Preserve standalone VBA edition (`Reconcilia Excel`) alongside offline Python desktop edition (`Reconcilia Studio`), unified by shared JSON contracts (`contracts/`). |
| **ADR-002** | Pure-VBA SHA-256 + Read-Only Legacy CRC-32 | **Accepted** | Upgrade all new fingerprints, manifests, and audit chains to `SHA-256` (`R2-CELL-v1` + `CJSON-R2`); keep `M12_Butunluk` CRC-32 (`C2=`/`CRC32=`) read-only for legacy `Gecmis` undo compatibility. |
| **ADR-003** | Deprecate Independent Column-End Append (`ymSutunSonu`) | **Accepted** | Eliminate independent per-column start-row appends (`RT-11`). Enforce `K15` `"strict_lockstep"` alignment across all write modes. |
| **ADR-004** | Studio Data & UI Stack (`Polars` + `fastexcel` + `XlsxWriter` + Scoped `openpyxl` + `sqlite3` + `PySide6-Essentials`) | **Accepted** | Smallest offline-capable `abi3` stack (~131.8 MB total wheels) meeting performance, exact Decimal control needs, and native Windows desktop UX. |
| **ADR-005** | Reject `DuckDB` and `PyArrow` | **Accepted** | Eliminates ~44 MB of redundant native/per-CPython-version binaries (`Polars` + `fastexcel` + `sqlite3` cover all query, Parquet, and Excel needs). |
| **ADR-006** | Python `>=3.12,<3.16` & `abi3` Offline Wheelhouse Policy | **Accepted** | Target corporate Windows x64 environments including Python 3.15 via `cp310-abi3`/`cp311-abi3`/`py3-none-any` wheels (`PySide6-Essentials`, `fastexcel`, `polars-runtime-32`, pure-Python writers). Note: verify `PySide6-Essentials` wheel upper cap (`<3.16` currently verified for `6.12.1`) before Python 3.15 rollout. |
| **ADR-007** | Strict `K17` Fail-Closed Gate for Studio `Preserve & Update` | **Accepted** | Generic Python Excel libraries strip macros, pivots, charts, slicers, and PowerQuery. Studio scans OOXML parts and blocks (`K17`) `Preserve & Update` whenever unsupported objects exist, directing users to **Generate** or **Reconcilia Excel**. |
| **ADR-008** | Control Catalog Upgrade (`K01`–`K30`) with Zero Redundancy | **Accepted** | Preserve `K01`–`K14` IDs, harden semantics, and add non-redundant `K15`–`K30` covering alignment, readiness, OOXML integrity, currency, precision, referential integrity, formula security, snapshot semantics, extended chronology, record reconciliation, coverage, concurrency, capacity, policy integrity, audit consistency, and post-commit read-back. |
| **ADR-009** | Separate Quality Score, Coverage, Critical Status & Release Eligibility | **Accepted** | Eliminates `RT-16` where skipped/`YOK` controls produced green `100/100` scores. `NOT_RUN` and `ERROR` never count as `PASS`. |
| **ADR-010** | Single-Target Recoverable Transactions & Cloud-Sync Blocking | **Accepted** | Explicit non-ACID honesty; durable pre-write journal + verified backup + atomic `os.replace` (Studio) / coordinated Save + `K30` (Excel); block cloud URLs and in-place writes on cloud-synced folders. |
| **ADR-011** | Exact `Decimal` Arithmetic & Unambiguous Rounding Policy | **Accepted** | Prohibit IEEE-754 `Double` for monetary totals/diffs (`RT-12`). Studio uses `decimal.Decimal` (`>=28` digits); Excel uses `Decimal`/`Currency` with explicit overflow guard and `K19` rejection of dates/booleans/errors in amount columns. |
| **ADR-012** | Externalize Full Manuals & Remove Plaintext `Gelistirici` Source Dump | **Accepted** | Eliminate `M09_Kilavuz` doc drift (`RT-23`) and `Gelistirici` source exposure (`RT-33`). Keep concise in-workbook quick help and move detailed manuals/developer specs to versioned `docs/`. |
| **ADR-013** | Bilingual `tr-TR` & `en-US` Localization with Locale-Invariant Internals | **Accepted** | UI/reports support runtime TR/EN switching; all canonical hashes, dates (`ISO-8601`), decimals (`.` dot), and logs use locale-invariant formats. |
| **ADR-014** | Corporate Security Alignment (No MOTW/Filter Bypass) | **Accepted** | Remove split-delivery filter circumvention and MOTW unblock instructions (`RT-25`). Support Authenticode VBA code signing and IT-managed Trusted Locations. |
| **ADR-015** | Conservative Proprietary Licensing & LGPL-3.0 Compliance Review | **Accepted** | Declare `All Rights Reserved` pending formal copyright owner designation (`LICENSE_NOTICE.md`), document `PySide6-Essentials` LGPL-3.0-only dynamic-linking obligations (`NOTICE.md`). |
| **ADR-016** | Independent Clean Git Provenance & Native Excel CI Authority | **Accepted** | Keep upstream `162f314e978c16a57baeed29b4915dbda9625c18` as provenance metadata + immutable `.local/` archive; drop `lo_compile.py` false-green CI gate (`RT-06`) in favor of portable checks + Windows native Excel runner. |

---

## Detailed Decision Notes

### ADR-002: Pure-VBA SHA-256 Alongside Legacy CRC-32
- **Context:** `M12_Butunluk` provides fast CRC-32 (`C2=`) which is non-cryptographic (`RT-09`) and collapsed `vbDate` with `Double`.
- **Decision:** Implement pure-VBA `SHA-256` (`M19_Kripto.bas`) using `R2-CELL-v1` and `CJSON-R2` for exact cross-engine parity with Python `hashlib.sha256`. Retain `M12_Butunluk` strictly for reading/undoing historical v1.1 `Gecmis` entries.
- **Consequences:** Slight VBA module addition (~200 lines) in MP-II; guarantees identical hashes between Excel and Studio.

### ADR-004 & ADR-005: Studio Dependency Minimization
- **Context:** Evaluated 8 candidate technologies for offline corporate Windows deployment.
- **Decision:** Adopt `polars`, `fastexcel`, `XlsxWriter`, scoped `openpyxl`, `PySide6-Essentials`, and stdlib `sqlite3`. Reject `duckdb` and `pyarrow`.
- **Consequences:** Reduces offline wheelhouse by ~44 MB, eliminates per-version `pyarrow` C++ wheel breakage on Python 3.15, and avoids `QtWebEngine` (~140+ MB) security/packaging overhead.

### ADR-006: Python 3.15 Target Qualification
- **Context:** Target corporate environments include Python 3.12–3.15.
- **Verification:** `polars-runtime-32` (`cp311-abi3`), `fastexcel` (`cp310-abi3`), `XlsxWriter` (`py3-none-any`), `openpyxl` (`py2.py3-none-any`), `shiboken6` (`cp310-abi3`), and `PySide6-Essentials` (`cp310-abi3`, currently `requires_python=<3.16,>=3.10`) all provide `abi3` / pure-Python wheels compatible with CPython 3.15 (with `PySide6-Essentials` metadata upper bound `<3.16` matching 3.15.x).
