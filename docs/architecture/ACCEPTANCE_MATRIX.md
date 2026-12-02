# Reconcilia v2.0 — Control Acceptance Matrix & Implementation Work Packages

**Control Catalog Source:** `contracts/catalog/controls_k01_k30.json`  
**Evaluation Contract:** `contracts/schemas/control_result.schema.json`

---

## 1. Control Status Semantics & Fail-Closed Rollup

Every control evaluation MUST emit one of 6 explicit statuses:

| Status | Meaning | Treated as PASS? | Blocks Release? |
|---|---|---|---|
| `PASS` | Measured and satisfied all invariants/thresholds | Yes | No |
| `WARN` | Measured deviation within override-eligible policy | No | Blocks unless `override_eligible=true` AND explicit non-empty `justification` + `approver_identity` recorded in `ApprovalManifest` |
| `BLOCK` | Measured violation of mandatory invariant or non-overridable control | **Never** | **Always** |
| `NOT_RUN` | Required control did not execute (or timed out/cancelled) | **Never** | **Always** if control is in scope for active `execution_phase` |
| `NOT_APPLICABLE` | Explicitly inapplicable to `dataset_kind` / edition (requires non-null `na_justification`) | N/A (excluded from quality score numerator/denominator; reduces coverage if input missing) | No (only if `na_justification` valid) |
| `ERROR` | Internal runtime/parse failure during control execution | **Never** | **Always** (fails closed) |

### Rollup Metrics (Strict Separation — Fixes RT-16)
1. **`quality_score_measured` (`0..100` or `null`)**: Weighted average over controls with status in `{PASS, WARN, BLOCK}` (weighted by severity/domain weight; `WARN` scores partial `0.5`, `BLOCK` scores `0.0`). Returns `null` if zero controls were measured.
2. **`weighted_coverage_pct` (`0..100`)**: Percentage of applicable phase controls that achieved a measured outcome (`PASS`, `WARN`, or `BLOCK`) vs `{NOT_RUN, ERROR, NOT_APPLICABLE}`. Low coverage is visibly flagged even when `quality_score_measured == 100`.
3. **`critical_controls_status`**: `HAS_ERROR` if any `ERROR`; else `HAS_BLOCK` if any `BLOCK`; else `INCOMPLETE` if any mandatory phase control is `NOT_RUN`; else `ALL_PASS`.
4. **`release_eligibility`**: `BLOCKED` unless `critical_controls_status == ALL_PASS` AND every `WARN` is either approved with justification in `ApprovalManifest` (for `pre_commit`) or zero unapproved `WARN`s remain (`ELIGIBLE` / `ELIGIBLE_WITH_APPROVED_WARNS`).

---

## 2. Complete K01–K30 Acceptance Catalog

*(Full JSON definitions live in `contracts/catalog/controls_k01_k30.json`; table summarizes operational specification, thresholds, and testability.)*

| ID | Name (EN) | Legacy Origin | Phases | Applicable Datasets | Default Severity | Override Eligible | Threshold Keys | Edition Support (Excel / Studio) | Independent Test Focus |
|---|---|---|---|---|---|---|---|---|---|
| `K01` | Workbook, Header & Target Readiness | K1 | `inspect`, `preflight`, `pre_commit` | `all` | `BLOCK` | No | — | Full / Full | Duplicate stem ambiguity, missing sheet/headers, unapproved mapping suggestions |
| `K02` | Duplicate Transfer Detection | K2 | `preflight`, `pre_commit` | `all` | `BLOCK` | Yes | `K02_DUP_TRANSFER_BLOCK` | Full / Full | Renamed duplicate file, reordered rows, cross-locale numeric match |
| `K03` | Last Row & Tail Separator | K3 | `inspect`, `preflight` | `all` | `WARN` | Yes | — | Full / Full | Trailing `TOPLAM` row, sparse tail, zero transferable rows -> `BLOCK` |
| `K04` | Mandatory Column & Blank Completeness | K4 | `inspect`, `preflight` | `all` | `BLOCK` | No | `KALITE_TAMLIK` | Full / Full | Metadata mandatory col > col 300, unmapped mandatory, blank/NBSP cells |
| `K05` | Data Type & Constant Compatibility | K5 | `inspect`, `preflight` | `all` | `BLOCK` | Yes | — | Full / Full | `"0.005"` valid decimal, `"99.99.9999"` invalid date, constant mismatch |
| `K06` | Text Identifier & Display Overflow Guard | K6 | `inspect`, `preflight` | `all` | `WARN` | Yes | — | Full / Full | Leading-zero `"00123"`, 19-digit IDs, Excel `#####`/overflow error |
| `K07` | Row Count & Aggregate Amount Reconciliation | K7 | `preflight`, `post_commit` | `all` | `BLOCK` | No | `K7_SUTUN`, `K7_TOLERANS` | Full / Full | Multi-col exact Decimal sums, 15+ digit totals, read-back mismatch -> rollback |
| `K08` | Loss & Report Date Chronology | K8 | `inspect`, `preflight` | Claims datasets | `WARN` | Yes | — | Full / Full | `report_date < loss_date`, unparseable date strings |
| `K09` | Composite Key & Exact Row Uniqueness | K9 | `inspect`, `preflight` | `all` | `BLOCK` | Yes | `K9_PENCERE`, `K9_ORNEK`, `K9_KOPYA_ENGEL` | Bounded / Full | Exact duplicate rows, key collision, clean run sets `PASS` (not `-`) |
| `K10` | Period & Horizon Bounds | K10 | `inspect`, `preflight` | `all` | `WARN` | Yes | `K10_TARIH_ALT_YIL`, `K10_TARIH_UST_AY` | Full / Full | Pre-1990 dates, post-period dates, post-horizon dates |
| `K11` | Actuarial Plausibility | K11 | `inspect`, `preflight` | Claims & premium | `WARN` | Yes | `K11_Z`, `K11_Z_MIN_AY`, `K11_BUYUK_HASAR`, `K11_BENFORD_MAD`, `K11_BENFORD_MIN_N` | Full / Full | Exact Decimal z-score vs Oracle, large-claim cutoff, Benford MAD when `n >= min` |
| `K12` | Schema & Breakdown Code Drift | K12 | `inspect`, `preflight` | `all` | `WARN` | Yes | `K12_PENCERE`, `ANALIZ_GRUP` | Bounded / Full | Target-keyed schema drift across panel swaps, new/vanished breakdown codes |
| `K13` | Stratified Breakdown Reconciliation | K13 | `preflight`, `post_commit` | `all` | `BLOCK` | No | `K7_TOLERANS`, `ANALIZ_GRUP` | Full / Full | Per-group count & Decimal sum parity; fail closed if unable to execute |
| `K14` | Source & Plan Provenance / TOCTOU Integrity | K14 | `pre_commit` | `all` | `BLOCK` | No | — | Full / Full | Un-special mapped col edit, plan field edit, expired manifest -> `BLOCK` |
| `K15` | Record Lockstep Row Alignment | — | `preflight`, `pre_commit` | `all` | `BLOCK` | No | — | Full / Full | Reject staggered target start rows; verify uniform row range |
| `K16` | Transaction Readiness & Preflight Gate | — | `pre_commit` | `all` | `BLOCK` | No | — | Full / Full | Direct `Aktar` / `Ctrl+Shift+4` without manifest, unresolved `UNCERTAIN` tx |
| `K17` | Workbook Object & Feature Preservation | — | `inspect`, `preflight`, `pre_commit` | `all` | `BLOCK` | No | — | N/A / Full | Studio Preserve & Update blocks `.xlsm`, pivots, charts, PQ, external links |
| `K18` | Currency Consistency & ISO-4217 Guard | — | `inspect`, `preflight` | `all` | `BLOCK` | No | — | Full / Full | Mixed `TRY`/`USD` blocked under `block`; invalid ISO code rejected |
| `K19` | Financial Precision & Decimal Parse Integrity | — | `inspect`, `preflight` | `all` | `BLOCK` | No | — | Full / Full | Reject `vbDate`, `Boolean`, `#N/A` in amount cols; guard overflow |
| `K20` | Referential Integrity | — | `inspect`, `preflight` | `all` | `WARN` | Yes | — | Bounded / Full | Unknown LOB/company codes or orphan claim IDs on reserve snapshots |
| `K21` | Formula Injection & External-Link Security | — | `inspect`, `preflight`, `pre_commit` | `all` | `BLOCK` | No | — | Full / Full | `\t=cmd\|...`, `\u00A0=HYPERLINK`, `[ext.xlsx]`, `WEBSERVICE` rejected |
| `K22` | Snapshot vs. Incremental Semantics Gate | — | `preflight` | `all` | `BLOCK` | Yes | — | Full / Full | Appending duplicate `case_reserve_snapshot` for same period blocked |
| `K23` | Extended Actuarial Chronology | — | `inspect`, `preflight` | Claims & exposure | `WARN` | Yes | — | Full / Full | `settlement < report`, `policy_end < policy_start`, event `> valuation_date` |
| `K24` | Record-Level Content Reconciliation | — | `post_commit`, `rollback` | `all` | `BLOCK` | No | — | Bounded / Full | Sum-preserving row permutation or column swap detected via `R2-CELL-v1` SHA-256 |
| `K25` | Observation Horizon & Triangle Coverage | — | `inspect`, `preflight` | Claims datasets | `WARN` | Yes | — | Full / Full | Payments past max accident year covered by `observation_horizon_end`, partial year flagged |
| `K26` | Concurrency & Exclusive Lock Integrity | — | `pre_commit`, `rollback` | `all` | `BLOCK` | No | `KILIT_DAKIKA` | Full / Full | Cloud URL blocked, foreign lock blocked, prefix user `ali@PC1` vs `ali@PC10` distinct |
| `K27` | Capacity, Row Limit & Storage Availability | — | `preflight`, `pre_commit` | `all` | `BLOCK` | No | `DOSYA_MB` | Full / Full | Projected rows `> 1,048,576` blocked; insufficient free disk space blocked |
| `K28` | Policy & Approval Manifest Integrity | — | `preflight`, `pre_commit` | `all` | `BLOCK` | No | — | Full / Full | Out-of-bounds threshold (`tol > 0.01`, `lock < 1`) blocked; policy hash mismatch blocked |
| `K29` | Audit Trail & Backup Consistency | — | `pre_commit`, `post_commit`, `rollback` | `all` | `BLOCK` | No | `YEDEK_PARTI` | Full / Full | Corrupted `AuditEvent` hash chain or modified target fingerprint blocks undo/commit |
| `K30` | Post-Commit Persistence & Read-Back Verification | — | `post_commit` | `all` | `BLOCK` | No | — | Full / Full | Unsaved dirty workbook, mismatched persisted SHA-256, or failed audit write -> rollback/uncertain |

---

## 3. Independent Reference Oracle & Parity Rules

To prevent circular "two buggy engines agreeing with each other", verification uses a **pure Python stdlib Reference Oracle** (`verification/oracle/`, zero Polars/fastexcel/openpyxl dependencies, reading/checking canonical CSV/JSON fixtures with `decimal.Decimal`, `datetime.date`, `hashlib.sha256`, and straightforward loops):

- **Three-Way Parity Gate:** `Oracle == Studio == Excel` across shared test fixtures for:
  1. `R2-CELL-v1` & `CJSON-R2` SHA-256 vectors (`contracts/vectors/canonical_hash_vectors.json`).
  2. Number/date/filter parsing (`M14` filter DSL + numeric/date strict parsing).
  3. `K01`–`K30` control evaluations and separated rollup summary (`quality_score_measured`, `weighted_coverage_pct`, `release_eligibility`).
  4. `A1`–`A9` analytical outputs (specifically `A1` sums/percentiles, `A4` null-safe chain-ladder factors, `A9` claim/exposure decomposition).

---

## 4. Master Prompt II Implementation Work Packages

| Package | Scope | Primary Targets | Dependencies | Exit Verification Gate |
|---|---|---|---|---|
| **WP-01** | **Pure-Stdlib Reference Oracle & Contract Validator** | `verification/oracle/`, `verification/contracts/` | `contracts/` | Oracle passes all `canonical_hash_vectors.json`, K01–K30, and A1–A9 deterministic unit fixtures. |
| **WP-02** | **Excel Tooling, Static Gates & Security Hygiene** | `editions/excel/tools/vba_lint.py`, `source_checks.py`, `xlauto.py`, `test_enterprise.py`, `test_e2e.py`, `perf.py` | WP-01 | Linter catches unclosed procs, `With .Font`, multi-line continuations, lock leaks; `test_enterprise.py` fixed & passing. |
| **WP-03** | **Excel Core Hardening: Crypto, Precision, Identity, Locking** | `editions/excel/src/M01`, `M02`, `M12`, `M13`, `M15`, `M16`, `M19_Kripto.bas` (new), `Panel.cls`, `ThisWorkbook.cls` | WP-02 | VBA SHA-256 matches `canonical_hash_vectors.json` 100%; `MetinSayisi`/`SayiDegeri` parity with Oracle; atomic `.reconcilia.lock`; `K21`/`K26`/`K28` green. |
| **WP-04** | **Excel Transfer, Preflight, Rollback & Recovery (`M06` Split)** | `M03`–`M08`, `M10`, `M17_KontrolMotoru.bas`, `M18_Mutabakat.bas` | WP-03 | Resolves RT-01..RT-05, RT-07..RT-14, RT-16, RT-17; native Excel E2E + rollback/divergence tests 100% pass. |
| **WP-05** | **Excel Analytics Fixes & Externalized Docs** | `editions/excel/src/M09_Kilavuz.bas`, `M11_Analiz.bas`, `docs/` | WP-01, WP-04 | Fixes `A1Profil`, `TabloYaz`, `A4Ucgen`, `A9Ayrisim`; removes `Gelistirici` source dump; parity with Oracle on A1–A9. |
| **WP-06** | **Studio Core Engine, Contracts, Caching & Oracle Parity** | `editions/studio/src/reconcilia_studio/core/` (ingestion, Polars/Decimal engine, Parquet cache, `K01`–`K30`, `A1`–`A9`) | WP-01 | 100% parity with Reference Oracle across K01–K30 & A1–A9; `fastexcel` + `Polars` verified on Python 3.12–3.15. |
| **WP-07** | **Studio Recoverable Transaction, SQLite Audit & Excel IO** | `editions/studio/src/reconcilia_studio/tx/` (`Generate` XlsxWriter, `Preserve & Update` scoped openpyxl + `K17`, SQLite WAL journal, `os.replace`) | WP-06 | Fault-injection rollback, `K17` fail-closed, `K29` hash-chain, `K30` read-back all pass. |
| **WP-08** | **Studio PySide6-Essentials Desktop UI (9 Views) & Localization** | `editions/studio/src/reconcilia_studio/ui/`, `i18n/tr.json`, `i18n/en.json` | WP-06, WP-07 | All 9 real views, 4-step workflow, worker progress & cooperative cancellation verified without mock controls. |
| **WP-09** | **Three-Way Parity & Scale Benchmark Suite** | `verification/parity/`, `verification/benchmarks/` | WP-04, WP-05, WP-08 | `Oracle == Studio == Excel` parity green; full `10k`–`1M` row benchmark table populated. |
| **WP-10** | **Offline Packaging, Signed Release Pipeline & Final Audit** | `packaging/`, `editions/excel/tools/release.py` | WP-09 | Offline wheelhouse manifest, Authenticode readiness, clean CI, final GO review. |

---

## 5. Baseline Red Team Reconciliation (38 Findings)

Prior to Master Prompt II execution, an independent baseline Red Team pass against foundation commit `1baf32a` cataloged **38 findings** (`35` historical `RT-01`–`RT-35` plus `3` newly observed items `NEW-01`–`NEW-03`). A minor summary discrepancy between the two premature baseline reports is reconciled here as the authoritative baseline tally:

- **Reconciled Breakdown (`38` total):**
  - **OPEN `P0` (`10`):** `RT-01`, `RT-02`, `RT-04`, `RT-07`, `RT-10`, `RT-11`, `RT-19`, `RT-30`, `NEW-01`, `NEW-03`. *(Note: the baseline `RELEASE_GATE.json` prematurely reported `9` by omitting `NEW-01` from its summary integer.)*
  - **OPEN `P1` (`16`):** `RT-03`, `RT-05`, `RT-08`, `RT-09`, `RT-12`, `RT-13`, `RT-14`, `RT-15`, `RT-16`, `RT-17`, `RT-18`, `RT-22`, `RT-24`, `RT-25`, `RT-29`, `RT-31`.
  - **PARTIALLY CLOSED `P1` (`4`):** `RT-06`, `RT-27`, `RT-28`, `RT-33`. *(Note: the baseline `RELEASE_GATE.json` combined partially closed `P1` items inconsistently as `18` open `P1`s.)*
  - **OPEN `P2` (`4`):** `RT-20`, `RT-23`, `RT-26`, `NEW-02`.
  - **CLOSED (`3`):** `RT-32`, `RT-34`, `RT-35`.
  - **ACCEPTED LIMITATION (`1`):** `RT-21` (VBA 64KB per-procedure ceiling).

### Mapping of Newly Identified Baseline Findings into Work Packages

| Finding ID | Severity | Description | Assigned Work Package | Verification Requirement |
|---|---|---|---|---|
| `NEW-01` | `P0` | Master Prompt II packages (`WP-01`–`WP-10`) unimplemented on `1baf32a` (`0` Studio/Oracle `.py` files; legacy VBA unmodified) | `WP-01`–`WP-10` | All gates `G1`–`G8` executed with retained evidence |
| `NEW-02` | `P2` | `.github/workflows/ci.yml` uses floating `@v4`/`@v5` action tags | `WP-10` | Pin workflow action versions and document SHA-pinning policy in `.github/workflows/ci.yml` |
| `NEW-03` | `P0` | Built `.xlsm` crashes during `10k` `Aktar` (`COM -2146788248`) due to persisted `UserInterfaceOnly` sheet protection | `WP-03`, `WP-04` | `SayfaAc`/`SayfaKilitle` wrappers on programmatic writes + full `perf.py` and `test_e2e.py` passing |

