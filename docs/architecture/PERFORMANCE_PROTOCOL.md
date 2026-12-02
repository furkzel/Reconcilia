# Reconcilia v2.0 — Performance & Benchmarking Protocol

---

## 1. Benchmark Matrix & Standardized Datasets

All benchmark measurements MUST execute against deterministic synthetic actuarial datasets generated with standardized schemas (Policy/Claim ID text preserving leading zeros & 19 digits, Decimal Amount columns, ISO/Excel Loss Date, Report Date, Settlement Date, Breakdown Code, Insurer Name, and filler text/numeric attributes across 30 columns):

| Tier | Source Rows | Master Target Rows | Columns | Primary Purpose |
|---|---|---|---|---|
| **T1 (Smoke / Unit Scale)** | `10,000` | `10,000` | `10`–`30` | Fast CI & Excel COM regression baseline |
| **T2 (Medium Monthly)** | `100,000` | `100,000` | `30` | Multi-panel workbook & Studio memory scaling |
| **T3 (Large Corporate)** | `500,000` | `500,000` | `30` | Excel COM vs Studio streaming crossover evaluation |
| **T4 (Legacy Reference)** | `200,000` | `870,000` | `30` | Direct comparison against historical v1.0 `870k` workload |
| **T5 (Near-Excel Limit)** | `50,000` | `998,000` (projected `1,048,000`) | `30` | `K27` capacity gate & boundary stress test |

---

## 2. Mandatory Measurement Dimensions (12 Metrics)

Every benchmark report for Reconcilia Studio and Reconcilia Excel MUST capture all 12 dimensions:

1. **Cold ingestion time** (uncached `.xlsx` read from disk; OS cache state documented, Parquet cache cleared).
2. **Warm ingestion time** (Studio Parquet cache hit vs Excel open-workbook in-memory read — **reported separately from cold!**).
3. **Schema extraction & type inference time** (`DatasetSchema`).
4. **Mapping & filter evaluation time** (`Auto-map` + `M14` filter evaluation).
5. **Control validation time** (`K01`–`K28` preflight).
6. **Reconciliation time** (`K07` + `K13` + `K24` read-back).
7. **Workbook output / persistence time** (Excel write + save; Studio `Generate` vs `Preserve & Update` + `os.replace` + `K30`).
8. **End-to-end operation time** (user trigger to `COMMITTED_VERIFIED`).
9. **Peak RSS memory (MB)** (monitored via `psutil` / Windows `GetProcessMemoryInfo` for Studio Python process and `EXCEL.EXE`).
10. **Temporary disk storage (MB)** (peak backup + staging + Parquet cache footprint).
11. **Cancellation latency (ms)** (time from cancel signal to worker stop & safe cleanup during `T4`/`T5`).
12. **Cache invalidation & startup/install metrics** (cold app launch time, offline wheelhouse install time, cache miss latency after 1-cell target edit).

### Strict Comparability Rules
- **Equivalent workloads only:** Never compare a **warm cached** Studio run against a **cold uncached** Excel run and claim an unconditional speedup. Always publish cold-vs-cold AND warm-vs-warm tables side by side with exact feature scope (`K09`/`K24` full scan vs bounded window).
- **No fabricated targets or extrapolated timings:** Unmeasured tiers MUST be labeled `NOT_MEASURED`.

---

## 3. Observed Baseline Measurements (Pre-Reformation Legacy v1.1)

Recorded directly on host (`Windows 11 10.0.26200.0`, Python `3.13.17`, Microsoft Excel `16.0.20625.20142`) on 2026-12-02 (`.local/baseline-runs/`):

| Workload | Build / Setup | `Yenile` | `OtomatikEslestir` | `OnKontrol` | `Aktar` | `Analiz` | Status / Notes |
|---|---|---|---|---|---|---|---|
| `build.py --new` (v1.1) | `35.63s` (`SifirdanKur` `13.9s`) | — | — | — | — | — | **PASS** (`compile: ok`) |
| **T1 (`10k × 10`, 1 panel)** (`perf.py`) | — | `0.25s` | `0.26s` | `0.70s` | **CRASH (`-2146788248`)** | `NOT_RUN` | **FAIL**: `Aktar` crashed on protected sheet (`M13_Koruma` `UserInterfaceOnly` non-persistence) |
| **T2–T5 (`100k`–`1M`)** | — | `NOT_MEASURED` | `NOT_MEASURED` | `NOT_MEASURED` | `NOT_MEASURED` | `NOT_MEASURED` | Blocked on T1 `Aktar` protected-sheet fix in MP-II |

*(Historical unverified reference note: legacy v1.0 `README.md` cited v1.0 200k/300k/870k timings prior to K9–K14 addition; those v1.0 numbers are excluded as current baseline evidence because v1.1 never ran `perf.py` successfully.)*

---

## 4. Measurable Acceptance Targets for Master Prompt II / III

Targets are derived conservatively from observed T1 Excel overhead (`~1.21s` pre-write on 10k) and Rust/Polars/XlsxWriter architectural bounds, to be empirically verified and calibrated in `WP-09`:

| Metric / Tier | Reconcilia Excel Acceptance Target | Reconcilia Studio Acceptance Target |
|---|---|---|
| **T1 (`10k × 30`) End-to-End** | `< 8s`, 100% `K01`–`K30` pass, zero COM errors | `< 3s` cold (Inspect + Generate), `< 1s` warm |
| **T3 (`500k × 30`) End-to-End** | Functional without crash/OOM (bounded `K09`/`K12` window disclosed) | `< 20s` cold Inspect + `K01`–`K28`; `< 35s` cold Generate; `< 1.5 GB` peak RSS |
| **T4 (`200k` src / `870k` master)** | Baseline regression parity + full recovery verified | `< 30s` cold Inspect/Validate; `< 5s` warm cache; `< 2.0 GB` peak RSS |
| **T5 (`998k` master) Capacity Gate** | `K27` accurately detects `> 1,048,576` overflow and `BLOCK`s cleanly | `K27` blocks `> 1,048,576` overflow cleanly; `< 150ms` cancellation latency during `PREFLIGHT` |
| **Studio Startup Time** | N/A | `< 2.5s` cold GUI launch to interactive `Overview` |
