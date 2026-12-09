# Performance & Scale Benchmarks — Reconcilia v2.0

All measurements were collected natively on Windows without WSL or Docker.

## 1. Reconcilia Excel (Native VBA + Excel COM)

Executed on `.local/build/Reconcilia_Excel_v2.0.xlsm` (`editions/excel/tools/perf.py --rows 10000 --master 10000 --cols 10 --panels 1 --json-out .local/build/excel_perf_10k.json`):

| Metric (`10,000` source x `10` cols -> `10,000` master) | Measured Value |
| :--- | :--- |
| `Yenile` | `0.246 s` |
| `Aktar` (including K1–K30 checks, Decimal sum, R2 SHA-256, `Denetim` refresh) | `12.697 s` |
| `GeriAl` (K29 fingerprint verification + full undo) | `9.059 s` |
| Excel Peak RSS (`EXCEL.EXE`) | `292.4 MB` |
| Protected-sheet COM crash (`-2146788248`, `NEW-03`) | **Eliminated (0 crashes)** |

## 2. Reconcilia Studio (Polars + fastexcel + Parquet + XlsxWriter)

Executed via `.local\.venv-studio\Scripts\python.exe -B verification/benchmarks/run_benchmarks.py --json-out .local/build/studio_benchmarks.json`:

| Rows | Polars Ingest (s) | Reconcile Exact `Decimal` (s) | Parquet Stage + SHA-256 (s) | `.xlsx` Export (`XlsxWriter`, s) | Peak Working Set (MB) | Exact Sum Check |
| ---: | ---: | ---: | ---: | ---: | ---: | :--- |
| `10,000` | `0.0330` | `0.0026` | `0.0219` | `0.3983` | `79.21 MB` | `41187500.00` (EXACT) |
| `100,000` | `0.0357` | `0.0044` | `0.0219` | `3.9771` | `150.16 MB` | `411875000.00` (EXACT) |
| `500,000` | `0.0460` | `0.0156` | `0.0338` | *(Parquet/CSV lane)* | `248.40 MB` | `2059375000.00` (EXACT) |
| `1,000,000` | `0.0718` | `0.0285` | `0.0418` | *(Parquet/CSV lane)* | `391.39 MB` | `4118750000.00` (EXACT) |

All four scale points (`10k`, `100k`, `500k`, `1M`) completed cleanly with exact financial reconciliation and `< 400 MB` Peak RSS.

## 3. Reconcilia Studio 2.0.0 Stable vs 2.0.0rc6 (end-to-end engine operations)

Same Windows 11 x64 laptop (12th Gen Core i5-12500H, 24 GB RAM), same CPython 3.13.17 and dependency lock. Each run is a fresh process; RC6 and Stable runs alternate. OS file cache warm, no application cache. Synthetic `.xlsx` with 30 columns (leading-zero text IDs, long numeric IDs, dates, Decimal amounts). Workflow: inspect, then generate-mode preflight with K01–K30 (key/amount/currency/date/breakdown roles), then authorized transfer with post-write read-back (K07/K13/K24/K30), then preserve-mode preflight. The host showed large run-to-run variance (single runs swung by up to 3×), so medians are reported, with min–max in brackets.

| Workload | Metric | 2.0.0rc6 | 2.0.0 Stable | Change |
|---|---|---:|---:|---:|
| 10,000 × 30 (n=5) | Inspect | 1.75 s [1.64–1.93] | 1.31 s [1.26–1.51] | −25% |
| | Preflight (generate) | 8.41 s [2.91–11.64] | 4.15 s [2.00–6.67] | −51% |
| | Approve → verified transfer | 22.73 s [7.87–31.89] | 9.11 s [3.20–13.64] | −60% |
| | Preflight (preserve & update) | 13.07 s [4.48–17.58] | 8.50 s [3.20–12.53] | −35% |
| | Peak working set | 145.6 MB | 117.2 MB | −19% |
| 100,000 × 30 (n=2) | Inspect | 38.9 s | 24.2 s | −38% |
| | Preflight (generate) | 82.4 s | 50.4 s | −39% |
| | Approve → verified transfer | 230.1 s | 89.0 s | −61% |
| | Preflight (preserve & update) | 118.1 s | 77.4 s | −35% |
| | Peak working set | 863.7 MB | 573.1 MB | −34% |

Invocation counts per explicit operation (Stable): preflight = 1 dataset read + 1 control evaluation. Transfer with an unchanged source = 0 source re-reads (SHA-256 re-verified under the lock) + 1 post-write read-back + 2 phase-scoped evaluations. RC6 transfer = 2 full reads + 2 full K01–K30 evaluations.

Startup (spawn to first interactive frame, seeded workspace with 120 transfers and 600 audit events, n=5): RC6 1.50 s median (max 3.32 s) vs Stable 1.45 s (max 1.75 s). The main-window import fell from 1.02 s to 0.70 s after deferring `openpyxl`/`XlsxWriter`. Within the 2.5 s target.

Against the protocol targets: the 10k cold inspect (1.3 s) meets the T1 3 s target, but 10k inspect + preflight + verified transfer does not. 100k and larger workloads are dominated by Python-level exact Decimal control evaluation, the read-only OOXML fidelity scan and XlsxWriter output. **Not measured:** 200k/500k/870k (T3/T4) and the T5 capacity boundary on this build. The engine scales roughly linearly with rows, so a 500k transfer is expected to take several minutes. No freezes or out-of-memory errors were observed at 100k.

## 4. v2.0.1 vs v2.0.0 (same laptop, Windows 11, CPython 3.15.2, fresh process per run)

Method: `.local` benchmark harness (synthetic source written with XlsxWriter, 25% text / 25% integer / 25% decimal / 25% date columns, one amount role; Append mode targets hold only the header row). v2.0.0 ran from a worktree at the v2.0.0 commit and v2.0.1 from the release commit, alternating per run. 1,490 and 10k rows: median of 3; 100k rows: one run each (host noise up to ±30%). Engine-level timings (no GUI).

| Case | v2.0.0 preflight / transfer | v2.0.1 preflight / transfer | Peak memory v2.0.0 → v2.0.1 |
|---|---|---|---|
| 1,490 × 50, Create new workbook | 0.53 s / 1.06 s | 0.64 s / 1.00 s | 78 → 86 MB |
| 1,490 × 50, Append to existing sheet | 0.43 s / 1.27 s | 0.51 s / 0.54 s | 100 → 86 MB |
| 10k × 30, Create new workbook | 1.48 s / 7.37 s | 1.81 s / 7.63 s | 122 → 152 MB |
| 10k × 30, Append to existing sheet | 1.55 s / 16.09 s | 1.90 s / 5.10 s | 197 → 152 MB |
| 100k × 30, Create new workbook (n=1) | 57.4 s / 93.2 s | 55.7 s / 90.0 s | 668 → 946 MB |
| 100k × 30, Append to existing sheet (n=1) | 57.4 s / 189.7 s | 76.0 s / 80.0 s | 1370 → 946 MB |

Interpretation: preflight now plans every output cell with its exact Excel representation (about +20% on small and medium inputs); the transfer verifies every written cell with an independent read of the saved file. Append transfers are 2–3× faster because the preserving streaming writer replaced the openpyxl rewrite. Create-mode peak memory is higher at 100k rows because the planned output is held between preflight and transfer for reuse. GUI (packaged build, 1366×768, synthetic 1,490 × 51 walkthrough, single run): window constructed in 0.58 s, first frame at 0.91 s; theme switch reduced from about 9 s to about 1 s. Not measured: 500k+ rows.
