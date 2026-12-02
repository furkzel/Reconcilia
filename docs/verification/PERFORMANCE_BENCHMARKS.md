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
