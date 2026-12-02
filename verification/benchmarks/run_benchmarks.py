"""Reproducible Studio performance benchmarks across 10k, 100k, 500k, and 1M rows."""
from __future__ import annotations

import argparse
import csv
import datetime as dt
import json
import os
import tempfile
import time
from decimal import Decimal
from pathlib import Path
from typing import Any

import polars as pl

from reconcilia_studio.core import analytics as an_mod
from reconcilia_studio.core.canonical import hash_records_r2, sha256_file
from reconcilia_studio.core.readers import read_dataset_df
from reconcilia_studio.tx.excel_writer import generate_excel_workbook


def _get_peak_rss_mb() -> float | None:
    try:
        import ctypes
        from ctypes import wintypes

        class PROCESS_MEMORY_COUNTERS(ctypes.Structure):
            _fields_ = [
                ("cb", wintypes.DWORD),
                ("PageFaultCount", wintypes.DWORD),
                ("PeakWorkingSetSize", ctypes.c_size_t),
                ("WorkingSetSize", ctypes.c_size_t),
                ("QuotaPeakPagedPoolUsage", ctypes.c_size_t),
                ("QuotaPagedPoolUsage", ctypes.c_size_t),
                ("QuotaPeakNonPagedPoolUsage", ctypes.c_size_t),
                ("QuotaNonPagedPoolUsage", ctypes.c_size_t),
                ("PagefileUsage", ctypes.c_size_t),
                ("PeakPagefileUsage", ctypes.c_size_t),
            ]

        pmc = PROCESS_MEMORY_COUNTERS()
        pmc.cb = ctypes.sizeof(pmc)
        k32 = ctypes.windll.kernel32
        k32.GetCurrentProcess.restype = wintypes.HANDLE
        h = k32.GetCurrentProcess()
        psapi = ctypes.WinDLL("psapi")
        psapi.GetProcessMemoryInfo.argtypes = [wintypes.HANDLE, ctypes.POINTER(PROCESS_MEMORY_COUNTERS), wintypes.DWORD]
        psapi.GetProcessMemoryInfo.restype = wintypes.BOOL
        if psapi.GetProcessMemoryInfo(h, ctypes.byref(pmc), pmc.cb):
            return round(pmc.PeakWorkingSetSize / (1024 * 1024), 2)
    except Exception:
        pass
    return None


def _write_synthetic_csv(path: Path, n_rows: int) -> Decimal:
    total = Decimal("0")
    companies = ("AXA", "ALLIANZ", "MAPFRE", "HDI")
    branches = ("OTO", "HAYAT")
    with open(path, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["POLNO", "HASAR", "TUTAR", "SIRKET", "BRANS", "CCY"])
        for i in range(n_rows):
            amt_s = f"{1000 + (i % 500) * 12.50:.2f}"
            total += Decimal(amt_s)
            w.writerow([
                f"{i + 1:08d}",
                f"2025-{(i % 12) + 1:02d}-{(i % 28) + 1:02d}",
                amt_s,
                companies[i % 4],
                branches[i % 2],
                "TRY",
            ])
    return total


def run_scale_benchmark(n_rows: int, tmp_dir: Path) -> dict[str, Any]:
    csv_path = tmp_dir / f"bench_{n_rows}.csv"
    pq_path = tmp_dir / f"bench_{n_rows}.parquet"

    t0 = time.perf_counter()
    expected_sum = _write_synthetic_csv(csv_path, n_rows)
    t_gen = time.perf_counter() - t0

    t1 = time.perf_counter()
    df, _ = read_dataset_df(csv_path)
    t_ingest = time.perf_counter() - t1

    t2 = time.perf_counter()
    df_filtered = df.filter(pl.col("SIRKET").is_in(["AXA", "MAPFRE"]))
    # Exact Decimal sum via scaled integer arithmetic in Polars (cents precision = exact for 2dp)
    sum_cents = (
        df.select((pl.col("TUTAR").cast(pl.Decimal(scale=2)) * 100).cast(pl.Int64).sum()).item()
    )
    observed_sum = Decimal(sum_cents) / Decimal("100")
    assert observed_sum == expected_sum, f"{observed_sum} != {expected_sum}"
    t_reconcile = time.perf_counter() - t2

    t3 = time.perf_counter()
    df.write_parquet(pq_path)
    _ = sha256_file(pq_path)
    t_stage = time.perf_counter() - t3

    xlsx_export_sec: float | None = None
    if n_rows <= 100_000:
        xlsx_path = tmp_dir / f"bench_{n_rows}.xlsx"
        t4 = time.perf_counter()
        headers = df.columns
        rows = [list(r) for r in df.head(min(n_rows, 100_000)).iter_rows()]
        generate_excel_workbook(xlsx_path, "Ana", headers, rows, preserve_text_cols={1}, amount_target_cols=[3])
        xlsx_export_sec = round(time.perf_counter() - t4, 4)

    return {
        "rows": n_rows,
        "filtered_rows": int(df_filtered.height),
        "expected_decimal_sum": str(expected_sum),
        "observed_decimal_sum": str(observed_sum),
        "reconciled_exact": observed_sum == expected_sum,
        "csv_gen_sec": round(t_gen, 4),
        "polars_ingest_sec": round(t_ingest, 4),
        "reconcile_sec": round(t_reconcile, 4),
        "parquet_stage_hash_sec": round(t_stage, 4),
        "xlsx_export_sec": xlsx_export_sec,
        "peak_rss_mb": _get_peak_rss_mb(),
    }


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--scales", nargs="+", type=int, default=[10_000, 100_000, 500_000, 1_000_000])
    ap.add_argument("--json-out", required=True, type=Path)
    args = ap.parse_args()

    results: list[dict[str, Any]] = []
    with tempfile.TemporaryDirectory(prefix="reconcilia_bench_") as td:
        td_path = Path(td)
        for n in args.scales:
            res = run_scale_benchmark(n, td_path)
            results.append(res)
            print(json.dumps(res))

    payload = {
        "generated_at_utc": dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
        "benchmarks": results,
    }
    args.json_out.parent.mkdir(parents=True, exist_ok=True)
    args.json_out.write_text(json.dumps(payload, indent=2), encoding="utf-8")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
