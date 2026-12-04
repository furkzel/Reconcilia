"""Actuarial and operational analytical templates A1-A9 matching Reference Oracle."""
from __future__ import annotations

import datetime as dt
import math
from collections import Counter, defaultdict
from decimal import Decimal
from typing import Any

from .canonical import bh, parse_date_strict, parse_decimal_strict, sha256_cjson


def _nearest_rank(sorted_vals: list[Decimal], p: float) -> Decimal:
    idx = max(0, min(len(sorted_vals) - 1, math.ceil(p * len(sorted_vals)) - 1))
    return sorted_vals[idx]


_MEASURE_HEADER_TOKENS = {
    "TUTAR", "TUTARI", "PRIM", "PRIMI", "ODEME", "ODEMESI", "MUALLAK", "RESERVE",
    "AMOUNT", "AMT", "PAID", "SUM", "TOPLAM", "TOPLAMI", "NET", "BRUT", "GROSS",
    "KOMISYON", "KOMISYONU", "COMMISSION", "ADET", "ADEDI", "COUNT", "CNT",
    "ORAN", "ORANI", "RATE", "PCT", "PERCENT", "LIMIT", "LIMITI", "DEDUCTIBLE",
    "MUAF", "VERGI", "VERGISI", "TAX", "FEE", "COST", "BEDEL", "BEDELI", "PREMIUM",
    "LOSS", "INCURRED", "IBNR", "VALUE", "DEGER", "DEGERI", "BAKIYE", "BAKIYESI",
    "BALANCE", "FIYAT", "PRICE", "SHARE", "PAY", "PAYI",
}

_EXACT_ID_HEADERS = {
    "POL", "POLNO", "POLICE_NO", "POLICY_NO", "POLICY_ID", "TCKN", "TC_KIMLIK",
    "TC_KIMLIK_NO", "VKN", "VERGI_NO", "KIMLIK_NO", "DOSYA_NO", "HASAR_NO",
    "CLAIM_NO", "CLAIM_ID", "HESAP_NO", "ACCOUNT_NO", "IBAN", "PLAKA",
    "CUSTOMER_ID", "MUSTERI_NO", "MUSTERI_ID", "KAYIT_ID", "RECORD_ID",
    "SIRA_NO", "REF_NO", "REFERANS_NO", "KOD", "URUN_KOD", "BRANS_KOD",
    "ACENTE_KOD", "ID",
}


def _header_tokens(header: str) -> list[str]:
    hn = bh(header).upper()
    for ch in ("-", " ", "/", ".", "(", ")"):
        hn = hn.replace(ch, "_")
    return [p for p in hn.split("_") if p]


def _is_identifier_header(header: str) -> bool:
    parts = _header_tokens(header)
    if not parts:
        return False
    if any(p in _MEASURE_HEADER_TOKENS for p in parts):
        return False
    joined = "_".join(parts)
    compact = "".join(parts)
    if joined in _EXACT_ID_HEADERS or compact in _EXACT_ID_HEADERS:
        return True
    return parts[-1] in ("ID", "KOD", "KODU", "NO")


def _looks_like_text_code(val: Any) -> bool:
    if not isinstance(val, str):
        return False
    s = val.strip()
    if len(s) >= 2 and s[0] == "0" and s[1].isdigit() and s.isdigit():
        return True
    if len(s) >= 16 and s.isdigit():
        return True
    return False


def a1_profile(
    headers: list[str],
    rows: list[list[Any]],
    completeness_target: Decimal = Decimal("99.5"),
    column_schemas: dict[str, dict[str, Any]] | None = None,
) -> dict[str, Any]:
    """A1 Data Profile: exact Decimal sums without double-counting, nearest-rank percentiles, schema-first TEXT_CODE guard."""
    m = len(rows)
    schema_by_bh = {bh(str(k)): v for k, v in (column_schemas or {}).items()}
    out_rows: list[list[Any]] = []
    for c_idx, h in enumerate(headers):
        non_empty = 0
        distinct: set[str] = set()
        nums: list[Decimal] = []
        dates: list[dt.date] = []
        val_text_code = False
        has_frac_or_neg = False
        schema = schema_by_bh.get(bh(str(h)), {})
        role = str(schema.get("role", "")).lower()
        dtype = str(schema.get("data_type", "")).upper()
        p_tc = schema.get("preserve_text_code")
        explicit_force_numeric = (p_tc is False) or (role in ("amount", "measure")) or (dtype in ("DECIMAL", "INTEGER", "NUMERIC"))
        explicit_force_text_code = (p_tc is True) or (dtype == "TEXT_CODE") or (role == "identifier")

        for r in rows:
            v = r[c_idx] if c_idx < len(r) else None
            if v is None or (isinstance(v, str) and v.strip() == ""):
                continue
            non_empty += 1
            distinct.add(str(v).strip())
            if _looks_like_text_code(v):
                val_text_code = True
            ok_d, d = parse_date_strict(v) if not isinstance(v, (int, float, Decimal)) else (False, None)
            if ok_d and d is not None:
                dates.append(d)
            else:
                ok_n, dec = parse_decimal_strict(v)
                if ok_n and dec is not None:
                    nums.append(dec)
                    if dec < 0 or dec != dec.to_integral_value():
                        has_frac_or_neg = True

        header_id_hint = _is_identifier_header(str(h)) and not has_frac_or_neg
        if explicit_force_numeric:
            is_text_code = False
        elif explicit_force_text_code:
            is_text_code = True
        else:
            is_text_code = val_text_code or header_id_hint

        fill_pct = (Decimal(non_empty) / Decimal(m) * Decimal("100")).quantize(Decimal("0.1")) if m else Decimal("0.0")
        if non_empty == 0:
            col_type = "EMPTY"
            summary: list[Any] = [h, col_type, str(fill_pct), 0, None, None, None, None, None]
        elif len(dates) >= 0.6 * non_empty:
            col_type = "DATE"
            ds = sorted(dates)
            summary = [
                h,
                col_type,
                str(fill_pct),
                len(distinct),
                ds[0].isoformat(),
                ds[math.ceil(0.5 * len(ds)) - 1].isoformat(),
                ds[math.ceil(0.95 * len(ds)) - 1].isoformat(),
                ds[-1].isoformat(),
                None,
            ]
        elif is_text_code:
            col_type = "TEXT_CODE"
            summary = [h, col_type, str(fill_pct), len(distinct), None, None, None, None, None]
        elif len(nums) >= 0.6 * non_empty:
            col_type = "DECIMAL"
            ns = sorted(nums)
            total = sum(ns, Decimal("0"))
            summary = [
                h,
                col_type,
                str(fill_pct),
                len(distinct),
                str(ns[0]),
                str(_nearest_rank(ns, 0.5)),
                str(_nearest_rank(ns, 0.95)),
                str(ns[-1]),
                str(total),
            ]
        else:
            col_type = "TEXT"
            summary = [h, col_type, str(fill_pct), len(distinct), None, None, None, None, None]
        out_rows.append(summary)
    return {
        "contract_version": "2.0.0",
        "template_id": "A1",
        "template_version": "2.0",
        "granularity": "row",
        "valuation_date": None,
        "observation_horizon_end": None,
        "missing_cell_policy": "explicit_null_not_zero",
        "coverage_warnings": [] if m > 0 else ["Empty dataset"],
        "columns": [
            {"name": "COLUMN", "data_type": "TEXT"},
            {"name": "TYPE", "data_type": "TEXT"},
            {"name": "FILL_PCT", "data_type": "PERCENT"},
            {"name": "DISTINCT", "data_type": "INTEGER"},
            {"name": "MIN", "data_type": "TEXT"},
            {"name": "P50", "data_type": "TEXT"},
            {"name": "P95", "data_type": "TEXT"},
            {"name": "MAX", "data_type": "TEXT"},
            {"name": "SUM", "data_type": "DECIMAL"},
        ],
        "rows": out_rows,
        "summary_metrics": {"row_count": m, "below_completeness_target": sum(1 for r in out_rows if Decimal(r[2]) < completeness_target)},
        "provenance_hash": sha256_cjson({"template": "A1", "rows": out_rows}),
    }


def a2_mom_zscore(
    rows: list[dict[str, Any]],
    date_col: str,
    amount_col: str,
    z_threshold: Decimal = Decimal("3"),
) -> dict[str, Any]:
    """A2 Month-over-Month & Z-score chronology sorted strictly chronologically YYYY-MM."""
    monthly_sum: dict[str, Decimal] = defaultdict(Decimal)
    monthly_cnt: Counter[str] = Counter()
    for r in rows:
        ok_d, d = parse_date_strict(r.get(date_col))
        ok_n, n = parse_decimal_strict(r.get(amount_col))
        if ok_d and d is not None:
            ym = f"{d.year:04d}-{d.month:02d}"
            monthly_cnt[ym] += 1
            if ok_n and n is not None:
                monthly_sum[ym] += n

    months = sorted(monthly_cnt.keys())
    z_val: Decimal | None = None
    flagged = False
    if len(months) >= 3:
        prior = [monthly_sum[m] for m in months[:-1]]
        cur = monthly_sum[months[-1]]
        mean = sum(prior, Decimal("0")) / Decimal(len(prior))
        var = sum(((x - mean) ** 2 for x in prior), Decimal("0")) / Decimal(len(prior) - 1)
        std = Decimal(str(math.sqrt(float(var)))) if var > 0 else Decimal("0")
        if std > 0:
            z_val = ((cur - mean) / std).quantize(Decimal("0.0001"))
            flagged = abs(z_val) > z_threshold
    grand = sum(monthly_sum.values(), Decimal("0"))
    out_rows = [
        [m, monthly_cnt[m], str(monthly_sum[m]), str((monthly_sum[m] / grand * Decimal("100")).quantize(Decimal("0.01"))) if grand else "0.00"]
        for m in months
    ]
    return {
        "contract_version": "2.0.0",
        "template_id": "A2",
        "template_version": "2.0",
        "granularity": "row",
        "valuation_date": None,
        "observation_horizon_end": None,
        "missing_cell_policy": "explicit_null_not_zero",
        "coverage_warnings": [] if len(months) >= 3 else ["Fewer than 3 valid chronological months for z-score."],
        "columns": [
            {"name": "MONTH", "data_type": "TEXT"},
            {"name": "ROWS", "data_type": "INTEGER"},
            {"name": "TOTAL", "data_type": "DECIMAL"},
            {"name": "SHARE_PCT", "data_type": "PERCENT"},
        ],
        "rows": out_rows,
        "summary_metrics": {"latest_z_score": str(z_val) if z_val is not None else None, "flagged": flagged},
        "provenance_hash": sha256_cjson({"template": "A2", "rows": out_rows}),
    }


def a3_breakdown_company(
    rows: list[dict[str, Any]],
    row_col: str,
    col_col: str,
    amount_col: str,
    max_cols: int = 12,
) -> dict[str, Any]:
    """A3 Breakdown x Company pivot: ranks columns by measure, overflows cleanly into Diger."""
    piv: dict[str, dict[str, Decimal]] = defaultdict(lambda: defaultdict(Decimal))
    col_totals: dict[str, Decimal] = defaultdict(Decimal)
    row_totals: dict[str, Decimal] = defaultdict(Decimal)
    for r in rows:
        rk = str(r.get(row_col) or "(bos)").strip() or "(bos)"
        ck = str(r.get(col_col) or "(bos)").strip() or "(bos)"
        ok, dec = parse_decimal_strict(r.get(amount_col))
        amt = dec if (ok and dec is not None) else Decimal("0")
        piv[rk][ck] += amt
        col_totals[ck] += amt
        row_totals[rk] += amt

    sorted_cols = [c for c, _ in sorted(col_totals.items(), key=lambda kv: (-abs(kv[1]), kv[0]))]
    kept_cols = sorted_cols[:max_cols]
    has_other = len(sorted_cols) > max_cols
    disp_cols = kept_cols + (["Diger"] if has_other else [])
    sorted_rows = [rk for rk, _ in sorted(row_totals.items(), key=lambda kv: (-abs(kv[1]), kv[0]))]

    out_rows = []
    for rk in sorted_rows:
        line: list[Any] = [rk]
        for ck in kept_cols:
            line.append(str(piv[rk].get(ck, Decimal("0"))))
        if has_other:
            other_sum = sum((v for ck, v in piv[rk].items() if ck not in kept_cols), Decimal("0"))
            line.append(str(other_sum))
        line.append(str(row_totals[rk]))
        out_rows.append(line)

    return {
        "contract_version": "2.0.0",
        "template_id": "A3",
        "template_version": "2.0",
        "granularity": "row",
        "valuation_date": None,
        "observation_horizon_end": None,
        "missing_cell_policy": "explicit_null_not_zero",
        "coverage_warnings": [f"Collapsed {len(sorted_cols) - max_cols} columns into Diger."] if has_other else [],
        "columns": [{"name": row_col, "data_type": "TEXT"}] + [{"name": c, "data_type": "DECIMAL"} for c in disp_cols] + [{"name": "TOTAL", "data_type": "DECIMAL"}],
        "rows": out_rows,
        "summary_metrics": {"distinct_col_count": len(sorted_cols)},
        "provenance_hash": sha256_cjson({"template": "A3", "rows": out_rows}),
    }


def a4_chain_ladder(
    rows: list[dict[str, Any]],
    accident_col: str,
    dev_col: str,
    amount_col: str,
    valuation_date: dt.date,
    observation_horizon_end: dt.date,
    dataset_kind: str = "paid_incremental",
    tail_factor: Decimal = Decimal("1.000"),
) -> dict[str, Any]:
    """A4 Chain-Ladder triangle with explicit horizon, null unobserved cells, and zero-denom guard."""
    warnings: list[str] = []
    parsed: list[tuple[int, int, Decimal]] = []
    excluded = 0
    for r in rows:
        ok_a, da = parse_date_strict(r.get(accident_col))
        ok_g, dg = parse_date_strict(r.get(dev_col))
        ok_t, amt = parse_decimal_strict(r.get(amount_col))
        if not ok_a or not ok_g or not ok_t or da is None or dg is None or amt is None or dg < da:
            excluded += 1
            continue
        if dg > observation_horizon_end or dg > valuation_date:
            excluded += 1
            continue
        parsed.append((da.year, dg.year - da.year + 1, amt))

    if not parsed:
        return {
            "contract_version": "2.0.0",
            "template_id": "A4",
            "template_version": "2.0",
            "granularity": "row",
            "valuation_date": valuation_date.isoformat(),
            "observation_horizon_end": observation_horizon_end.isoformat(),
            "missing_cell_policy": "explicit_null_not_zero",
            "coverage_warnings": ["No valid observations within valuation horizon."],
            "columns": [{"name": "ACCIDENT_YEAR", "data_type": "INTEGER"}],
            "rows": [],
            "summary_metrics": {"excluded_rows": excluded},
            "provenance_hash": sha256_cjson({"template": "A4", "rows": []}),
        }

    min_ay = min(ay for ay, _, _ in parsed)
    max_ay = max(ay for ay, _, _ in parsed)
    max_obs_year = max(valuation_date.year, observation_horizon_end.year)
    max_dev = max(max(dev for _, dev, _ in parsed), max_obs_year - min_ay + 1)

    cell_sums: dict[tuple[int, int], Decimal] = {}
    for ay, dev, amt in parsed:
        key = (ay, dev)
        cell_sums[key] = cell_sums.get(key, Decimal("0")) + amt

    is_cumulative_input = dataset_kind in ("paid_cumulative", "incurred_cumulative")
    cum_tri: dict[tuple[int, int], Decimal | None] = {}
    for ay in range(min_ay, max_ay + 1):
        running = Decimal("0")
        seen_any = False
        max_possible_dev = max_obs_year - ay + 1
        for dev in range(1, max_dev + 1):
            if dev > max_possible_dev:
                cum_tri[(ay, dev)] = None
                continue
            if is_cumulative_input:
                cum_tri[(ay, dev)] = cell_sums.get((ay, dev))
            else:
                if (ay, dev) in cell_sums:
                    running += cell_sums[(ay, dev)]
                    seen_any = True
                    cum_tri[(ay, dev)] = running
                elif seen_any:
                    cum_tri[(ay, dev)] = running
                else:
                    cum_tri[(ay, dev)] = None

    ldfs: list[Decimal | None] = []
    for dev in range(1, max_dev):
        num = Decimal("0")
        den = Decimal("0")
        pairs = 0
        for ay in range(min_ay, max_ay + 1):
            c_j = cum_tri.get((ay, dev))
            c_next = cum_tri.get((ay, dev + 1))
            if c_j is not None and c_next is not None:
                num += c_next
                den += c_j
                pairs += 1
        if pairs == 0 or den <= 0:
            ldfs.append(None)
            warnings.append(f"Development {dev}->{dev + 1} factor unestimable (zero/negative/missing denominator).")
        else:
            ldfs.append((num / den).quantize(Decimal("0.0001")))

    out_rows = []
    for ay in range(min_ay, max_ay + 1):
        row_cells: list[Any] = [ay]
        for dev in range(1, max_dev + 1):
            v = cum_tri.get((ay, dev))
            row_cells.append(str(v) if v is not None else None)
        out_rows.append(row_cells)

    if observation_horizon_end.month < 12 or (observation_horizon_end.month == 12 and observation_horizon_end.day < 31):
        warnings.append(f"Partial calendar year at horizon {observation_horizon_end.isoformat()}.")

    return {
        "contract_version": "2.0.0",
        "template_id": "A4",
        "template_version": "2.0",
        "granularity": "row",
        "valuation_date": valuation_date.isoformat(),
        "observation_horizon_end": observation_horizon_end.isoformat(),
        "missing_cell_policy": "explicit_null_not_zero",
        "coverage_warnings": warnings,
        "columns": [{"name": "ACCIDENT_YEAR", "data_type": "INTEGER"}] + [{"name": f"DEV_{d}", "data_type": "DECIMAL"} for d in range(1, max_dev + 1)],
        "rows": out_rows,
        "summary_metrics": {
            "ldfs": [str(f) if f is not None else None for f in ldfs],
            "tail_factor": str(tail_factor),
            "excluded_rows": excluded,
            "is_cumulative_input": is_cumulative_input,
        },
        "provenance_hash": sha256_cjson({"template": "A4", "rows": out_rows, "ldfs": [str(f) if f is not None else None for f in ldfs]}),
    }


def a5_reporting_delay(
    rows: list[dict[str, Any]],
    loss_col: str,
    report_col: str,
    key_col: str | None = None,
    granularity: str = "claim",
) -> dict[str, Any]:
    """A5 Reporting delay distribution with explicit claim vs row granularity."""
    seen_claims: set[str] = set()
    buckets = Counter({"<0": 0, "0-30": 0, "31-90": 0, "91-180": 0, "181-365": 0, "366-730": 0, ">730": 0, "INVALID": 0})
    lags: list[int] = []
    for r in rows:
        if granularity == "claim" and key_col:
            k = str(r.get(key_col) or "").strip()
            if k in seen_claims:
                continue
            seen_claims.add(k)
        ok_l, dl = parse_date_strict(r.get(loss_col))
        ok_r, dr = parse_date_strict(r.get(report_col))
        if not ok_l or not ok_r or dl is None or dr is None:
            buckets["INVALID"] += 1
            continue
        lag = (dr - dl).days
        lags.append(lag)
        if lag < 0:
            buckets["<0"] += 1
        elif lag <= 30:
            buckets["0-30"] += 1
        elif lag <= 90:
            buckets["31-90"] += 1
        elif lag <= 180:
            buckets["91-180"] += 1
        elif lag <= 365:
            buckets["181-365"] += 1
        elif lag <= 730:
            buckets["366-730"] += 1
        else:
            buckets[">730"] += 1

    order = ["<0", "0-30", "31-90", "91-180", "181-365", "366-730", ">730", "INVALID"]
    out_rows = [[b, buckets[b]] for b in order]
    mean_lag = str((Decimal(sum(lags)) / Decimal(len(lags))).quantize(Decimal("0.01"))) if lags else None
    return {
        "contract_version": "2.0.0",
        "template_id": "A5",
        "template_version": "2.0",
        "granularity": granularity if key_col else "row",
        "valuation_date": None,
        "observation_horizon_end": None,
        "missing_cell_policy": "explicit_null_not_zero",
        "coverage_warnings": [f"{buckets['<0']} negative reporting lag(s)."] if buckets["<0"] > 0 else [],
        "columns": [{"name": "BUCKET", "data_type": "TEXT"}, {"name": "COUNT", "data_type": "INTEGER"}],
        "rows": out_rows,
        "summary_metrics": {"mean_lag_days": mean_lag, "valid_count": len(lags)},
        "provenance_hash": sha256_cjson({"template": "A5", "rows": out_rows}),
    }


def a6_large_losses(
    rows: list[dict[str, Any]],
    key_col: str,
    amount_col: str,
    top_n: int = 20,
    granularity: str = "claim",
) -> dict[str, Any]:
    """A6 Top-N large losses: aggregates per claim key when granularity='claim'."""
    agg: dict[str, Decimal] = defaultdict(Decimal)
    items: list[tuple[str, Decimal]] = []
    for idx, r in enumerate(rows, 1):
        ok, dec = parse_decimal_strict(r.get(amount_col))
        if not ok or dec is None:
            continue
        k = str(r.get(key_col) or f"ROW_{idx}").strip()
        if granularity == "claim":
            agg[k] += dec
        else:
            items.append((k, dec))
    ranked = sorted(agg.items() if granularity == "claim" else items, key=lambda kv: (-kv[1], kv[0]))[:top_n]
    out_rows = [[i, k, str(v)] for i, (k, v) in enumerate(ranked, 1)]
    return {
        "contract_version": "2.0.0",
        "template_id": "A6",
        "template_version": "2.0",
        "granularity": granularity,
        "valuation_date": None,
        "observation_horizon_end": None,
        "missing_cell_policy": "explicit_null_not_zero",
        "coverage_warnings": [],
        "columns": [{"name": "RANK", "data_type": "INTEGER"}, {"name": "KEY", "data_type": "TEXT"}, {"name": "AMOUNT", "data_type": "DECIMAL"}],
        "rows": out_rows,
        "summary_metrics": {"top_n": len(out_rows)},
        "provenance_hash": sha256_cjson({"template": "A6", "rows": out_rows}),
    }


def a7_transfer_impact(audit_records: list[dict[str, Any]]) -> dict[str, Any]:
    """A7 Transfer impact for latest batch, excluding individually undone transfers."""
    active = [r for r in audit_records if r.get("event_type") == "COMMIT_VERIFIED" and not r.get("undone")]
    if not active:
        out_rows: list[list[Any]] = []
    else:
        latest_batch = max(r.get("batch_no", 1) for r in active)
        out_rows = [
            [r.get("panel_no", 1), r.get("rows", 0), str(r.get("source_sum", "0")), str(r.get("target_pre", "0")), str(r.get("target_post", "0"))]
            for r in active
            if r.get("batch_no", 1) == latest_batch
        ]
    return {
        "contract_version": "2.0.0",
        "template_id": "A7",
        "template_version": "2.0",
        "granularity": "row",
        "valuation_date": None,
        "observation_horizon_end": None,
        "missing_cell_policy": "explicit_null_not_zero",
        "coverage_warnings": [],
        "columns": [
            {"name": "PANEL", "data_type": "INTEGER"},
            {"name": "ROWS", "data_type": "INTEGER"},
            {"name": "SOURCE_SUM", "data_type": "DECIMAL"},
            {"name": "TARGET_PRE", "data_type": "DECIMAL"},
            {"name": "TARGET_POST", "data_type": "DECIMAL"},
        ],
        "rows": out_rows,
        "summary_metrics": {"active_transfers_in_batch": len(out_rows)},
        "provenance_hash": sha256_cjson({"template": "A7", "rows": out_rows}),
    }


def a8_control_trend(control_history: list[dict[str, Any]]) -> dict[str, Any]:
    """A8 Control finding trend counting WARN and BLOCK findings only across K01-K30."""
    counts: dict[tuple[str, str], int] = Counter()
    months: set[str] = set()
    for ev in control_history:
        m = str(ev.get("month", ""))
        cid = str(ev.get("control_id", ""))
        st = str(ev.get("status", ""))
        if m and cid and st in ("WARN", "BLOCK"):
            months.add(m)
            counts[(cid, m)] += 1
    sorted_m = sorted(months)
    out_rows = []
    for k in range(1, 31):
        cid = f"K{k:02d}"
        out_rows.append([cid] + [counts[(cid, m)] for m in sorted_m])
    return {
        "contract_version": "2.0.0",
        "template_id": "A8",
        "template_version": "2.0",
        "granularity": "row",
        "valuation_date": None,
        "observation_horizon_end": None,
        "missing_cell_policy": "explicit_null_not_zero",
        "coverage_warnings": [],
        "columns": [{"name": "CONTROL", "data_type": "TEXT"}] + [{"name": m, "data_type": "INTEGER"} for m in sorted_m],
        "rows": out_rows,
        "summary_metrics": {"total_findings": sum(counts.values())},
        "provenance_hash": sha256_cjson({"template": "A8", "rows": out_rows}),
    }


def a9_frequency_severity(
    rows: list[dict[str, Any]],
    date_col: str,
    amount_col: str,
    key_col: str | None = None,
    exposure_col: str | None = None,
) -> dict[str, Any]:
    """A9 Frequency/severity decomposition separating row_count, unique_claim_count, and exposure frequency."""
    buckets: dict[str, dict[str, Any]] = defaultdict(lambda: {"rows": 0, "claims": set(), "sum": Decimal("0"), "exposure": Decimal("0"), "exp_keys": set()})
    for r in rows:
        ok_d, d = parse_date_strict(r.get(date_col))
        if not ok_d or d is None:
            continue
        ym = f"{d.year:04d}-{d.month:02d}"
        b = buckets[ym]
        b["rows"] += 1
        if key_col and r.get(key_col) is not None:
            b["claims"].add(str(r[key_col]).strip())
        ok_n, dec = parse_decimal_strict(r.get(amount_col))
        if ok_n and dec is not None:
            b["sum"] += dec
        if exposure_col and r.get(exposure_col) is not None:
            ok_e, exp = parse_decimal_strict(r.get(exposure_col))
            if ok_e and exp is not None:
                ek = str(r.get(key_col, f"ROW_{b['rows']}"))
                if ek not in b["exp_keys"]:
                    b["exp_keys"].add(ek)
                    b["exposure"] += exp

    months = sorted(buckets.keys())
    out_rows = []
    for m in months:
        b = buckets[m]
        c_cnt = len(b["claims"]) if key_col else None
        sev_claim = (b["sum"] / Decimal(c_cnt)).quantize(Decimal("0.01")) if (c_cnt and c_cnt > 0) else None
        freq_exp = (Decimal(c_cnt) / b["exposure"]).quantize(Decimal("0.0001")) if (c_cnt is not None and b["exposure"] > 0) else None
        out_rows.append([
            m,
            b["rows"],
            c_cnt,
            str(b["exposure"]) if exposure_col else None,
            str(b["sum"]),
            str(sev_claim) if sev_claim is not None else None,
            str(freq_exp) if freq_exp is not None else None,
        ])

    warnings = []
    if not key_col:
        warnings.append("No claim key column provided; unique_claim_count unavailable.")
    if not exposure_col:
        warnings.append("No exposure column provided; exposure-based claim_frequency unavailable.")

    granularity = "policy_exposure" if (key_col and exposure_col) else ("claim" if key_col else "row")
    return {
        "contract_version": "2.0.0",
        "template_id": "A9",
        "template_version": "2.0",
        "granularity": granularity,
        "valuation_date": None,
        "observation_horizon_end": None,
        "missing_cell_policy": "explicit_null_not_zero",
        "coverage_warnings": warnings,
        "columns": [
            {"name": "MONTH", "data_type": "TEXT"},
            {"name": "ROW_COUNT", "data_type": "INTEGER"},
            {"name": "CLAIM_COUNT", "data_type": "INTEGER"},
            {"name": "EXPOSURE", "data_type": "DECIMAL"},
            {"name": "AMOUNT_SUM", "data_type": "DECIMAL"},
            {"name": "CLAIM_SEVERITY", "data_type": "DECIMAL"},
            {"name": "EXPOSURE_FREQUENCY", "data_type": "DECIMAL"},
        ],
        "rows": out_rows,
        "summary_metrics": {"period_count": len(months)},
        "provenance_hash": sha256_cjson({"template": "A9", "rows": out_rows}),
    }
