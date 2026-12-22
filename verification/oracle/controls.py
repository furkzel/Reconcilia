"""Pure-stdlib Reference Oracle for K01-K30 control evaluation and separated quality/coverage rollup."""
from __future__ import annotations

import datetime as dt
import math
import re
import uuid
from collections import Counter, defaultdict
from decimal import Decimal
from typing import Any

from .canonical import (
    bh,
    hash_records_r2,
    is_dangerous_formula,
    is_excel_error,
    is_formula_injection,
    parse_date_strict,
    parse_decimal_strict,
    sha256_cjson,
)

BENFORD_EXPECTED = {
    1: Decimal("0.30103"),
    2: Decimal("0.17609"),
    3: Decimal("0.12494"),
    4: Decimal("0.09691"),
    5: Decimal("0.07918"),
    6: Decimal("0.06695"),
    7: Decimal("0.05799"),
    8: Decimal("0.05115"),
    9: Decimal("0.04576"),
}

DEFAULT_POLICY = {
    "K7_TOLERANS": Decimal("0.005"),
    "K7_SUTUN": 8,
    "K9_KOPYA_ENGEL": 1,
    "K10_TARIH_ALT_YIL": 1990,
    "K10_TARIH_UST_AY": 12,
    "K11_Z": Decimal("3"),
    "K11_Z_MIN_AY": 3,
    "K11_BUYUK_HASAR": Decimal("10000000"),
    "K11_BENFORD_MAD": Decimal("0.015"),
    "K11_BENFORD_MIN_N": 1000,
    "KILIT_DAKIKA": 120,
    "YEDEK_PARTI": 20,
    "DOSYA_MB": Decimal("50"),
}

_ISO4217_RE = re.compile(r"^[A-Z]{3}$")
_LONG_DIGITS_RE = re.compile(r"^[0-9]{16,}$")
_LEADING_ZERO_RE = re.compile(r"^0[0-9]+$")


def _oracle_group_key(value: Any) -> str:
    """Independent breakdown key: numeric values compare by exact decimal value, text by Turkish folding."""
    if value is None or value == "":
        return ""
    if value is True or value is False:
        return "TRUE" if value else "FALSE"
    if isinstance(value, (int, float, Decimal)):
        d = Decimal(repr(value)) if isinstance(value, float) else Decimal(value)
        if not d.is_finite():
            return bh(str(value))
        d = d.normalize()
        if d == 0:
            return "0"
        txt = format(d, "f")
        return txt
    if isinstance(value, dt.datetime):
        return value.date().isoformat() if (value.hour, value.minute, value.second, value.microsecond) == (0, 0, 0, 0) else value.isoformat(timespec="milliseconds")
    if isinstance(value, dt.date):
        return value.isoformat()
    return bh(value)


def _finding(code: str, message: str, row_ref: int | None = None, col_ref: str | None = None, sample_value: str | None = None) -> dict[str, Any]:
    return {
        "code": code,
        "message": message,
        "row_ref": row_ref,
        "col_ref": col_ref,
        "sample_value": sample_value,
    }


def _make_result(
    control_id: str,
    status: str,
    findings: list[dict[str, Any]] | None = None,
    metrics: dict[str, Any] | None = None,
    na_justification: str | None = None,
) -> dict[str, Any]:
    f_list = findings or []
    m_dict = metrics or {}
    payload = {
        "control_id": control_id,
        "status": status,
        "na_justification": na_justification,
        "findings": f_list,
        "metrics": m_dict,
    }
    return {
        "control_id": control_id,
        "control_version": "2.0",
        "status": status,
        "na_justification": na_justification,
        "findings": f_list,
        "metrics": m_dict,
        "evidence_hash": sha256_cjson(payload),
    }


def _add_months(d: dt.date, months: int) -> dt.date:
    y = d.year + (d.month - 1 + months) // 12
    m = (d.month - 1 + months) % 12 + 1
    import calendar
    last_day = calendar.monthrange(y, m)[1]
    return dt.date(y, m, min(d.day, last_day))


def evaluate_controls(ctx: dict[str, Any]) -> dict[str, Any]:
    """Evaluate K01-K30 independently on a normalized transaction/inspection context."""
    phase = ctx.get("phase", "preflight")
    source_rows: list[list[Any]] = ctx.get("source_rows", [])
    source_headers: list[str] = ctx.get("source_headers", [])
    target_rows: list[list[Any]] = ctx.get("target_rows", [])
    target_headers: list[str] = ctx.get("target_headers", [])
    plan: dict[str, Any] = ctx.get("mapping_plan", {})
    policy: dict[str, Any] = {**DEFAULT_POLICY, **ctx.get("policy", {})}
    roles: dict[str, Any] = plan.get("control_roles", {})
    period: dict[str, Any] = plan.get("period_semantics", {})
    currency_policy: dict[str, Any] = plan.get("currency_policy", {"default_currency": "TRY", "mixed_currency_policy": "block", "allow_implicit_fx": False})

    mappings: list[dict[str, Any]] = plan.get("column_mappings", [])
    constants: list[dict[str, Any]] = plan.get("constant_assignments", [])
    mandatory_cols: set[int] = set(ctx.get("mandatory_target_cols", []))
    key_cols: list[int] = roles.get("key_cols", [])
    amount_cols: list[int] = roles.get("amount_cols", [])
    breakdown_cols: list[int] = roles.get("breakdown_cols", [])
    currency_col: int | None = roles.get("currency_col")
    loss_col: int | None = roles.get("loss_date_col")
    report_col: int | None = roles.get("report_date_col")
    settle_col: int | None = roles.get("settlement_date_col")
    pstart_col: int | None = roles.get("policy_start_col")
    pend_col: int | None = roles.get("policy_end_col")
    ref_valid_codes: dict[int, set[str]] = ctx.get("reference_codes", {})

    results: list[dict[str, Any]] = []

    # --- K01: Workbook, Header & Target Readiness ---
    k01_f = []
    if ctx.get("ambiguous_workbook_identity"):
        k01_f.append(_finding("K01_AMBIGUOUS_WORKBOOK", "Ambiguous workbook identity or stem collision."))
    if not source_headers or not target_headers or not mappings:
        k01_f.append(_finding("K01_MISSING_MAPPING", "Source/target headers or column mappings missing."))
    if ctx.get("unapproved_suggestions", 0) > 0:
        k01_f.append(_finding("K01_UNAPPROVED_SUGGESTIONS", "Unapproved column mapping suggestions remain."))
    results.append(_make_result("K01", "BLOCK" if k01_f else "PASS", k01_f, {"mapped_count": len(mappings)}))

    # --- K02: Duplicate Transfer Detection ---
    mapped_src_indices = [m["source_col_index"] - 1 for m in mappings]
    projected_src = [[row[i] if i < len(row) else None for i in mapped_src_indices] for row in source_rows]
    src_content_hash = hash_records_r2(projected_src)
    prior_hashes: set[str] = set(ctx.get("prior_active_content_hashes", []))
    if src_content_hash in prior_hashes:
        k02_st = "BLOCK" if policy.get("K02_DUP_TRANSFER_BLOCK", 1) else "WARN"
        results.append(_make_result("K02", k02_st, [_finding("K02_DUPLICATE_CONTENT", "Exact canonical content hash already active on target.")], {"source_content_hash": src_content_hash}))
    else:
        results.append(_make_result("K02", "PASS", [], {"source_content_hash": src_content_hash}))

    # --- K03: Last Row & Tail Separator ---
    tail_rows = int(ctx.get("excluded_tail_rows", 0))
    if len(source_rows) == 0:
        results.append(_make_result("K03", "BLOCK", [_finding("K03_ZERO_ROWS", "Zero transferable rows remain.")], {"transferable_rows": 0, "excluded_tail_rows": tail_rows}))
    elif tail_rows > 0:
        results.append(_make_result("K03", "WARN", [_finding("K03_TAIL_EXCLUDED", f"Excluded {tail_rows} trailing subtotal/blank row(s).")], {"transferable_rows": len(source_rows), "excluded_tail_rows": tail_rows}))
    else:
        results.append(_make_result("K03", "PASS", [], {"transferable_rows": len(source_rows), "excluded_tail_rows": 0}))

    # --- K04: Mandatory Column & Blank Completeness ---
    mapped_tgt_to_src = {m["target_col_index"]: m["source_col_index"] for m in mappings}
    const_tgt = {c["target_col_index"]: c["canonical_value"] for c in constants}
    k04_f = []
    for t_col in sorted(mandatory_cols):
        if t_col not in mapped_tgt_to_src and t_col not in const_tgt:
            k04_f.append(_finding("K04_UNMAPPED_MANDATORY", f"Mandatory target column {t_col} is unmapped.", col_ref=str(t_col)))
        elif t_col in mapped_tgt_to_src:
            s_idx = mapped_tgt_to_src[t_col] - 1
            blanks = 0
            first_blank = None
            for r_i, row in enumerate(source_rows, 1):
                v = row[s_idx] if s_idx < len(row) else None
                if v is None or str(v).replace("\u00a0", " ").strip() == "":
                    blanks += 1
                    if first_blank is None:
                        first_blank = r_i
            if blanks > 0:
                k04_f.append(_finding("K04_BLANK_MANDATORY", f"{blanks} blank cell(s) in mandatory target column {t_col}.", row_ref=first_blank, col_ref=str(t_col)))
        elif str(const_tgt[t_col]).replace("\u00a0", " ").strip() == "":
            k04_f.append(_finding("K04_BLANK_CONSTANT", f"Mandatory constant for column {t_col} is blank.", col_ref=str(t_col)))
    results.append(_make_result("K04", "BLOCK" if k04_f else "PASS", k04_f, {"mandatory_col_count": len(mandatory_cols)}))

    # --- K05: Data Type & Constant Compatibility ---
    # Numeric (DECIMAL/INTEGER) and date (DATE/DATETIME) targets: invalid values block; valid values that are
    # stored as text need an explicit interpretation (reviewable warning) unless the operator chose one.
    k05_f = []
    k05_w = []
    declared_types: dict[int, str] = ctx.get("target_declared_types", {})
    for m in mappings:
        kind = {"DECIMAL": "num", "INTEGER": "num", "DATE": "date", "DATETIME": "date"}.get(declared_types.get(m["target_col_index"], ""))
        choice = str(m.get("expected_data_type") or "").lower()
        if kind is None or choice in ("text", "numeric_id"):
            continue
        s_idx = m["source_col_index"] - 1
        invalid = as_text = 0
        for row in source_rows:
            v = row[s_idx] if s_idx < len(row) else None
            if v is None or (isinstance(v, str) and not v.strip()):
                continue
            if kind == "num" and isinstance(v, (int, float, Decimal)) and not isinstance(v, bool):
                continue
            if kind == "date" and isinstance(v, (dt.date, dt.datetime)):
                continue
            ok = isinstance(v, str) and (parse_decimal_strict(v)[0] if kind == "num" else parse_date_strict(v)[0])
            if not ok:
                invalid += 1
            elif choice != ("decimal" if kind == "num" else "date"):
                as_text += 1
        if invalid:
            k05_f.append(_finding("K05_TYPE_DECIMAL" if kind == "num" else "K05_TYPE_DATE", f"{invalid} invalid value(s)."))
        if as_text:
            k05_w.append(_finding("K05_TEXT_AS_VALUE", f"{as_text} value(s) stored as text."))
    for item in list(ctx.get("representation_issues") or []) + list(ctx.get("correction_problems") or []):
        k05_f.append(_finding("K05_NOT_WRITABLE", "A value cannot be written without changing it.", row_ref=item.get("source_row")))
    results.append(_make_result("K05", "BLOCK" if k05_f else "WARN" if k05_w else "PASS", k05_f + k05_w))

    # --- K06: Text Identifier & Display Overflow Guard ---
    k06_f = []
    for m in mappings:
        s_idx = m["source_col_index"] - 1
        preserve = bool(m.get("preserve_text_code", False))
        for r_i, row in enumerate(source_rows, 1):
            v = row[s_idx] if s_idx < len(row) else None
            if isinstance(v, str) and (_LEADING_ZERO_RE.match(v.strip()) or _LONG_DIGITS_RE.match(v.strip())):
                if not preserve:
                    k06_f.append(_finding("K06_UNPROTECTED_ID", "Leading-zero or 16+ digit identifier lacks preserve_text_code.", row_ref=r_i, col_ref=str(m["source_col_index"]), sample_value=v))
                    break
            if isinstance(v, (int, Decimal)) and not isinstance(v, bool):
                if len(str(abs(int(v)))) >= 16 and not preserve:
                    k06_f.append(_finding("K06_NUMERIC_LONG_ID", "16+ digit integer risks IEEE-754 precision loss.", row_ref=r_i, col_ref=str(m["source_col_index"]), sample_value=str(v)))
                    break
    results.append(_make_result("K06", "WARN" if k06_f else "PASS", k06_f))

    # --- K07: Row Count & Aggregate Amount Reconciliation ---
    tol = Decimal(str(policy["K7_TOLERANS"]))
    source_sums: dict[int, Decimal] = {}
    k07_f = []
    for col in amount_cols:
        idx = col - 1
        total = Decimal("0")
        for r_i, row in enumerate(source_rows, 1):
            v = row[idx] if idx < len(row) else None
            if v is None or (isinstance(v, str) and v.strip() == ""):
                continue
            ok, dec = parse_decimal_strict(v)
            if not ok or dec is None:
                k07_f.append(_finding("K07_INVALID_AMOUNT", f"Unparseable amount in col {col}.", row_ref=r_i, col_ref=str(col), sample_value=str(v)))
            else:
                total += dec
        source_sums[col] = total

    for prob in ctx.get("role_problems") or []:
        k07_f.append(_finding("K07_ROLE_UNMAPPED", f"Role {prob} is not written to the target.", col_ref=prob))
    if not amount_cols:
        # Counts are always reconciled (contract 2.0.1); only the financial portion is optional.
        n_written = ctx.get("written_row_count")
        cnt_f = list(k07_f)
        if phase in ("post_commit", "pre_commit") and n_written is not None and n_written != len(source_rows):
            cnt_f.append(_finding("K07_COUNT_MISMATCH", f"Written rows ({n_written}) != source rows ({len(source_rows)})."))
        results.append(_make_result("K07", "BLOCK" if cnt_f else "PASS", cnt_f, {"financial": "not_configured", "source_row_count": len(source_rows)}))
    elif phase in ("post_commit", "pre_commit") and ctx.get("target_post_sums") is not None:
        target_pre = ctx.get("target_pre_sums", {})
        target_post = ctx.get("target_post_sums", {})
        written_rows = ctx.get("written_row_count")
        if written_rows != len(source_rows):
            k07_f.append(_finding("K07_COUNT_MISMATCH", f"Written rows ({written_rows}) != source rows ({len(source_rows)})."))
        max_diff = Decimal("0")
        for col, s_sum in source_sums.items():
            delta = Decimal(str(target_post.get(col, "0"))) - Decimal(str(target_pre.get(col, "0")))
            diff = abs(delta - s_sum)
            if diff > max_diff:
                max_diff = diff
            if diff > tol:
                k07_f.append(_finding("K07_SUM_MISMATCH", f"Col {col}: target delta {delta} != source sum {s_sum} (diff {diff} > {tol}).", col_ref=str(col)))
        results.append(_make_result("K07", "BLOCK" if k07_f else "PASS", k07_f, {"max_abs_diff": str(max_diff), "source_sums": {str(k): str(v) for k, v in source_sums.items()}}))
    else:
        results.append(_make_result("K07", "BLOCK" if k07_f else "PASS", k07_f, {"source_sums": {str(k): str(v) for k, v in source_sums.items()}}))

    # --- K08: Loss & Report Date Chronology ---
    if loss_col is None or report_col is None:
        results.append(_make_result("K08", "NOT_APPLICABLE", [], {}, "loss_date_col or report_date_col not configured."))
    else:
        k08_f = []
        for r_i, row in enumerate(source_rows, 1):
            lv = row[loss_col - 1] if loss_col - 1 < len(row) else None
            rv = row[report_col - 1] if report_col - 1 < len(row) else None
            ok_l, dl = parse_date_strict(lv)
            ok_r, dr = parse_date_strict(rv)
            if not ok_l or not ok_r or dl is None or dr is None:
                k08_f.append(_finding("K08_INVALID_DATE", "Invalid loss or report date.", row_ref=r_i))
            elif dr < dl:
                k08_f.append(_finding("K08_REPORT_BEFORE_LOSS", f"Report date {dr} < loss date {dl}.", row_ref=r_i))
        results.append(_make_result("K08", "WARN" if k08_f else "PASS", k08_f))

    # --- K09: Composite Key & Exact Row Uniqueness ---
    if not key_cols:
        results.append(_make_result("K09", "NOT_APPLICABLE", [], {}, "No key_cols configured."))
    else:
        k09_f = []
        seen_rows: set[str] = set()
        seen_keys: set[tuple[str, ...]] = set()
        target_keys: set[tuple[str, ...]] = set(tuple(k) for k in ctx.get("existing_target_keys", []))
        for r_i, row in enumerate(source_rows, 1):
            r_hash = hash_records_r2([row])
            if r_hash in seen_rows:
                k09_f.append(_finding("K09_EXACT_DUP_ROW", "Exact duplicate row within batch.", row_ref=r_i))
            seen_rows.add(r_hash)
            kt = tuple("" if (c - 1 >= len(row) or row[c - 1] is None) else str(row[c - 1]).strip() for c in key_cols)
            if any(part == "" for part in kt):
                k09_f.append(_finding("K09_BLANK_KEY", "Blank key field.", row_ref=r_i))
            if kt in seen_keys or kt in target_keys:
                k09_f.append(_finding("K09_KEY_COLLISION", f"Duplicate key {kt}.", row_ref=r_i))
            seen_keys.add(kt)
        sev = "BLOCK" if policy.get("K9_KOPYA_ENGEL", 1) else "WARN"
        results.append(_make_result("K09", sev if k09_f else "PASS", k09_f, {"distinct_keys": len(seen_keys)}))

    # --- K10: Period & Horizon Bounds ---
    date_cols_to_check = [c for c in (loss_col, report_col, settle_col) if c is not None]
    acct_period = period.get("accounting_period")
    if not date_cols_to_check or not acct_period:
        results.append(_make_result("K10", "NOT_APPLICABLE", [], {}, "Date roles or accounting_period not configured."))
    else:
        y_p, m_p = map(int, acct_period.split("-"))
        import calendar
        period_end = dt.date(y_p, m_p, calendar.monthrange(y_p, m_p)[1])
        upper_bound = _add_months(period_end, int(policy["K10_TARIH_UST_AY"]))
        min_year = int(policy["K10_TARIH_ALT_YIL"])
        k10_f = []
        for col in date_cols_to_check:
            for r_i, row in enumerate(source_rows, 1):
                v = row[col - 1] if col - 1 < len(row) else None
                if v is None or (isinstance(v, str) and v.strip() == ""):
                    continue
                ok, d = parse_date_strict(v)
                if ok and d is not None:
                    if d.year < min_year or d > upper_bound:
                        k10_f.append(_finding("K10_OUT_OF_BOUNDS", f"Date {d} outside [{min_year}, {upper_bound}].", row_ref=r_i, col_ref=str(col)))
        results.append(_make_result("K10", "WARN" if k10_f else "PASS", k10_f))

    # --- K11: Actuarial Plausibility ---
    if not amount_cols:
        results.append(_make_result("K11", "NOT_APPLICABLE", [], {}, "No amount_cols configured for plausibility checks."))
    else:
        k11_f = []
        primary_col = amount_cols[0] - 1
        vals: list[Decimal] = []
        first_digits: Counter[int] = Counter()
        large_cutoff = Decimal(str(policy["K11_BUYUK_HASAR"]))
        for r_i, row in enumerate(source_rows, 1):
            v = row[primary_col] if primary_col < len(row) else None
            ok, dec = parse_decimal_strict(v)
            if ok and dec is not None:
                vals.append(dec)
                if large_cutoff > 0 and abs(dec) >= large_cutoff:
                    k11_f.append(_finding("K11_LARGE_CLAIM", f"Amount {dec} >= {large_cutoff}.", row_ref=r_i))
                if dec > 0:
                    s_dec = format(dec.normalize(), "f").lstrip("0.")
                    if s_dec and s_dec[0].isdigit() and s_dec[0] != "0":
                        first_digits[int(s_dec[0])] += 1
        # Z-score vs prior monthly totals
        hist_totals = [Decimal(str(x)) for x in ctx.get("prior_monthly_totals", [])]
        if len(hist_totals) >= int(policy["K11_Z_MIN_AY"]) and vals:
            cur_total = sum(vals, Decimal("0"))
            mean = sum(hist_totals, Decimal("0")) / Decimal(len(hist_totals))
            var = sum(((x - mean) ** 2 for x in hist_totals), Decimal("0")) / Decimal(len(hist_totals) - 1)
            std = Decimal(str(math.sqrt(float(var)))) if var > 0 else Decimal("0")
            if std > 0:
                z = abs(cur_total - mean) / std
                if z > Decimal(str(policy["K11_Z"])):
                    k11_f.append(_finding("K11_Z_ANOMALY", f"Monthly total z-score {z:.2f} > {policy['K11_Z']}."))
        # Benford
        n_pos = sum(first_digits.values())
        if n_pos >= int(policy["K11_BENFORD_MIN_N"]) and Decimal(str(policy["K11_BENFORD_MAD"])) > 0:
            mad = sum(abs(Decimal(first_digits[d]) / Decimal(n_pos) - BENFORD_EXPECTED[d]) for d in range(1, 10)) / Decimal("9")
            if mad > Decimal(str(policy["K11_BENFORD_MAD"])):
                k11_f.append(_finding("K11_BENFORD_MAD", f"Benford 1st-digit MAD {mad:.4f} > {policy['K11_BENFORD_MAD']}."))
        results.append(_make_result("K11", "WARN" if k11_f else "PASS", k11_f, {"benford_n": n_pos}))

    # --- K12: Schema & Breakdown Drift ---
    prior_hdrs = ctx.get("prior_source_headers")
    k12_f = []
    if prior_hdrs is not None and [bh(h) for h in prior_hdrs] != [bh(h) for h in source_headers]:
        k12_f.append(_finding("K12_SCHEMA_DRIFT", "Source column headers differ from prior baseline snapshot."))
    if breakdown_cols and ctx.get("prior_breakdown_codes") is not None:
        b_idx = breakdown_cols[0] - 1
        cur_codes = {bh(row[b_idx]) for row in source_rows if b_idx < len(row) and row[b_idx] is not None}
        new_codes = cur_codes - {bh(x) for x in ctx["prior_breakdown_codes"]}
        if new_codes:
            k12_f.append(_finding("K12_NEW_BREAKDOWN", f"New breakdown codes detected: {sorted(new_codes)[:5]}"))
    results.append(_make_result("K12", "WARN" if k12_f else "PASS", k12_f))

    # --- K13: Stratified Breakdown Reconciliation (Fail-Closed!) ---
    if not breakdown_cols or not amount_cols:
        results.append(_make_result("K13", "NOT_APPLICABLE", [], {}, "breakdown_cols or amount_cols not configured."))
    else:
        b_idx = breakdown_cols[0] - 1
        src_groups: dict[str, dict[int, Decimal]] = defaultdict(lambda: defaultdict(Decimal))
        src_counts: Counter[str] = Counter()
        for row in source_rows:
            g = _oracle_group_key(row[b_idx]) if b_idx < len(row) else ""
            src_counts[g] += 1
            for col in amount_cols:
                ok, dec = parse_decimal_strict(row[col - 1] if col - 1 < len(row) else None)
                if ok and dec is not None:
                    src_groups[g][col] += dec
        if phase in ("post_commit", "pre_commit"):
            tgt_written_groups = ctx.get("target_written_group_sums")
            if tgt_written_groups is None:
                results.append(_make_result("K13", "ERROR", [_finding("K13_NOT_EXECUTED", "Stratified read-back data unavailable.")], {"executed": False}))
            else:
                k13_f = []
                for g, cnt in src_counts.items():
                    tg_info = tgt_written_groups.get(g)
                    if not tg_info or tg_info.get("count") != cnt:
                        k13_f.append(_finding("K13_GROUP_COUNT_MISMATCH", f"Group {g!r} count mismatch."))
                        continue
                    for col in amount_cols:
                        diff = abs(Decimal(str(tg_info.get("sums", {}).get(str(col), "0"))) - src_groups[g][col])
                        if diff > tol:
                            k13_f.append(_finding("K13_GROUP_SUM_MISMATCH", f"Group {g!r} col {col} diff {diff} > {tol}."))
                results.append(_make_result("K13", "BLOCK" if k13_f else "PASS", k13_f, {"group_count": len(src_counts), "executed": True}))
        else:
            results.append(_make_result("K13", "PASS", [], {"group_count": len(src_counts), "executed": False}))

    # --- K14: Source & Plan Provenance / TOCTOU ---
    manifest = ctx.get("approval_manifest")
    if phase == "pre_commit":
        if not manifest:
            results.append(_make_result("K14", "BLOCK", [_finding("K14_NO_MANIFEST", "ApprovalManifest required before commit.")]))
        elif manifest.get("plan_hash") != plan.get("plan_hash") or manifest.get("source_content_hash") != src_content_hash:
            results.append(_make_result("K14", "BLOCK", [_finding("K14_TOCTOU_MISMATCH", "Source content or mapping plan mutated after approval.")]))
        else:
            results.append(_make_result("K14", "PASS", [], {"manifest_hash": manifest.get("manifest_hash")}))
    else:
        results.append(_make_result("K14", "PASS", [], {"source_content_hash": src_content_hash}))

    # --- K15: Record Lockstep Row Alignment ---
    if plan.get("write_mode") == "staggered_column_end" or plan.get("row_alignment_policy") != "strict_lockstep" or ctx.get("staggered_target_rows"):
        results.append(_make_result("K15", "BLOCK", [_finding("K15_ALIGNMENT_VIOLATION", "Write mode violates strict_lockstep row alignment.")]))
    else:
        results.append(_make_result("K15", "PASS", []))

    # --- K16: Transaction Readiness & Preflight Gate ---
    k16_f = []
    if ctx.get("unresolved_uncertain_tx_ids"):
        k16_f.append(_finding("K16_UNCERTAIN_TX", "Unresolved UNCERTAIN_REQUIRES_RECOVERY transaction blocks target."))
    if phase == "pre_commit" and not manifest:
        k16_f.append(_finding("K16_PREFLIGHT_BYPASS", "Cannot commit without completed preflight & ApprovalManifest."))
    results.append(_make_result("K16", "BLOCK" if k16_f else "PASS", k16_f))

    # --- K17: Workbook Object & Feature Preservation ---
    unsupported = ctx.get("unsupported_ooxml_features", [])
    studio_mode = ctx.get("studio_mode", "inspect")
    cap = ctx.get("update_capability")
    if studio_mode == "preserve_update" and cap is not None:
        blocking = [i for i in cap.get("items") or [] if i.get("severity") == "block"]
        results.append(_make_result("K17", "BLOCK" if blocking else "PASS",
                                    [_finding(i["code"], str(i.get("feature"))) for i in blocking]))
    elif studio_mode == "preserve_update" and unsupported:
        results.append(_make_result("K17", "BLOCK", [_finding("K17_UNSUPPORTED_OBJECTS", f"Unsupported OOXML features for Preserve & Update: {unsupported}")]))
    elif ctx.get("edition") == "excel":
        results.append(_make_result("K17", "NOT_APPLICABLE", [], {}, "Native Excel COM preserves workbook objects."))
    else:
        results.append(_make_result("K17", "PASS", [], {"unsupported_features": unsupported}))

    # --- K18: Currency Consistency & ISO-4217 Guard ---
    if currency_col is None:
        results.append(_make_result("K18", "NOT_APPLICABLE", [], {}, "No currency_col configured."))
    else:
        k18_f = []
        ccys = set()
        for r_i, row in enumerate(source_rows, 1):
            c_val = str(row[currency_col - 1] or "").strip().upper() if currency_col - 1 < len(row) else ""
            if not _ISO4217_RE.match(c_val):
                k18_f.append(_finding("K18_INVALID_CURRENCY", f"Invalid ISO-4217 code {c_val!r}.", row_ref=r_i))
            else:
                ccys.add(c_val)
        if len(ccys) > 1 and currency_policy.get("mixed_currency_policy", "block") == "block":
            k18_f.append(_finding("K18_MIXED_CURRENCIES", f"Mixed currencies {sorted(ccys)} blocked by policy."))
        results.append(_make_result("K18", "BLOCK" if k18_f else "PASS", k18_f, {"currencies": sorted(ccys)}))

    # --- K19: Financial Precision & Decimal Parse Integrity ---
    if not amount_cols:
        results.append(_make_result("K19", "NOT_APPLICABLE", [], {}, "No amount_cols configured."))
    else:
        k19_f = []
        for col in amount_cols:
            for r_i, row in enumerate(source_rows, 1):
                v = row[col - 1] if col - 1 < len(row) else None
                if v is None or (isinstance(v, str) and v.strip() == ""):
                    continue
                if isinstance(v, (bool, dt.date, dt.datetime)) or is_excel_error(v):
                    k19_f.append(_finding("K19_FORBIDDEN_AMOUNT_TYPE", f"Boolean/Date/Error cell {v!r} in amount col {col}.", row_ref=r_i, col_ref=str(col)))
                else:
                    ok, dec = parse_decimal_strict(v)
                    if not ok or dec is None:
                        k19_f.append(_finding("K19_PARSE_FAILURE", f"Invalid numeric amount {v!r} in col {col}.", row_ref=r_i, col_ref=str(col)))
        results.append(_make_result("K19", "BLOCK" if k19_f else "PASS", k19_f))

    # --- K20: Referential Integrity ---
    if not ref_valid_codes:
        results.append(_make_result("K20", "NOT_APPLICABLE", [], {}, "No reference code lookup sets configured."))
    else:
        k20_f = []
        for col, allowed in ref_valid_codes.items():
            allowed_f = {bh(x) for x in allowed}
            for r_i, row in enumerate(source_rows, 1):
                v = row[col - 1] if col - 1 < len(row) else None
                if v is not None and bh(v) not in allowed_f:
                    k20_f.append(_finding("K20_ORPHAN_REFERENCE", f"Value {v!r} not in reference table.", row_ref=r_i, col_ref=str(col)))
        results.append(_make_result("K20", "WARN" if k20_f else "PASS", k20_f))

    # --- K21: Formula Injection & External-Link Security ---
    k21_f = []
    formula_cols = {m["source_col_index"] for m in mappings if m.get("transfer_mode") == "formula_restricted"}
    for m in mappings:
        idx = m["source_col_index"] - 1
        is_f = m["source_col_index"] in formula_cols
        for r_i, row in enumerate(source_rows, 1):
            v = row[idx] if idx < len(row) else None
            if is_f and is_dangerous_formula(v):
                k21_f.append(_finding("K21_DANGEROUS_FORMULA", "Blocked DDE/external-link/web formula.", row_ref=r_i, col_ref=str(m["source_col_index"])))
            elif not is_f and is_formula_injection(v) and ctx.get("unescaped_formula_write", False):
                k21_f.append(_finding("K21_FORMULA_INJECTION", "Unescaped formula trigger in text cell.", row_ref=r_i, col_ref=str(m["source_col_index"])))
    for c in constants:
        if is_dangerous_formula(c.get("canonical_value")):
            k21_f.append(_finding("K21_DANGEROUS_CONSTANT", "Dangerous formula in constant assignment.", col_ref=str(c.get("target_col_index"))))
    results.append(_make_result("K21", "BLOCK" if k21_f else "PASS", k21_f))

    # --- K22: Snapshot vs. Incremental Semantics Gate ---
    ds_kind = period.get("dataset_kind", "paid_incremental")
    load_sem = period.get("load_semantics", "incremental")
    if ds_kind in ("case_reserve_snapshot", "paid_cumulative", "exposure_snapshot") and load_sem == "incremental" and ctx.get("prior_same_period_snapshot_active"):
        results.append(_make_result("K22", "BLOCK", [_finding("K22_SNAPSHOT_APPEND_CONFLICT", f"Cannot append {ds_kind} snapshot onto existing active snapshot for same period.")]))
    else:
        results.append(_make_result("K22", "PASS", []))

    # --- K23: Extended Actuarial Chronology ---
    if settle_col is None and pstart_col is None and pend_col is None:
        results.append(_make_result("K23", "NOT_APPLICABLE", [], {}, "Extended chronology columns not configured."))
    else:
        k23_f = []
        val_date_ok, val_date = parse_date_strict(period.get("valuation_date"))
        for r_i, row in enumerate(source_rows, 1):
            if settle_col and report_col:
                ok_s, ds = parse_date_strict(row[settle_col - 1] if settle_col - 1 < len(row) else None)
                ok_r, dr = parse_date_strict(row[report_col - 1] if report_col - 1 < len(row) else None)
                if ok_s and ok_r and ds and dr and ds < dr:
                    k23_f.append(_finding("K23_SETTLE_BEFORE_REPORT", f"Settlement {ds} < report {dr}.", row_ref=r_i))
            if pstart_col and pend_col:
                ok_a, da = parse_date_strict(row[pstart_col - 1] if pstart_col - 1 < len(row) else None)
                ok_b, db = parse_date_strict(row[pend_col - 1] if pend_col - 1 < len(row) else None)
                if ok_a and ok_b and da and db and db < da:
                    k23_f.append(_finding("K23_POLICY_END_BEFORE_START", f"Policy end {db} < start {da}.", row_ref=r_i))
            if val_date_ok and val_date and settle_col:
                ok_s, ds = parse_date_strict(row[settle_col - 1] if settle_col - 1 < len(row) else None)
                if ok_s and ds and ds > val_date:
                    k23_f.append(_finding("K23_POST_VALUATION", f"Settlement {ds} > valuation_date {val_date}.", row_ref=r_i))
        results.append(_make_result("K23", "WARN" if k23_f else "PASS", k23_f))

    # --- K24: Record-Level Content Reconciliation ---
    if phase in ("post_commit", "rollback") and ctx.get("k24_verification") is not None:
        v = ctx["k24_verification"]
        if not v.get("executed"):
            results.append(_make_result("K24", "ERROR", [_finding("K24_NO_READBACK", "Persisted cells were not read back.")]))
        else:
            clean = (v.get("mismatch_count") == 0 and v.get("extra_rows") == 0 and v.get("untouched_ok") is True
                     and v.get("rows_found") == v.get("rows_expected") and v.get("cells_matched") == v.get("cells_expected"))
            results.append(_make_result("K24", "PASS" if clean else "BLOCK",
                                        [] if clean else [_finding("K24_RECORD_MISMATCH", "Persisted output differs from the expected output.")]))
    elif phase in ("post_commit", "rollback"):
        readback_rows = ctx.get("target_written_rows")
        if readback_rows is None:
            results.append(_make_result("K24", "ERROR", [_finding("K24_NO_READBACK", "Target written rows missing for read-back verification.")]))
        else:
            expected_hash = hash_records_r2(projected_src)
            actual_hash = hash_records_r2(readback_rows)
            if expected_hash != actual_hash:
                results.append(_make_result("K24", "BLOCK", [_finding("K24_RECORD_MISMATCH", "Read-back records SHA-256 != expected source records (possible row swap or corruption).")], {"expected_sha256": expected_hash, "actual_sha256": actual_hash}))
            else:
                results.append(_make_result("K24", "PASS", [], {"expected_sha256": expected_hash, "actual_sha256": actual_hash}))
    else:
        results.append(_make_result("K24", "NOT_APPLICABLE", [], {}, "K24 executes in post_commit/rollback phases."))

    # --- K25: Observation Horizon & Triangle Coverage ---
    horizon_ok, horizon_dt = parse_date_strict(period.get("observation_horizon_end"))
    obs_col = settle_col or report_col
    if not horizon_ok or horizon_dt is None or obs_col is None:
        results.append(_make_result("K25", "NOT_APPLICABLE", [], {}, "observation_horizon_end or observation date column not configured."))
    else:
        k25_f = []
        for r_i, row in enumerate(source_rows, 1):
            ok_o, d_o = parse_date_strict(row[obs_col - 1] if obs_col - 1 < len(row) else None)
            if ok_o and d_o and d_o > horizon_dt:
                k25_f.append(_finding("K25_BEYOND_HORIZON", f"Observation {d_o} > observation_horizon_end {horizon_dt}.", row_ref=r_i))
        results.append(_make_result("K25", "WARN" if k25_f else "PASS", k25_f))

    # --- K26: Concurrency & Exclusive Lock Integrity ---
    storage = ctx.get("storage_class", "local_ntfs")
    k26_f = []
    if storage not in ("local_ntfs", "smb_unc") or ctx.get("target_read_only"):
        k26_f.append(_finding("K26_UNSUPPORTED_STORAGE", f"Write lock impossible on storage_class={storage!r} / read_only={ctx.get('target_read_only')}."))
    if phase in ("pre_commit", "rollback") and not ctx.get("lock_acquired"):
        k26_f.append(_finding("K26_LOCK_NOT_ACQUIRED", "Exclusive transaction lock not held."))
    results.append(_make_result("K26", "BLOCK" if k26_f else "PASS", k26_f, {"storage_class": storage}))

    # --- K27: Capacity, Row Limit & Storage Availability ---
    projected_total_rows = int(ctx.get("target_existing_rows", 0)) + len(source_rows)
    k27_f = []
    if projected_total_rows > 1_048_576:
        k27_f.append(_finding("K27_EXCEL_ROW_LIMIT", f"Projected rows ({projected_total_rows}) > 1,048,576 Excel limit."))
    if ctx.get("insufficient_disk_space"):
        k27_f.append(_finding("K27_DISK_SPACE", "Insufficient disk space for backup and staging."))
    results.append(_make_result("K27", "BLOCK" if k27_f else "PASS", k27_f, {"projected_target_rows": projected_total_rows}))

    # --- K28: Policy & Approval Manifest Integrity ---
    k28_f = []
    if tol < Decimal("0") or tol > Decimal("0.01"):
        k28_f.append(_finding("K28_TOLERANCE_BOUNDS", f"K7_TOLERANS {tol} outside [0, 0.01]."))
    if int(policy.get("KILIT_DAKIKA", 120)) < 1:
        k28_f.append(_finding("K28_LOCK_TTL_BOUNDS", "KILIT_DAKIKA must be >= 1."))
    if manifest and manifest.get("policy_snapshot_hash") != sha256_cjson({k: str(v) for k, v in policy.items()}):
        k28_f.append(_finding("K28_POLICY_DRIFT", "Policy thresholds modified after approval manifest."))
    results.append(_make_result("K28", "BLOCK" if k28_f else "PASS", k28_f))

    # --- K29: Audit Trail & Backup Consistency ---
    k29_f = []
    if ctx.get("audit_chain_corrupted"):
        k29_f.append(_finding("K29_AUDIT_CHAIN_BROKEN", "AuditEvent hash chain verification failed."))
    if ctx.get("target_fingerprint_mismatch_before_undo"):
        k29_f.append(_finding("K29_TARGET_MODIFIED", "Target modified after commit; standard undo blocked."))
    if phase in ("pre_commit", "post_commit") and ctx.get("audit_write_failed"):
        k29_f.append(_finding("K29_AUDIT_WRITE_FAILED", "Audit ledger persistence failed."))
    results.append(_make_result("K29", "BLOCK" if k29_f else "PASS", k29_f))

    # --- K30: Post-Commit Persistence & Read-Back Verification ---
    if phase == "post_commit":
        k30_f = []
        if ctx.get("target_dirty") or not ctx.get("target_persisted_verified") or not ctx.get("audit_persisted_verified"):
            k30_f.append(_finding("K30_PERSISTENCE_UNVERIFIED", "Target or audit persistence could not be read back cleanly."))
        results.append(_make_result("K30", "BLOCK" if k30_f else "PASS", k30_f))
    else:
        results.append(_make_result("K30", "NOT_APPLICABLE", [], {}, "K30 executes in post_commit phase only."))

    # --- Independent Rollup (Quality vs Coverage vs Critical vs Eligibility) ---
    counts = {"PASS": 0, "WARN": 0, "BLOCK": 0, "NOT_RUN": 0, "NOT_APPLICABLE": 0, "ERROR": 0}
    for r in results:
        counts[r["status"]] += 1

    measured_scores: list[Decimal] = []
    for r in results:
        st = r["status"]
        if st == "PASS":
            measured_scores.append(Decimal("1"))
        elif st == "WARN":
            measured_scores.append(Decimal("0.5"))
        elif st == "BLOCK":
            measured_scores.append(Decimal("0"))

    quality_score_measured = (
        float((sum(measured_scores, Decimal("0")) / Decimal(len(measured_scores)) * Decimal("100")).quantize(Decimal("0.1")))
        if measured_scores
        else None
    )
    applicable_total = 30 - counts["NOT_APPLICABLE"]
    measured_cnt = counts["PASS"] + counts["WARN"] + counts["BLOCK"]
    weighted_coverage_pct = (
        float((Decimal(measured_cnt) / Decimal(applicable_total) * Decimal("100")).quantize(Decimal("0.1")))
        if applicable_total > 0
        else 0.0
    )

    if counts["ERROR"] > 0:
        critical_status = "HAS_ERROR"
    elif counts["BLOCK"] > 0:
        critical_status = "HAS_BLOCK"
    elif counts["NOT_RUN"] > 0:
        critical_status = "INCOMPLETE"
    else:
        critical_status = "ALL_PASS"

    overridden_ids = {o["control_id"] for o in (manifest.get("overridden_warnings", []) if manifest else []) if o.get("justification")}
    unapproved_warns = [r["control_id"] for r in results if r["status"] == "WARN" and r["control_id"] not in overridden_ids]

    if critical_status != "ALL_PASS":
        eligibility = "BLOCKED"
    elif unapproved_warns:
        eligibility = "ELIGIBLE" if phase == "inspect" else "BLOCKED"
    elif counts["WARN"] > 0:
        eligibility = "ELIGIBLE_WITH_APPROVED_WARNS"
    else:
        eligibility = "ELIGIBLE"

    return {
        "contract_version": "2.0.0",
        "evaluation_id": str(uuid.uuid4()),
        "phase": phase,
        "evaluated_at_utc": dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
        "results": results,
        "summary": {
            "quality_score_measured": quality_score_measured,
            "weighted_coverage_pct": weighted_coverage_pct,
            "critical_controls_status": critical_status,
            "release_eligibility": eligibility,
            "counts_by_status": counts,
        },
    }
