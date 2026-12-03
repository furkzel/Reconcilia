"""Excel output writers: Mode 1 (Generate via XlsxWriter) & Mode 2 (Preserve & Update via K17-gated openpyxl)."""
from __future__ import annotations

import datetime as dt
import os
from dataclasses import dataclass
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl
import xlsxwriter

from ..core.canonical import escape_excel_text, hash_records_r2, is_formula_injection, parse_decimal_strict
from ..core.readers import inspect_ooxml_safety


class PreserveUpdateError(RuntimeError):
    """Raised when K17 safety/preservation blocks Preserve & Update mode."""


@dataclass
class ExportResult:
    target_path: Path
    sheet_name: str
    start_row: int
    written_rows: int
    column_sums: dict[int, Decimal]
    written_content_hash: str
    mode: str


def _prepare_cell_for_excel(val: Any, preserve_text: bool = False, is_formula: bool = False) -> Any:
    if val is None:
        return None
    if isinstance(val, (int, float, bool, dt.date, dt.datetime)):
        return val
    if isinstance(val, Decimal):
        sig_digits = len(val.as_tuple().digits)
        if sig_digits <= 15 and abs(val) < Decimal("1e15"):
            return float(val)
        # Preserve >15 significant digits verbatim as text instead of silent IEEE-754 rounding
        return format(val, "f")
    s = str(val)
    if not is_formula and is_formula_injection(s):
        return escape_excel_text(s)
    if preserve_text:
        return s
    return s


def _compute_written_sums(rows: list[list[Any]], amount_target_cols: list[int], target_col_indices: list[int]) -> dict[int, Decimal]:
    col_pos = {t_col: idx for idx, t_col in enumerate(target_col_indices)}
    sums: dict[int, Decimal] = {c: Decimal("0") for c in amount_target_cols}
    for row in rows:
        for t_col in amount_target_cols:
            pos = col_pos.get(t_col)
            if pos is None or pos >= len(row):
                continue
            ok, dec = parse_decimal_strict(row[pos])
            if ok and dec is not None:
                sums[t_col] += dec
    return sums


def generate_excel_workbook(
    output_path: str | Path,
    sheet_name: str,
    headers: list[str],
    rows: list[list[Any]],
    *,
    preserve_text_cols: set[int] | None = None,
    amount_target_cols: list[int] | None = None,
    formula_cols: set[int] | None = None,
    audit_rows: list[list[Any]] | None = None,
) -> ExportResult:
    """Mode 1 (Generate): write a fresh deterministic workbook via XlsxWriter + atomic os.replace."""
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    tmp = out.with_name(f".{out.stem}.{os.getpid()}.tmp{out.suffix}")

    p_cols = preserve_text_cols or set()
    f_cols = formula_cols or set()
    amt_cols = amount_target_cols or []

    wb = xlsxwriter.Workbook(str(tmp), {"constant_memory": True, "strings_to_urls": False})
    try:
        ws = wb.add_worksheet(sheet_name[:31] or "Data")
        hdr_fmt = wb.add_format({"bold": True, "bg_color": "#1E293B", "font_color": "#FFFFFF"})
        text_fmt = wb.add_format({"num_format": "@"})
        num_fmt = wb.add_format({"num_format": "#,##0.00"})
        date_fmt = wb.add_format({"num_format": "yyyy-mm-dd"})

        for c_idx, h in enumerate(headers):
            ws.write_string(0, c_idx, escape_excel_text(h), hdr_fmt)

        for r_idx, row in enumerate(rows, 1):
            for c_idx in range(len(headers)):
                col_1 = c_idx + 1
                val = row[c_idx] if c_idx < len(row) else None
                prepped = _prepare_cell_for_excel(
                    val,
                    preserve_text=(col_1 in p_cols),
                    is_formula=(col_1 in f_cols),
                )
                if col_1 in p_cols and prepped is not None:
                    ws.write_string(r_idx, c_idx, str(prepped), text_fmt)
                elif isinstance(prepped, bool):
                    ws.write_boolean(r_idx, c_idx, prepped)
                elif isinstance(prepped, (int, float)):
                    ws.write_number(r_idx, c_idx, prepped, num_fmt if col_1 in amt_cols else None)
                elif isinstance(prepped, (dt.date, dt.datetime)):
                    ws.write_datetime(r_idx, c_idx, prepped, date_fmt)
                elif prepped is None:
                    ws.write_blank(r_idx, c_idx, None)
                else:
                    ws.write_string(r_idx, c_idx, str(prepped))

        if audit_rows:
            aws = wb.add_worksheet("Reconcilia_Audit")
            for r_i, arow in enumerate(audit_rows):
                for c_i, aval in enumerate(arow):
                    aws.write_string(r_i, c_i, escape_excel_text("" if aval is None else str(aval)))
    finally:
        wb.close()

    with open(tmp, "r+b") as fh:
        os.fsync(fh.fileno())
    os.replace(tmp, out)

    t_cols = list(range(1, len(headers) + 1))
    sums = _compute_written_sums(rows, amt_cols, t_cols)
    content_hash = hash_records_r2(rows)
    return ExportResult(
        target_path=out,
        sheet_name=sheet_name[:31] or "Data",
        start_row=2,
        written_rows=len(rows),
        column_sums=sums,
        written_content_hash=content_hash,
        mode="generate",
    )


def preserve_and_update_excel(
    target_path: str | Path,
    sheet_name: str,
    target_col_indices: list[int],
    rows: list[list[Any]],
    *,
    preserve_text_cols: set[int] | None = None,
    amount_target_cols: list[int] | None = None,
    formula_cols: set[int] | None = None,
) -> ExportResult:
    """Mode 2 (Preserve & Update): strictly K17-gated openpyxl append + atomic temp/fsync/replace."""
    target = Path(target_path)
    if not target.is_file():
        raise PreserveUpdateError(f"Target workbook does not exist: {target}")

    safety = inspect_ooxml_safety(target)
    if not safety.safe_for_preserve_update:
        raise PreserveUpdateError(
            f"K17 blocked Preserve & Update mode due to unsupported/unsafe workbook features: {safety.unsupported_features}"
        )

    p_cols = preserve_text_cols or set()
    f_cols = formula_cols or set()
    amt_cols = amount_target_cols or []

    wb = openpyxl.load_workbook(target)
    try:
        if sheet_name not in wb.sheetnames:
            raise PreserveUpdateError(f"Target sheet {sheet_name!r} not found in {target.name}")
        ws = wb[sheet_name]
        start_row = (ws.max_row or 1) + 1
        if start_row + len(rows) - 1 > 1_048_576:
            raise PreserveUpdateError("K27 blocked write: exceeds 1,048,576 Excel row limit.")

        for r_offset, row in enumerate(rows):
            r_num = start_row + r_offset
            for pos, t_col in enumerate(target_col_indices):
                val = row[pos] if pos < len(row) else None
                prepped = _prepare_cell_for_excel(
                    val,
                    preserve_text=(t_col in p_cols),
                    is_formula=(t_col in f_cols),
                )
                cell = ws.cell(row=r_num, column=t_col)
                if t_col in p_cols and prepped is not None:
                    cell.value = str(prepped)
                    cell.number_format = "@"
                else:
                    cell.value = prepped

        tmp = target.with_name(f".{target.stem}.{os.getpid()}.tmp{target.suffix}")
        wb.save(tmp)
    finally:
        wb.close()

    try:
        with open(tmp, "r+b") as fh:
            os.fsync(fh.fileno())
        os.replace(tmp, target)
    except Exception:
        tmp.unlink(missing_ok=True)
        raise

    sums = _compute_written_sums(rows, amt_cols, target_col_indices)
    content_hash = hash_records_r2(rows)
    return ExportResult(
        target_path=target,
        sheet_name=sheet_name,
        start_row=start_row,
        written_rows=len(rows),
        column_sums=sums,
        written_content_hash=content_hash,
        mode="preserve_update",
    )
