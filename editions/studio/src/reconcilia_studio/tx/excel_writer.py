"""Excel output writers: Mode 1 (Generate via XlsxWriter) & Mode 2 (Preserve & Update via K17-gated openpyxl)."""
from __future__ import annotations

import datetime as dt
import os
import re
import shutil
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass
from decimal import Decimal
from pathlib import Path
from typing import Any
from xml.sax.saxutils import escape as _xml_escape

import importlib


class _LazyModule:
    """Defer heavy writer libraries until the first write (keeps application startup fast)."""

    def __init__(self, name: str, *submodules: str) -> None:
        self._name = name
        self._submodules = submodules
        self._module: Any = None

    def __getattr__(self, attr: str) -> Any:
        if self._module is None:
            module = importlib.import_module(self._name)
            for sub in self._submodules:
                importlib.import_module(f"{self._name}.{sub}")
            self._module = module
        return getattr(self._module, attr)


openpyxl = _LazyModule("openpyxl", "utils")
xlsxwriter = _LazyModule("xlsxwriter")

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
    precomputed_content_hash: str | None = None,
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
    content_hash = precomputed_content_hash or hash_records_r2(rows)
    return ExportResult(
        target_path=out,
        sheet_name=sheet_name[:31] or "Data",
        start_row=2,
        written_rows=len(rows),
        column_sums=sums,
        written_content_hash=content_hash,
        mode="generate",
    )


_ROW_TAG_RE = re.compile(rb'<row\b([^>]*)>')
_ROW_R_ATTR_RE = re.compile(rb'\br="(\d+)"')
_DIM_RE = re.compile(rb'<dimension\s+ref="([^"]+)"\s*/?>')
_CELL_TAG_RE = re.compile(rb'<c\b([^>]*)>')
_CELL_R2_ATTR_RE = re.compile(rb'\br="([A-Z]+)2"')
_CELL_S_ATTR_RE = re.compile(rb'\bs="(\d+)"')
_SELF_CLOSE_SHEETDATA_RE = re.compile(rb'<sheetData\s*/>')
_CALC_CHAIN_OVERRIDE_RE = re.compile(rb'<Override\b[^>]*PartName="/xl/calcChain\.xml"[^>]*/>', re.IGNORECASE)
_CALC_CHAIN_REL_RE = re.compile(rb'<Relationship\b[^>]*Target="(?:/xl/)?calcChain\.xml"[^>]*/>', re.IGNORECASE)


def _excel_serial(val: dt.date | dt.datetime) -> float | int:
    epoch = dt.datetime(1899, 12, 30, 0, 0, 0)
    if isinstance(val, dt.datetime):
        delta = val.replace(tzinfo=None) - epoch
        return delta.days + delta.seconds / 86400.0
    return (val - epoch.date()).days


def _resolve_sheet_xml_path(zf: zipfile.ZipFile, sheet_name: str) -> str:
    """Resolve the internal worksheet XML archive path for *sheet_name* inside an OOXML package."""
    names = set(zf.namelist())
    if "xl/workbook.xml" not in names or "xl/_rels/workbook.xml.rels" not in names:
        raise PreserveUpdateError("Malformed OOXML workbook: missing workbook.xml or relationships.")
    wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
    rel_id: str | None = None
    for elem in wb_root.iter():
        if elem.tag.endswith("}sheet") or elem.tag == "sheet":
            if elem.attrib.get("name") == sheet_name:
                rel_id = elem.attrib.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id") or elem.attrib.get("r:id")
                break
    if not rel_id:
        raise PreserveUpdateError(f"Target sheet {sheet_name!r} not found in workbook.xml")

    rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    target_rel: str | None = None
    for elem in rels_root.iter():
        if (elem.tag.endswith("}Relationship") or elem.tag == "Relationship") and elem.attrib.get("Id") == rel_id:
            target_rel = elem.attrib.get("Target")
            break
    if not target_rel:
        raise PreserveUpdateError(f"Relationship {rel_id!r} for sheet {sheet_name!r} missing.")
    clean = target_rel.lstrip("/")
    if not clean.startswith("xl/"):
        clean = f"xl/{clean}"
    if clean not in names:
        raise PreserveUpdateError(f"Resolved worksheet XML {clean!r} missing from OOXML container.")
    return clean


def _build_append_rows_xml(
    start_row: int,
    target_col_indices: list[int],
    rows: list[list[Any]],
    *,
    preserve_text_cols: set[int],
    formula_cols: set[int],
    col_styles: dict[str, str],
) -> bytes:
    """Serialize appended rows as UTF-8 OOXML <row> elements with explicit inlineStr text."""
    col_letters = {c: openpyxl.utils.get_column_letter(c) for c in target_col_indices}
    parts: list[str] = []
    for r_offset, row in enumerate(rows):
        r_num = start_row + r_offset
        cells: list[str] = []
        for pos, t_col in enumerate(target_col_indices):
            val = row[pos] if pos < len(row) else None
            prepped = _prepare_cell_for_excel(
                val,
                preserve_text=(t_col in preserve_text_cols),
                is_formula=(t_col in formula_cols),
            )
            if prepped is None:
                continue
            col_let = col_letters[t_col]
            ref = f"{col_let}{r_num}"
            if t_col in formula_cols and isinstance(prepped, str) and prepped.startswith("="):
                cells.append(f'<c r="{ref}"><f>{_xml_escape(prepped[1:])}</f></c>')
            elif t_col in preserve_text_cols or isinstance(prepped, str):
                cells.append(f'<c r="{ref}" t="inlineStr"><is><t xml:space="preserve">{_xml_escape(str(prepped))}</t></is></c>')
            elif isinstance(prepped, bool):
                cells.append(f'<c r="{ref}" t="b"><v>{1 if prepped else 0}</v></c>')
            elif isinstance(prepped, (dt.date, dt.datetime)):
                s_id = col_styles.get(col_let)
                if s_id:
                    cells.append(f'<c r="{ref}" s="{s_id}"><v>{_excel_serial(prepped)}</v></c>')
                else:
                    iso_v = prepped.date().isoformat() if isinstance(prepped, dt.datetime) else prepped.isoformat()
                    cells.append(f'<c r="{ref}" t="d"><v>{iso_v}</v></c>')
            elif isinstance(prepped, (int, float)):
                cells.append(f'<c r="{ref}" t="n"><v>{prepped}</v></c>')
            else:
                cells.append(f'<c r="{ref}" t="inlineStr"><is><t xml:space="preserve">{_xml_escape(str(prepped))}</t></is></c>')
        parts.append(f'<row r="{r_num}">{"".join(cells)}</row>')
    return "".join(parts).encode("utf-8")


def _streaming_ooxml_append(
    target: Path,
    sheet_name: str,
    target_col_indices: list[int],
    rows: list[list[Any]],
    *,
    preserve_text_cols: set[int],
    amount_target_cols: list[int],
    formula_cols: set[int],
) -> ExportResult:
    """Stream-patch large K17-safe OOXML workbooks without full DOM materialization."""
    chunk_size = 4 * 1024 * 1024
    with zipfile.ZipFile(target, "r") as zf_in:
        sheet_xml_path = _resolve_sheet_xml_path(zf_in, sheet_name)
        has_calc_chain = any(info.filename.lower() == "xl/calcchain.xml" for info in zf_in.infolist())

        max_row = 0
        seq_row = 0
        col_styles: dict[str, str] = {}
        old_dim: str | None = None
        tail = b""
        with zf_in.open(sheet_xml_path, "r") as sf:
            first_scan = True
            while True:
                chunk = sf.read(chunk_size)
                if not chunk:
                    break
                buf = tail + chunk
                start_scan = 0 if first_scan else len(tail)
                if first_scan:
                    dm = _DIM_RE.search(buf)
                    if dm:
                        old_dim = dm.group(1).decode("ascii", errors="ignore")
                    for cm in _CELL_TAG_RE.finditer(buf[:65536]):
                        attrs = cm.group(1)
                        rm_c = _CELL_R2_ATTR_RE.search(attrs)
                        if rm_c:
                            sm_c = _CELL_S_ATTR_RE.search(attrs)
                            if sm_c:
                                col_styles[rm_c.group(1).decode("ascii")] = sm_c.group(1).decode("ascii")
                    first_scan = False
                for rm in _ROW_TAG_RE.finditer(buf):
                    if rm.start() < start_scan and not (rm.start() < start_scan < rm.end()):
                        continue
                    r_attr = _ROW_R_ATTR_RE.search(rm.group(1))
                    if r_attr:
                        r_val = int(r_attr.group(1))
                        seq_row = r_val
                    else:
                        seq_row += 1
                        r_val = seq_row
                    if r_val > max_row:
                        max_row = r_val
                tail = buf[-128:] if len(buf) > 128 else buf

        start_row = max(max_row, 1) + 1
        end_row = start_row + len(rows) - 1
        if end_row > 1_048_576:
            raise PreserveUpdateError("K27 blocked write: exceeds 1,048,576 Excel row limit.")

        append_bytes = _build_append_rows_xml(
            start_row,
            target_col_indices,
            rows,
            preserve_text_cols=preserve_text_cols,
            formula_cols=formula_cols,
            col_styles=col_styles,
        )

        new_dim_bytes: bytes | None = None
        if old_dim:
            if ":" in old_dim:
                left_ref, right_ref = old_dim.split(":", 1)
                right_col_match = re.match(r"([A-Z]+)", right_ref)
                right_col = right_col_match.group(1) if right_col_match else "A"
            else:
                left_ref = old_dim
                right_col = "A"
            max_tgt_col = openpyxl.utils.get_column_letter(max(target_col_indices or [1]))
            use_col = max_tgt_col if openpyxl.utils.column_index_from_string(max_tgt_col) >= openpyxl.utils.column_index_from_string(right_col) else right_col
            new_dim_bytes = f'<dimension ref="{left_ref}:{use_col}{end_row}"/>'.encode("ascii")

        tmp = target.with_name(f".{target.stem}.{os.getpid()}.tmp{target.suffix}")
        try:
            with zipfile.ZipFile(tmp, "w", compression=zipfile.ZIP_DEFLATED, allowZip64=True) as zf_out:
                for info in zf_in.infolist():
                    low_name = info.filename.lower()
                    if has_calc_chain and low_name == "xl/calcchain.xml":
                        # Strip stale calcChain so Excel rebuilds formulas cleanly upon open
                        continue
                    out_info = zipfile.ZipInfo(info.filename, date_time=info.date_time)
                    out_info.compress_type = info.compress_type or zipfile.ZIP_DEFLATED
                    if has_calc_chain and info.filename == "[Content_Types].xml":
                        raw_ct = zf_in.read(info)
                        patched_ct = _CALC_CHAIN_OVERRIDE_RE.sub(b"", raw_ct)
                        zf_out.writestr(out_info, patched_ct)
                    elif has_calc_chain and low_name == "xl/_rels/workbook.xml.rels":
                        raw_rels = zf_in.read(info)
                        patched_rels = _CALC_CHAIN_REL_RE.sub(b"", raw_rels)
                        zf_out.writestr(out_info, patched_rels)
                    elif info.filename != sheet_xml_path:
                        out_info.compress_type = info.compress_type
                        with zf_in.open(info, "r") as src_f, zf_out.open(out_info, "w") as dst_f:
                            shutil.copyfileobj(src_f, dst_f, length=1024 * 1024)
                    else:
                        with zf_in.open(info, "r") as src_f, zf_out.open(out_info, "w") as dst_f:
                            pending = b""
                            dim_done = new_dim_bytes is None
                            inserted = False
                            while True:
                                blk = src_f.read(chunk_size)
                                if not blk:
                                    break
                                pending += blk
                                if not dim_done:
                                    dm = _DIM_RE.search(pending)
                                    if dm:
                                        pending = pending[:dm.start()] + new_dim_bytes + pending[dm.end():]
                                        dim_done = True
                                if not inserted:
                                    idx = pending.find(b"</sheetData>")
                                    if idx != -1:
                                        dst_f.write(pending[:idx])
                                        dst_f.write(append_bytes)
                                        dst_f.write(pending[idx:])
                                        pending = b""
                                        inserted = True
                                        continue
                                    sc_match = _SELF_CLOSE_SHEETDATA_RE.search(pending)
                                    if sc_match:
                                        dst_f.write(pending[:sc_match.start()])
                                        dst_f.write(b"<sheetData>")
                                        dst_f.write(append_bytes)
                                        dst_f.write(b"</sheetData>")
                                        dst_f.write(pending[sc_match.end():])
                                        pending = b""
                                        inserted = True
                                        continue
                                if len(pending) > 64:
                                    dst_f.write(pending[:-64])
                                    pending = pending[-64:]
                            if not inserted:
                                idx = pending.find(b"</sheetData>")
                                if idx != -1:
                                    dst_f.write(pending[:idx])
                                    dst_f.write(append_bytes)
                                    dst_f.write(pending[idx:])
                                    inserted = True
                                else:
                                    sc_match = _SELF_CLOSE_SHEETDATA_RE.search(pending)
                                    if sc_match:
                                        dst_f.write(pending[:sc_match.start()])
                                        dst_f.write(b"<sheetData>")
                                        dst_f.write(append_bytes)
                                        dst_f.write(b"</sheetData>")
                                        dst_f.write(pending[sc_match.end():])
                                        inserted = True
                                    else:
                                        raise PreserveUpdateError(f"Malformed worksheet XML in {sheet_xml_path}: missing </sheetData>.")
                            elif pending:
                                dst_f.write(pending)
        except Exception:
            tmp.unlink(missing_ok=True)
            raise

    try:
        with open(tmp, "r+b") as fh:
            os.fsync(fh.fileno())
        os.replace(tmp, target)
    except Exception:
        tmp.unlink(missing_ok=True)
        raise

    sums = _compute_written_sums(rows, amount_target_cols, target_col_indices)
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


def preserve_and_update_excel(
    target_path: str | Path,
    sheet_name: str,
    target_col_indices: list[int],
    rows: list[list[Any]],
    *,
    preserve_text_cols: set[int] | None = None,
    amount_target_cols: list[int] | None = None,
    formula_cols: set[int] | None = None,
    streaming_threshold_bytes: int = 5 * 1024 * 1024,
) -> ExportResult:
    """Mode 2 (Preserve & Update): K17-gated openpyxl or streaming OOXML append + atomic replace."""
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

    if target.stat().st_size >= streaming_threshold_bytes:
        return _streaming_ooxml_append(
            target,
            sheet_name,
            target_col_indices,
            rows,
            preserve_text_cols=p_cols,
            amount_target_cols=amt_cols,
            formula_cols=f_cols,
        )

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
