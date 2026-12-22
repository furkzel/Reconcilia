"""Excel output writers.

Mode 1 (Generate): a new workbook via XlsxWriter. Mode 2 (Preserve & Update / append): a streaming OOXML
patch of the existing workbook that copies every untouched package member byte-for-byte and only inserts
rows into the target worksheet (plus, when needed, a few appended cell styles and an expanded table/filter
reference). Both writers persist exactly the representation planned by ``output_model.plan_cell``.
"""
from __future__ import annotations

import datetime as dt
import importlib
import os
import uuid
from collections.abc import Callable
import re
import shutil
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from decimal import Decimal
from pathlib import Path
from typing import Any
from xml.sax.saxutils import escape as _xml_escape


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


xlsxwriter = _LazyModule("xlsxwriter")

from ..core.canonical import is_formula_injection, parse_decimal_strict
from ..core.readers import inspect_ooxml_safety
from .output_model import (
    ExpectedOutput,
    OutputColumn,
    OutputPlan,
    PlannedCell,
    RepresentationError,
    build_expected_output,
    col_letter,
    col_number,
    number_text,
)


class PreserveUpdateError(RuntimeError):
    """Raised when K17 safety/preservation blocks Preserve & Update mode."""

    kind = "unsupported_workbook"


@dataclass
class ExportResult:
    target_path: Path
    sheet_name: str
    start_row: int
    written_rows: int
    column_sums: dict[int, Decimal]
    written_content_hash: str
    mode: str
    changed_members: list[str] = field(default_factory=list)
    adjustments: list[str] = field(default_factory=list)


def _num_xml(number: Any) -> str:
    """Exact (shortest round-trip) text of a number; XlsxWriter's default ``%.16G`` drops digits."""
    if isinstance(number, bool):
        return "1" if number else "0"
    if isinstance(number, int):
        return str(number)
    f = float(number)
    if f.is_integer() and abs(f) < 1e15:
        return str(int(f))
    return repr(f)


_EXACT_WS_CLASS: Any = None


def _exact_worksheet_class() -> Any:
    global _EXACT_WS_CLASS
    if _EXACT_WS_CLASS is None:
        base = importlib.import_module("xlsxwriter.worksheet").Worksheet

        class ExactNumberWorksheet(base):  # type: ignore[misc, valid-type]
            def _xml_number_element(self, number: Any, attributes: Any = ()) -> None:  # noqa: D401
                attr = "".join(f' {k}="{self._escape_attributes(v)}"' for k, v in attributes)
                self.fh.write(f"<c{attr}><v>{_num_xml(number)}</v></c>")

        _EXACT_WS_CLASS = ExactNumberWorksheet
    return _EXACT_WS_CLASS


def _legacy_plan(
    n_cols: int, target_cols: list[int], preserve_text_cols: set[int], formula_cols: set[int],
) -> OutputPlan:
    return OutputPlan(columns=[
        OutputColumn(out_pos=i, target_col=t, source_col=i + 1, header=str(t), origin="mapped",
                     text=t in preserve_text_cols, formula=t in formula_cols, text_format=t in preserve_text_cols)
        for i, t in enumerate(target_cols[:n_cols])
    ])


def _legacy_expected(plan: OutputPlan, rows: list[list[Any]]) -> ExpectedOutput:
    """Fixture/legacy callers: plan cells; values that are not exactly representable become exact text."""
    exp, issues, _ = build_expected_output(plan, rows)
    if issues:
        for r_i, raw in enumerate(rows):
            for col in plan.columns:
                v = raw[col.out_pos] if col.out_pos < len(raw) else None
                try:
                    from .output_model import plan_cell
                    exp.rows[r_i][col.out_pos] = plan_cell(v, col)
                except RepresentationError:
                    exp.rows[r_i][col.out_pos] = PlannedCell("T", number_text(v) if isinstance(v, (int, float, Decimal)) else str(v))
        exp.compute_fingerprint()
    return exp


def _sums(expected: ExpectedOutput, amount_target_cols: list[int]) -> dict[int, Decimal]:
    sums = {c: Decimal("0") for c in amount_target_cols}
    pos = {c.target_col: i for i, c in enumerate(expected.plan.columns)}
    for row in expected.rows:
        for t in amount_target_cols:
            i = pos.get(t)
            if i is None:
                continue
            cell = row[i]
            v = Decimal(repr(float(cell.value))) if cell.kind == "N" else (cell.value if cell.kind == "T" else None)
            ok, dec = parse_decimal_strict(v)
            if ok and dec is not None:
                sums[t] += dec
    return sums


def write_generated_workbook(
    output_path: str | Path, sheet_name: str, headers: list[str], expected: ExpectedOutput, *,
    publish: Callable[[Path, Path], None] | None = None,
    amount_target_cols: list[int] | None = None,
) -> ExportResult:
    """Mode 1 (Generate): a fresh workbook, written to a temporary name and atomically moved into place."""
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    tmp = out.with_name(f".{out.stem}.{uuid.uuid4().hex}.tmp{out.suffix}")
    amt = set(amount_target_cols or [])
    try:
        wb = xlsxwriter.Workbook(str(tmp), {"constant_memory": True, "strings_to_urls": False,
                                            "strings_to_formulas": False, "strings_to_numbers": False})
        try:
            ws = wb.add_worksheet(sheet_name[:31] or "Data", worksheet_class=_exact_worksheet_class())
            hdr_fmt = wb.add_format({"bold": True, "bg_color": "#1E293B", "font_color": "#FFFFFF"})
            fmts = {
                "text": wb.add_format({"num_format": "@"}),
                "text_qp": wb.add_format({"num_format": "@", "quote_prefix": True}),
                "qp": wb.add_format({"quote_prefix": True}),
                "amount": wb.add_format({"num_format": "#,##0.00"}),
                "date": wb.add_format({"num_format": "yyyy-mm-dd"}),
                "datetime": wb.add_format({"num_format": "yyyy-mm-dd hh:mm:ss"}),
            }
            hdr_qp = wb.add_format({"bold": True, "bg_color": "#1E293B", "font_color": "#FFFFFF", "quote_prefix": True})
            for c_idx, h in enumerate(headers):
                if str(h) != "":
                    ws.write_string(0, c_idx, str(h), hdr_qp if is_formula_injection(str(h)) else hdr_fmt)
            cols = expected.plan.columns
            for r_idx, row in enumerate(expected.rows, 1):
                for col, cell in zip(cols, row):
                    c_idx = col.target_col - 1
                    k = cell.kind
                    if k == "E":
                        continue
                    if k == "T":
                        fmt = (fmts["text_qp"] if cell.quote_prefix else fmts["text"]) if col.text_format else (
                            fmts["qp"] if cell.quote_prefix else None)
                        ws.write_string(r_idx, c_idx, cell.value, fmt)
                    elif k == "N":
                        ws.write_number(r_idx, c_idx, cell.value, fmts["amount"] if col.target_col in amt else None)
                    elif k == "B":
                        ws.write_boolean(r_idx, c_idx, bool(cell.value))
                    elif k == "D":
                        is_dt = isinstance(cell.value, dt.datetime) and (cell.value.time() != dt.time(0))
                        ws.write_datetime(r_idx, c_idx, cell.value, fmts["datetime"] if is_dt else fmts["date"])
                    elif k == "F":
                        ws.write_formula(r_idx, c_idx, "=" + cell.value)
        finally:
            wb.close()
        with open(tmp, "r+b") as fh:
            os.fsync(fh.fileno())
        (os.replace if publish is None else publish)(tmp, out)
    except BaseException:
        Path(tmp).unlink(missing_ok=True)
        raise
    return ExportResult(
        target_path=out, sheet_name=sheet_name[:31] or "Data", start_row=2, written_rows=len(expected.rows),
        column_sums=_sums(expected, sorted(amt)), written_content_hash=expected.fingerprint, mode="generate",
    )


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
    """Legacy/fixture entry point: plans cells from column flags and writes a generated workbook."""
    _ = audit_rows, precomputed_content_hash
    plan = _legacy_plan(len(headers), list(range(1, len(headers) + 1)), set(preserve_text_cols or ()), set(formula_cols or ()))
    return write_generated_workbook(output_path, sheet_name, headers, _legacy_expected(plan, rows),
                                    amount_target_cols=amount_target_cols)


# ------------------------------------------------------------------------------------------- streaming append
_ROW_TAG_RE = re.compile(rb"<row\b([^>]*)>")
_ROW_R_ATTR_RE = re.compile(rb'\br="(\d+)"')
_DIM_RE = re.compile(rb'<dimension\s+ref="([^"]+)"\s*/?>')
_SELF_CLOSE_SHEETDATA_RE = re.compile(rb"<sheetData\s*/>")
_CALC_CHAIN_OVERRIDE_RE = re.compile(rb'<Override\b[^>]*PartName="/xl/calcChain\.xml"[^>]*/>', re.IGNORECASE)
_CALC_CHAIN_REL_RE = re.compile(rb'<Relationship\b[^>]*Target="(?:/xl/)?calcChain\.xml"[^>]*/>', re.IGNORECASE)
_CELLXFS_RE = re.compile(rb'<cellXfs\b([^>]*)>(.*?)</cellXfs>', re.S)
_COUNT_ATTR_RE = re.compile(rb'\bcount="(\d+)"')
_XF_COUNT_RE = re.compile(rb"<xf\b")
_DATE1904_RE = re.compile(rb'<workbookPr\b[^>]*\bdate1904="(1|true)"', re.I)


def _excel_serial(val: dt.date | dt.datetime, date1904: bool = False) -> float | int:
    epoch = dt.datetime(1904, 1, 1) if date1904 else dt.datetime(1899, 12, 30)
    if isinstance(val, dt.datetime):
        delta = val.replace(tzinfo=None) - epoch
        return delta.days + (delta.seconds + delta.microseconds / 1_000_000) / 86400.0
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


_STYLE_SPECS = {
    "date": b'<xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>',
    "datetime": b'<xf numFmtId="22" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>',
    "text": b'<xf numFmtId="49" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>',
    "text_qp": b'<xf numFmtId="49" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" quotePrefix="1"/>',
    "qp": b'<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" quotePrefix="1"/>',
}


def _patch_styles(styles_xml: bytes, needed: list[str]) -> tuple[bytes, dict[str, int]]:
    """Append the cell formats required by the planned cells; existing style indices never change."""
    m = _CELLXFS_RE.search(styles_xml)
    if not m:
        raise PreserveUpdateError("Target workbook has no cell style table; dates and protected text cannot be stored safely.")
    existing = len(_XF_COUNT_RE.findall(m.group(2)))
    ids: dict[str, int] = {}
    extra = b""
    for i, key in enumerate(needed):
        ids[key] = existing + i
        extra += _STYLE_SPECS[key]
    attrs = m.group(1)
    new_count = existing + len(needed)
    attrs = _COUNT_ATTR_RE.sub(f'count="{new_count}"'.encode(), attrs) if _COUNT_ATTR_RE.search(attrs) else attrs + f' count="{new_count}"'.encode()
    patched = styles_xml[: m.start()] + b"<cellXfs" + attrs + b">" + m.group(2) + extra + b"</cellXfs>" + styles_xml[m.end():]
    return patched, ids


def _needed_styles(expected: ExpectedOutput) -> list[str]:
    need: set[str] = set()
    for row in expected.rows:
        for col, cell in zip(expected.plan.columns, row):
            if cell.kind == "D":
                need.add("datetime" if isinstance(cell.value, dt.datetime) and cell.value.time() != dt.time(0) else "date")
            elif cell.kind == "T":
                if col.text_format:
                    need.add("text_qp" if cell.quote_prefix else "text")
                elif cell.quote_prefix:
                    need.add("qp")
    return [k for k in _STYLE_SPECS if k in need]


def _build_append_rows_xml(start_row: int, expected: ExpectedOutput, style_ids: dict[str, int], date1904: bool) -> bytes:
    """Serialize appended rows as OOXML <row> elements (inline strings, exact numbers, styled serial dates)."""
    letters = {c.target_col: col_letter(c.target_col) for c in expected.plan.columns}
    order = sorted(range(len(expected.plan.columns)), key=lambda i: expected.plan.columns[i].target_col)
    parts: list[str] = []
    for r_offset, row in enumerate(expected.rows):
        r_num = start_row + r_offset
        cells: list[str] = []
        for i in order:
            col = expected.plan.columns[i]
            cell = row[i]
            k = cell.kind
            if k == "E":
                continue
            ref = f"{letters[col.target_col]}{r_num}"
            if k == "T":
                key = ("text_qp" if cell.quote_prefix else "text") if col.text_format else ("qp" if cell.quote_prefix else None)
                s_attr = f' s="{style_ids[key]}"' if key else ""
                cells.append(f'<c r="{ref}"{s_attr} t="inlineStr"><is><t xml:space="preserve">{_xml_escape(_escape_xstring(cell.value))}</t></is></c>')
            elif k == "N":
                cells.append(f'<c r="{ref}"><v>{_num_xml(cell.value)}</v></c>')
            elif k == "B":
                cells.append(f'<c r="{ref}" t="b"><v>{1 if cell.value else 0}</v></c>')
            elif k == "D":
                is_dt = isinstance(cell.value, dt.datetime) and cell.value.time() != dt.time(0)
                s_id = style_ids["datetime" if is_dt else "date"]
                cells.append(f'<c r="{ref}" s="{s_id}"><v>{_num_xml(_excel_serial(cell.value, date1904))}</v></c>')
            elif k == "F":
                cells.append(f'<c r="{ref}"><f>{_xml_escape(cell.value)}</f></c>')
        parts.append(f'<row r="{r_num}">{"".join(cells)}</row>')
    return "".join(parts).encode("utf-8")


_XML_ILLEGAL_RE = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f￾￿]|_x[0-9A-Fa-f]{4}_")


def _escape_xstring(s: str) -> str:
    """OOXML ST_Xstring escaping: control characters as _xHHHH_, and a literal _xHHHH_ protected."""
    if not _XML_ILLEGAL_RE.search(s):
        return s
    return _XML_ILLEGAL_RE.sub(lambda m: "_x005F" + m.group(0)[1:] if m.group(0).startswith("_x") else f"_x{ord(m.group(0)):04X}_", s)


def _scan_last_row(zf: zipfile.ZipFile, sheet_xml_path: str) -> tuple[int, str | None]:
    chunk_size = 4 * 1024 * 1024
    max_row = 0
    seq_row = 0
    old_dim: str | None = None
    tail = b""
    first = True
    with zf.open(sheet_xml_path, "r") as sf:
        while True:
            chunk = sf.read(chunk_size)
            if not chunk:
                break
            buf = tail + chunk
            start_scan = 0 if first else len(tail)
            if first:
                dm = _DIM_RE.search(buf)
                if dm:
                    old_dim = dm.group(1).decode("ascii", errors="ignore")
                first = False
            for rm in _ROW_TAG_RE.finditer(buf):
                if rm.start() < start_scan and not (rm.start() < start_scan < rm.end()):
                    continue
                r_attr = _ROW_R_ATTR_RE.search(rm.group(1))
                if r_attr:
                    seq_row = int(r_attr.group(1))
                else:
                    seq_row += 1
                max_row = max(max_row, seq_row)
            tail = buf[-128:] if len(buf) > 128 else buf
    return max_row, old_dim


def append_expected_output(
    target_path: str | Path, sheet_name: str, expected: ExpectedOutput, *,
    publish: Callable[[Path, Path], None] | None = None,
    amount_target_cols: list[int] | None = None, table_patches: dict[str, bytes] | None = None,
    sheet_replacements: list[tuple[bytes, bytes]] | None = None,
) -> ExportResult:
    """Append the planned rows below the last row of *sheet_name*, preserving every other package member.

    ``table_patches`` maps package member names to replacement bytes prepared by the capability check
    (expanded table / filter references); every other member except the worksheet, styles and calcChain
    references is copied byte-for-byte. The list of changed members is returned for verification.
    """
    target = Path(target_path)
    if not target.is_file():
        raise PreserveUpdateError(f"Target workbook does not exist: {target.name}")
    safety = inspect_ooxml_safety(target)
    if safety.security_blocks:
        raise PreserveUpdateError(f"K17 blocked the update: {safety.security_blocks}")
    patches = dict(table_patches or {})
    changed: list[str] = []
    with zipfile.ZipFile(target, "r") as zf_in:
        sheet_xml_path = _resolve_sheet_xml_path(zf_in, sheet_name)
        names = zf_in.namelist()
        date1904 = bool(_DATE1904_RE.search(zf_in.read("xl/workbook.xml")))
        has_calc_chain = any(n.lower() == "xl/calcchain.xml" for n in names)
        max_row, old_dim = _scan_last_row(zf_in, sheet_xml_path)
        start_row = max(max_row, 1) + 1
        end_row = start_row + len(expected.rows) - 1
        if end_row > 1_048_576:
            raise PreserveUpdateError("K27 blocked write: exceeds 1,048,576 Excel row limit.")
        needed = _needed_styles(expected)
        style_ids: dict[str, int] = {}
        if needed:
            if "xl/styles.xml" not in names:
                raise PreserveUpdateError("Target workbook has no style part; dates and protected text cannot be stored safely.")
            patches["xl/styles.xml"], style_ids = _patch_styles(zf_in.read("xl/styles.xml"), needed)
        append_bytes = _build_append_rows_xml(start_row, expected, style_ids, date1904)
        new_dim: bytes | None = None
        if old_dim and expected.rows:
            left_ref, right_ref = (old_dim.split(":", 1) + [old_dim])[:2] if ":" in old_dim else (old_dim, old_dim)
            m_right = re.match(r"([A-Z]+)", right_ref)
            right_col = col_number(m_right.group(1)) if m_right else 1
            use_col = max(right_col, max(expected.plan.target_cols or [1]))
            new_dim = f'<dimension ref="{left_ref}:{col_letter(use_col)}{max(end_row, max_row)}"/>'.encode("ascii")

        tmp = target.with_name(f".{target.stem}.{uuid.uuid4().hex}.tmp{target.suffix}")
        try:
            with zipfile.ZipFile(tmp, "w", compression=zipfile.ZIP_DEFLATED, allowZip64=True) as zf_out:
                for info in zf_in.infolist():
                    low = info.filename.lower()
                    if has_calc_chain and low == "xl/calcchain.xml":
                        changed.append(info.filename)  # stale calcChain removed; Excel rebuilds it on open
                        continue
                    out_info = zipfile.ZipInfo(info.filename, date_time=info.date_time)
                    out_info.compress_type = info.compress_type or zipfile.ZIP_DEFLATED
                    out_info.external_attr = info.external_attr
                    if info.filename in patches:
                        zf_out.writestr(out_info, patches[info.filename])
                        changed.append(info.filename)
                    elif has_calc_chain and info.filename == "[Content_Types].xml":
                        zf_out.writestr(out_info, _CALC_CHAIN_OVERRIDE_RE.sub(b"", zf_in.read(info)))
                        changed.append(info.filename)
                    elif has_calc_chain and low == "xl/_rels/workbook.xml.rels":
                        zf_out.writestr(out_info, _CALC_CHAIN_REL_RE.sub(b"", zf_in.read(info)))
                        changed.append(info.filename)
                    elif info.filename != sheet_xml_path:
                        with zf_in.open(info, "r") as src_f, zf_out.open(out_info, "w") as dst_f:
                            shutil.copyfileobj(src_f, dst_f, length=1024 * 1024)
                    else:
                        changed.append(info.filename)
                        _copy_sheet_with_rows(zf_in, info, zf_out, out_info, append_bytes, new_dim, sheet_xml_path,
                                              list(sheet_replacements or []))
        except BaseException:
            tmp.unlink(missing_ok=True)
            raise
    try:
        with open(tmp, "r+b") as fh:
            os.fsync(fh.fileno())
        (os.replace if publish is None else publish)(tmp, target)
    except BaseException:
        tmp.unlink(missing_ok=True)
        raise
    return ExportResult(
        target_path=target, sheet_name=sheet_name, start_row=start_row, written_rows=len(expected.rows),
        column_sums=_sums(expected, list(amount_target_cols or [])), written_content_hash=expected.fingerprint,
        mode="preserve_update", changed_members=changed,
    )


def _copy_sheet_with_rows(
    zf_in: zipfile.ZipFile, info: zipfile.ZipInfo, zf_out: zipfile.ZipFile, out_info: zipfile.ZipInfo,
    append_bytes: bytes, new_dim: bytes | None, sheet_xml_path: str, replacements: list[tuple[bytes, bytes]],
) -> None:
    chunk_size = 4 * 1024 * 1024
    with zf_in.open(info, "r") as src_f, zf_out.open(out_info, "w") as dst_f:
        if replacements:
            # Elements after </sheetData> (autoFilter etc.) are rewritten in memory: the tail is small.
            data = src_f.read()
            idx = data.find(b"</sheetData>")
            sc = _SELF_CLOSE_SHEETDATA_RE.search(data)
            if idx == -1 and not sc:
                raise PreserveUpdateError(f"Malformed worksheet XML in {sheet_xml_path}: missing </sheetData>.")
            if idx != -1:
                head, tail = data[:idx] + append_bytes, data[idx:]
            else:
                head, tail = data[:sc.start()] + b"<sheetData>" + append_bytes, b"</sheetData>" + data[sc.end():]
            if new_dim is not None:
                head = _DIM_RE.sub(lambda _m: new_dim, head, count=1)
            for old, new in replacements:
                if old not in tail:
                    raise PreserveUpdateError("Filter reference to extend was not found; the workbook changed.")
                tail = tail.replace(old, new, 1)
            dst_f.write(head)
            dst_f.write(tail)
            return
        pending = b""
        dim_done = new_dim is None
        inserted = False
        while True:
            blk = src_f.read(chunk_size)
            if not blk:
                break
            pending += blk
            if not dim_done:
                dm = _DIM_RE.search(pending)
                if dm:
                    pending = pending[:dm.start()] + new_dim + pending[dm.end():]  # type: ignore[operator]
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
                sc = _SELF_CLOSE_SHEETDATA_RE.search(pending)
                if sc:
                    dst_f.write(pending[:sc.start()] + b"<sheetData>" + append_bytes + b"</sheetData>" + pending[sc.end():])
                    pending = b""
                    inserted = True
                    continue
            if len(pending) > 64:
                dst_f.write(pending[:-64])
                pending = pending[-64:]
        if not inserted:
            idx = pending.find(b"</sheetData>")
            sc = _SELF_CLOSE_SHEETDATA_RE.search(pending)
            if idx != -1:
                dst_f.write(pending[:idx] + append_bytes + pending[idx:])
            elif sc:
                dst_f.write(pending[:sc.start()] + b"<sheetData>" + append_bytes + b"</sheetData>" + pending[sc.end():])
            else:
                raise PreserveUpdateError(f"Malformed worksheet XML in {sheet_xml_path}: missing </sheetData>.")
        elif pending:
            dst_f.write(pending)


def preserve_and_update_excel(
    target_path: str | Path,
    sheet_name: str,
    target_col_indices: list[int],
    rows: list[list[Any]],
    *,
    preserve_text_cols: set[int] | None = None,
    amount_target_cols: list[int] | None = None,
    formula_cols: set[int] | None = None,
    streaming_threshold_bytes: int = 0,
) -> ExportResult:
    """Legacy entry point: plans cells from column flags and appends them with the preserving writer.

    The capability gate (K17) is evaluated by the engine before calling the writer; this direct entry
    point keeps the conservative legacy refusal for workbooks the capability model does not cover.
    """
    _ = streaming_threshold_bytes
    target = Path(target_path)
    if not target.is_file():
        raise PreserveUpdateError(f"Target workbook does not exist: {target.name}")
    from .capabilities import assess_update_capability

    cap = assess_update_capability(target, sheet_name, list(target_col_indices))
    if not cap.allowed:
        raise PreserveUpdateError(f"K17 blocked Preserve & Update: {', '.join(i.code for i in cap.blocking)}")
    plan = _legacy_plan(len(target_col_indices), list(target_col_indices), set(preserve_text_cols or ()), set(formula_cols or ()))
    return append_expected_output(target, sheet_name, _legacy_expected(plan, rows),
                                  amount_target_cols=amount_target_cols,
                                  table_patches={**cap.patches_for(len(rows), target), **cap.workbook_patch(len(rows), target)},
                                  sheet_replacements=cap.sheet_replacements(len(rows)))
