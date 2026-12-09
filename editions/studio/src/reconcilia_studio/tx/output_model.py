"""Expected-output model and independent persisted-cell verification (K24).

The approved plan plus the approved source snapshot determine, *before writing*, exactly which Excel cell
representation every written cell must have (kind + value). Writers persist that representation; after
the write the target sheet XML is parsed directly (no Polars/fastexcel inference, no writer library) and
every written cell is compared with its expectation. Unrepresentable values are detected before writing.

Representation rules (documented in docs; covered by tests):
- ``None`` and the empty string are stored as a blank cell (Excel cannot distinguish them for the operator).
- Text is stored verbatim as a string cell. Text that Excel could treat as a formula (``= + - @``) is a
  string cell with the quote-prefix style where the writer supports it; it is never altered.
- Numbers keep their exact IEEE-754 double (shortest round-trip text). Integers and Decimals that a double
  cannot hold exactly (>15 significant digits) are *not representable as numbers*: the operator must choose
  a Text interpretation; they are never rounded silently.
- An explicit Text interpretation stores numbers as text (integral values without ``.0``).
- Dates are Excel serials with a date style, datetimes with millisecond precision (Excel's storage limit).
- Booleans are boolean cells. Restricted formulas (formula columns) are formula cells.
"""
from __future__ import annotations

import datetime as dt
import hashlib
import math
import re
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any, Iterable

from ..core.canonical import bh, is_excel_error, is_formula_injection

EXCEL_MAX_TEXT = 32767
_MAX_EXACT_DIGITS = 15
_EPOCH_1900 = dt.datetime(1899, 12, 30)
_EPOCH_1904 = dt.datetime(1904, 1, 1)
_MIN_DATE_1900 = dt.date(1900, 3, 1)  # Excel's 1900 leap-year bug makes earlier serials ambiguous
_XESC_RE = re.compile(r"_x([0-9A-Fa-f]{4})_")
_COL_RE = re.compile(r"([A-Z]+)(\d+)")
_BUILTIN_DATE_FMT_IDS = frozenset({14, 15, 16, 17, 18, 19, 20, 21, 22, 45, 46, 47})
_DATE_TOKEN_RE = re.compile(r"(?i)(y|m|d|h|s)")

TEXT_INTERPRETATIONS = frozenset({"text", "numeric_id"})


def col_letter(col: int) -> str:
    s = ""
    while col > 0:
        col, rem = divmod(col - 1, 26)
        s = chr(65 + rem) + s
    return s


def col_number(letters: str) -> int:
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch) - 64)
    return n


class RepresentationError(ValueError):
    """A value cannot be persisted in the requested Excel representation without changing it."""

    def __init__(self, code: str, message: str) -> None:
        super().__init__(message)
        self.code = code


@dataclass(frozen=True)
class OutputColumn:
    out_pos: int                 # 0-based position inside each write row
    target_col: int              # 1-based physical target column receiving the cell
    source_col: int | None       # 1-based source column, None for a constant
    header: str
    origin: str                  # "mapped" | "constant"
    text: bool = False           # explicit Text/identifier interpretation
    formula: bool = False        # restricted formula transfer
    text_format: bool = False    # apply the "@" display format to text cells
    constant_value: Any = None
    interp: str = ""             # explicit interpretation: "decimal" / "date" convert valid text values


@dataclass(slots=True)
class PlannedCell:
    kind: str                    # E T N D B F
    value: Any = None
    quote_prefix: bool = False


@dataclass
class OutputPlan:
    columns: list[OutputColumn]
    role_out: dict[str, Any] = field(default_factory=dict)  # role -> target column(s), resolved explicitly

    @property
    def target_cols(self) -> list[int]:
        return [c.target_col for c in self.columns]

    def column_for_source(self, source_col: int) -> OutputColumn | None:
        for c in self.columns:
            if c.source_col == source_col:
                return c
        return None


class OutputPlanError(ValueError):
    def __init__(self, code: str, message: str) -> None:
        super().__init__(message)
        self.code = code


def build_output_plan(plan: dict[str, Any], studio_mode: str, source_headers: list[str]) -> OutputPlan:
    """Resolve every written column explicitly: source column, physical target column and output position."""
    mappings = list(plan.get("column_mappings") or [])
    constants = list(plan.get("constant_assignments") or [])
    cols: list[OutputColumn] = []
    pos = 0
    for m in mappings:
        s = int(m["source_col_index"])
        t = int(m["target_col_index"]) if studio_mode != "generate" else pos + 1
        hdr = source_headers[s - 1] if 0 < s <= len(source_headers) else str(m.get("source_header_normalized") or s)
        if studio_mode != "generate" and m.get("target_header_normalized"):
            hdr = str(m.get("target_header_original") or m["target_header_normalized"])
        interp = str(m.get("expected_data_type") or "").lower()
        cols.append(OutputColumn(
            out_pos=pos, target_col=t, source_col=s, header=str(hdr), origin="mapped",
            text=interp in TEXT_INTERPRETATIONS, formula=m.get("transfer_mode") == "formula_restricted",
            text_format=bool(m.get("preserve_text_code")) or interp in TEXT_INTERPRETATIONS,
            interp=interp if interp in ("decimal", "date") else "",
        ))
        pos += 1
    for c in constants:
        t = int(c["target_col_index"]) if studio_mode != "generate" else pos + 1
        cols.append(OutputColumn(
            out_pos=pos, target_col=t, source_col=None,
            header=str(c.get("target_header") or f"CONST_{c['target_col_index']}"), origin="constant",
            constant_value=c.get("canonical_value"),
        ))
        pos += 1
    seen: dict[int, OutputColumn] = {}
    for c in cols:
        if c.target_col in seen:
            raise OutputPlanError(
                "DUPLICATE_TARGET_COLUMN",
                f"Two plan entries write target column {col_letter(c.target_col)} ({seen[c.target_col].header!r} and {c.header!r}).",
            )
        seen[c.target_col] = c
    return OutputPlan(columns=cols)


def resolve_roles(plan: dict[str, Any], out: OutputPlan) -> tuple[dict[str, Any], list[str]]:
    """Map source-indexed control roles to the physical target columns that receive them.

    Returns (role -> target column(s), list of problems). A financial role whose source column is not
    written cannot be reconciled on the target and is reported instead of being silently ignored.
    """
    roles = plan.get("control_roles") or {}
    resolved: dict[str, Any] = {}
    problems: list[str] = []
    for role, value in roles.items():
        if isinstance(value, list):
            outs = []
            for s in value:
                col = out.column_for_source(int(s))
                if col is None:
                    problems.append(f"{role}:{s}")
                else:
                    outs.append(col.target_col)
            resolved[role] = outs
        elif value is not None:
            col = out.column_for_source(int(value))
            if col is None:
                problems.append(f"{role}:{value}")
                resolved[role] = None
            else:
                resolved[role] = col.target_col
        else:
            resolved[role] = None
    return resolved, problems


def _digits(d: Decimal) -> int:
    t = d.normalize().as_tuple()
    return len(t.digits) if isinstance(t.exponent, int) else 99


def number_text(v: int | float | Decimal) -> str:
    """Canonical text for a number stored under an explicit Text interpretation."""
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, int):
        return str(v)
    if isinstance(v, float):
        if not math.isfinite(v):
            raise RepresentationError("NONFINITE_NUMBER", f"Non-finite number {v!r}.")
        if v.is_integer() and abs(v) < 1e15:
            return str(int(v))
        return repr(v)
    if not v.is_finite():
        raise RepresentationError("NONFINITE_NUMBER", f"Non-finite number {v!r}.")
    s = format(v, "f")
    if "." in s:
        s = s.rstrip("0").rstrip(".")
    return "0" if s in ("", "-0") else s


def plan_cell(value: Any, col: OutputColumn) -> PlannedCell:
    """The single source of truth for how a value is persisted. Raises RepresentationError if lossy."""
    if value is None:
        return PlannedCell("E")
    if isinstance(value, str):
        if value == "":
            return PlannedCell("E")
        if col.formula and value.lstrip().startswith("="):
            return PlannedCell("F", value.lstrip()[1:])
        if col.interp == "decimal":
            from ..core.canonical import parse_decimal_strict

            ok, dec = parse_decimal_strict(value)
            if not ok or dec is None:
                raise RepresentationError("NOT_A_NUMBER", f"{value[:40]!r} is not an unambiguous number; correct the cell or choose another interpretation.")
            return plan_cell(dec, OutputColumn(col.out_pos, col.target_col, col.source_col, col.header, col.origin))
        if col.interp == "date":
            parsed = _parse_date_text(value)
            if parsed is None:
                raise RepresentationError("NOT_A_DATE", f"{value[:40]!r} is not a valid date; correct the cell or choose another interpretation.")
            return plan_cell(parsed, OutputColumn(col.out_pos, col.target_col, col.source_col, col.header, col.origin))
        if len(value) > EXCEL_MAX_TEXT:
            raise RepresentationError("TEXT_TOO_LONG", f"Text of {len(value)} characters exceeds Excel's {EXCEL_MAX_TEXT}.")
        return PlannedCell("T", value, quote_prefix=is_formula_injection(value))
    if isinstance(value, bool):
        return PlannedCell("T", "TRUE" if value else "FALSE") if col.text else PlannedCell("B", value)
    if isinstance(value, (int, float, Decimal)):
        if col.text:
            return PlannedCell("T", number_text(value))
        if isinstance(value, float):
            if not math.isfinite(value):
                raise RepresentationError("NONFINITE_NUMBER", f"Non-finite number {value!r} cannot be stored.")
            return PlannedCell("N", 0.0 if value == 0 else value)
        dec = Decimal(value) if isinstance(value, int) else value
        if not dec.is_finite():
            raise RepresentationError("NONFINITE_NUMBER", f"Non-finite number {value!r} cannot be stored.")
        if dec != 0 and _digits(dec) > _MAX_EXACT_DIGITS:
            raise RepresentationError(
                "NUMBER_PRECISION",
                f"{number_text(value)} has more than {_MAX_EXACT_DIGITS} significant digits; Excel would round it. "
                "Choose the Text interpretation for this column to keep every digit.",
            )
        f = float(dec)
        if Decimal(repr(f)) != dec:
            raise RepresentationError("NUMBER_PRECISION", f"{number_text(value)} is not exactly representable in Excel.")
        return PlannedCell("N", 0.0 if f == 0 else f)
    if isinstance(value, dt.datetime):
        if value.tzinfo is not None:
            raise RepresentationError("TIMEZONE_DATETIME", "Timezone-aware datetimes are not supported by Excel cells.")
        v = _round_ms(value)
        if v.date() < _MIN_DATE_1900 or v.year > 9999:
            raise RepresentationError("DATE_RANGE", f"{value.isoformat()} is outside Excel's reliable date range.")
        return PlannedCell("D", v)
    if isinstance(value, dt.date):
        if value < _MIN_DATE_1900 or value.year > 9999:
            raise RepresentationError("DATE_RANGE", f"{value.isoformat()} is outside Excel's reliable date range.")
        return PlannedCell("D", value)
    if isinstance(value, dt.time):
        return PlannedCell("T", value.isoformat())
    raise RepresentationError("UNSUPPORTED_TYPE", f"Unsupported cell value type {type(value).__name__}.")


def _parse_date_text(text: str) -> dt.date | dt.datetime | None:
    from ..core.canonical import parse_date_strict

    t = text.strip()
    try:
        v = dt.datetime.fromisoformat(t)
        return v.date() if v.time() == dt.time(0) and len(t) <= 10 else v
    except ValueError:
        pass
    ok, d = parse_date_strict(t)
    return d if ok else None


def _round_ms(v: dt.datetime) -> dt.datetime:
    ms = int(round(v.microsecond / 1000.0))
    base = v.replace(microsecond=0)
    return base + dt.timedelta(milliseconds=ms)


def cell_key(cell: PlannedCell) -> str:
    """Canonical comparison key of a planned or persisted cell (kind-sensitive, exact)."""
    k, v = cell.kind, cell.value
    if k == "E":
        return "E:"
    if k == "T":
        return f"T:{v}"
    if k == "N":
        return f"N:{float(v)!r}"
    if k == "B":
        return "B:1" if v else "B:0"
    if k == "F":
        return f"F:{v}"
    if k == "X":
        return f"X:{v}"
    if k == "D":
        if isinstance(v, dt.datetime):
            if v.hour == v.minute == v.second == 0 and v.microsecond == 0:
                return f"D:{v.date().isoformat()}"
            return f"D:{v.isoformat(timespec='milliseconds')}"
        return f"D:{v.isoformat()}"
    return f"?:{v!r}"


_BLANK = PlannedCell("E")


def kind_label(kind: str) -> str:
    return {"E": "blank", "T": "text", "N": "number", "D": "date", "B": "boolean", "F": "formula", "X": "error"}.get(kind, kind)


def group_key(value: Any) -> str:
    """Breakdown group key; identical to the control evaluator's key so both sides group the same way."""
    from ..core.controls import _group_key

    return _group_key(value)


def cell_python_value(cell: PlannedCell) -> Any:
    """Value used for reconciliation sums/groups (numbers as Decimal of the exact stored double)."""
    if cell.kind == "N":
        f = float(cell.value)
        return Decimal(int(f)) if f.is_integer() and abs(f) < 1e15 else Decimal(repr(f))
    if cell.kind == "E":
        return None
    return cell.value


# ----------------------------------------------------------------------------------------------- expected
@dataclass
class ExpectedOutput:
    plan: OutputPlan
    rows: list[list[PlannedCell]]
    source_rows: list[int | None]     # 1-based Excel row of the source record (provenance), None if unknown
    fingerprint: str = ""

    def compute_fingerprint(self) -> str:
        h = hashlib.sha256()
        h.update(("|".join(f"{c.target_col}:{c.origin}" for c in self.plan.columns)).encode("utf-8"))
        for row in self.rows:
            h.update(b"\n")
            h.update("|".join(cell_key(c) for c in row).encode("utf-8"))
        self.fingerprint = h.hexdigest()
        return self.fingerprint


@dataclass
class RepresentationIssue:
    code: str
    message: str
    source_row: int | None
    source_col: int | None
    header: str
    sample: str


def build_expected_output(
    out: OutputPlan, write_rows: list[list[Any]], source_rows: list[int | None] | None = None,
    *, max_issues: int = 200,
) -> tuple[ExpectedOutput, list[RepresentationIssue], int]:
    """Plan every cell. Returns (expected output, first issues, total issue count)."""
    rows: list[list[PlannedCell]] = []
    issues: list[RepresentationIssue] = []
    issue_total = 0
    prov = source_rows or [None] * len(write_rows)
    for r_i, raw in enumerate(write_rows):
        planned: list[PlannedCell] = []
        for col in out.columns:
            v = raw[col.out_pos] if col.out_pos < len(raw) else None
            try:
                planned.append(plan_cell(v, col))
            except RepresentationError as exc:
                issue_total += 1
                if len(issues) < max_issues:
                    issues.append(RepresentationIssue(exc.code, str(exc), prov[r_i] if r_i < len(prov) else None,
                                                      col.source_col, col.header, str(v)[:80]))
                planned.append(PlannedCell("E"))
        rows.append(planned)
    exp = ExpectedOutput(out, rows, list(prov))
    exp.compute_fingerprint()
    return exp, issues, issue_total


# ----------------------------------------------------------------------------------------------- raw reader
def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _decode_xstring(s: str) -> str:
    return _XESC_RE.sub(lambda m: chr(int(m.group(1), 16)), s) if "_x" in s else s


@dataclass
class SheetCells:
    cells: dict[int, dict[int, PlannedCell]]   # row -> col -> cell (only requested rows)
    max_row: int                               # highest row number holding any <row> element
    last_value_row: int                        # highest row holding a non-empty cell value
    rows_digest_before: str                    # semantic digest of rows < row_from (untouched region)
    date1904: bool
    sums_before: dict[int, Decimal] = field(default_factory=dict)  # exact sums of sum_cols over [sum_from_row, row_from)


def workbook_meta(zf: zipfile.ZipFile, sheet_name: str) -> tuple[str, bool, set[int]]:
    from ..core.readers import _read_ooxml_date_style_indices, _read_ooxml_workbook_structure

    meta = _read_ooxml_workbook_structure(zf)
    path = next((s.get("target_path") for s in meta["sheets"] if s["name"] == sheet_name), None)
    if not path or path not in zf.namelist():
        raise KeyError(f"Worksheet {sheet_name!r} not found")
    date_styles, _ = _read_ooxml_date_style_indices(zf)
    return path, bool(meta["date1904"]), date_styles


def _shared_strings(zf: zipfile.ZipFile, limit_bytes: int = 256 * 1024 * 1024) -> list[str]:
    if "xl/sharedStrings.xml" not in zf.namelist():
        return []
    info = zf.getinfo("xl/sharedStrings.xml")
    if info.file_size > limit_bytes:
        raise ValueError("Shared string table exceeds the bounded verification limit.")
    out: list[str] = []
    with zf.open(info) as fh:
        for _, elem in ET.iterparse(fh, events=("end",)):
            if _local(elem.tag) == "si":
                # Only direct <t> and run <r><t> text form the value; phonetic <rPh> runs are excluded.
                out.append(_decode_xstring("".join(_si_text(elem))))
                elem.clear()
    return out


def _si_text(si: ET.Element) -> Iterable[str]:
    for child in si:
        ln = _local(child.tag)
        if ln == "t":
            yield child.text or ""
        elif ln == "r":
            for t in child:
                if _local(t.tag) == "t":
                    yield t.text or ""


def serial_to_datetime(serial: float, date1904: bool) -> dt.datetime:
    base = _EPOCH_1904 if date1904 else _EPOCH_1900
    return _round_ms(base + dt.timedelta(days=serial))


def _decode_cell(c: ET.Element, sst: list[str], date_styles: set[int], date1904: bool) -> PlannedCell:
    t = c.get("t") or "n"
    v_text = None
    f_text = None
    inline = None
    for child in c:
        ln = _local(child.tag)
        if ln == "v":
            v_text = child.text
        elif ln == "f":
            f_text = child.text or ""
        elif ln == "is":
            inline = "".join(_si_text(child))
    if f_text is not None and f_text != "":
        return PlannedCell("F", _decode_xstring(f_text))
    if t == "inlineStr":
        return PlannedCell("E") if inline is None else PlannedCell("T", _decode_xstring(inline)) if inline != "" else PlannedCell("E")
    if v_text is None:
        return PlannedCell("E")
    if t == "s":
        s = sst[int(v_text)]
        return PlannedCell("T", s) if s != "" else PlannedCell("E")
    if t in ("str",):
        return PlannedCell("T", _decode_xstring(v_text))
    if t == "b":
        return PlannedCell("B", v_text.strip() in ("1", "true"))
    if t == "e":
        return PlannedCell("X", v_text.strip())
    if t == "d":
        try:
            return PlannedCell("D", dt.datetime.fromisoformat(v_text.strip()))
        except ValueError:
            return PlannedCell("T", v_text)
    num = float(v_text)
    s_attr = c.get("s")
    if s_attr and s_attr.isdigit() and int(s_attr) in date_styles:
        d = serial_to_datetime(num, date1904)
        return PlannedCell("D", d.date() if d.time() == dt.time(0) else d)
    return PlannedCell("N", num)


def read_sheet_cells(
    path: str | Path, sheet_name: str, row_from: int, row_to: int, *,
    sum_cols: list[int] | None = None, sum_from_row: int = 2,
) -> SheetCells:
    """Independently parse the persisted worksheet XML.

    Cells of rows [row_from, row_to] are decoded. Rows before ``row_from`` are folded into a semantic
    digest (used to prove the untouched region is unchanged). ``max_row`` and ``last_value_row`` expose
    any extra rows written beyond the expected range.
    """
    with zipfile.ZipFile(path, "r") as zf:
        xml_path, date1904, date_styles = workbook_meta(zf, sheet_name)
        sst = _shared_strings(zf)
        cells: dict[int, dict[int, PlannedCell]] = {}
        from ..core.canonical import parse_decimal_strict

        sums = {c: Decimal("0") for c in (sum_cols or [])}
        h = hashlib.sha256()
        max_row = 0
        last_value_row = 0
        seq = 0
        with zf.open(xml_path) as fh:
            for _, elem in ET.iterparse(fh, events=("end",)):
                if _local(elem.tag) != "row":
                    continue
                r_attr = elem.get("r")
                seq = int(r_attr) if r_attr and r_attr.isdigit() else seq + 1
                r = seq
                max_row = max(max_row, r)
                decoded: dict[int, PlannedCell] = {}
                c_seq = 0
                for c in elem:
                    if _local(c.tag) != "c":
                        continue
                    ref = c.get("r")
                    m = _COL_RE.match(ref or "")
                    c_seq = col_number(m.group(1)) if m else c_seq + 1
                    cell = _decode_cell(c, sst, date_styles, date1904)
                    if cell.kind != "E":
                        decoded[c_seq] = cell
                if decoded:
                    last_value_row = max(last_value_row, r)
                if row_from <= r <= row_to:
                    cells[r] = decoded
                elif r < row_from and decoded:
                    if sums and r >= sum_from_row:
                        for c in sums:
                            cell = decoded.get(c)
                            if cell is not None:
                                ok, dec = parse_decimal_strict(cell_python_value(cell))
                                if ok and dec is not None:
                                    sums[c] += dec
                    h.update(f"{r}|".encode())
                    h.update("|".join(f"{k}={cell_key(v)}" for k, v in sorted(decoded.items())).encode("utf-8"))
                    h.update(b"\n")
                elem.clear()
    return SheetCells(cells, max_row, last_value_row, h.hexdigest(), date1904, sums)


def untouched_digest(path: str | Path, sheet_name: str, before_row: int) -> tuple[str, int, int]:
    """Semantic digest of rows < before_row (plus max/last value rows) of an existing workbook."""
    sc = read_sheet_cells(path, sheet_name, before_row, before_row - 1)
    return sc.rows_digest_before, sc.max_row, sc.last_value_row


def column_sums(path: str | Path, sheet_name: str, cols: list[int], row_from: int, row_to: int) -> dict[int, Decimal]:
    """Exact Decimal sums of numeric cells (number or strictly parsed numeric text) in a row range."""
    from ..core.canonical import parse_decimal_strict

    sc = read_sheet_cells(path, sheet_name, row_from, row_to)
    sums = {c: Decimal("0") for c in cols}
    for row in sc.cells.values():
        for c in cols:
            cell = row.get(c)
            if cell is None:
                continue
            ok, dec = parse_decimal_strict(cell_python_value(cell))
            if ok and dec is not None:
                sums[c] += dec
    return sums


# ----------------------------------------------------------------------------------------------- verify
@dataclass
class Mismatch:
    code: str
    row: int | None
    col: int | None
    header: str | None
    expected_kind: str | None
    actual_kind: str | None
    source_row: int | None
    category: str
    expected_preview: str = ""
    actual_preview: str = ""

    def to_dict(self, include_values: bool = False) -> dict[str, Any]:
        d = {
            "code": self.code, "row": self.row,
            "cell": f"{col_letter(self.col)}{self.row}" if (self.col and self.row) else None,
            "column_letter": col_letter(self.col) if self.col else None, "header": self.header,
            "expected_kind": self.expected_kind, "actual_kind": self.actual_kind,
            "source_row": self.source_row, "category": self.category,
        }
        if include_values:
            d["expected_preview"] = self.expected_preview[:60]
            d["actual_preview"] = self.actual_preview[:60]
        return d


@dataclass
class VerificationResult:
    executed: bool
    cells_expected: int
    cells_matched: int
    rows_expected: int
    rows_found: int
    extra_rows: int
    untouched_ok: bool
    mismatches: list[Mismatch]
    mismatch_count: int
    expected_fingerprint: str
    actual_fingerprint: str
    actual_cells: dict[int, dict[int, PlannedCell]] = field(default_factory=dict)

    @property
    def passed(self) -> bool:
        return (
            self.executed and self.mismatch_count == 0 and self.extra_rows == 0 and self.untouched_ok
            and self.rows_found == self.rows_expected and self.cells_matched == self.cells_expected
        )

    def summary(self) -> dict[str, Any]:
        return {
            "executed": self.executed, "cells_expected": self.cells_expected, "cells_matched": self.cells_matched,
            "rows_expected": self.rows_expected, "rows_found": self.rows_found, "extra_rows": self.extra_rows,
            "untouched_ok": self.untouched_ok, "mismatch_count": self.mismatch_count,
            "expected_sha256": self.expected_fingerprint, "actual_sha256": self.actual_fingerprint,
        }


def _category(exp: PlannedCell, act: PlannedCell) -> str:
    if exp.kind != act.kind:
        if act.kind == "E":
            return "missing_value"
        if exp.kind == "E":
            return "unexpected_value"
        return "type_changed"
    if exp.kind == "N":
        return "numeric_value_changed"
    if exp.kind == "D":
        return "date_value_changed"
    return "value_changed"


def verify_written_output(
    expected: ExpectedOutput, path: str | Path, sheet_name: str, start_row: int, *,
    untouched_digest_before: str | None, max_mismatches: int = 50,
) -> VerificationResult:
    """Compare the persisted cells of the written range with the expected output, cell by cell."""
    n = len(expected.rows)
    end_row = start_row + n - 1
    sc = read_sheet_cells(path, sheet_name, start_row, max(end_row, start_row - 1))
    mismatches: list[Mismatch] = []
    total = 0
    matched = 0
    rows_found = 0  # rows present on disk (rows whose expected cells are all blank are legitimately absent)
    h = hashlib.sha256()
    h.update(("|".join(f"{c.target_col}:{c.origin}" for c in expected.plan.columns)).encode("utf-8"))
    written_cols = set(expected.plan.target_cols)
    for i, exp_row in enumerate(expected.rows):
        r = start_row + i
        act_row = sc.cells.get(r, {})
        keys = []
        for col, exp in zip(expected.plan.columns, exp_row):
            act = act_row.get(col.target_col, _BLANK)
            ak = cell_key(act)
            keys.append(ak)
            if ak == cell_key(exp):
                matched += 1
            else:
                total += 1
                if len(mismatches) < max_mismatches:
                    mismatches.append(Mismatch(
                        "K24_CELL_MISMATCH", r, col.target_col, col.header, kind_label(exp.kind), kind_label(act.kind),
                        expected.source_rows[i] if i < len(expected.source_rows) else None, _category(exp, act),
                        cell_key(exp)[2:], cell_key(act)[2:],
                    ))
        # Cells written outside the authorized columns of this row are unexpected changes.
        for c_idx in sorted(set(act_row) - written_cols):
            total += 1
            if len(mismatches) < max_mismatches:
                mismatches.append(Mismatch("K24_UNEXPECTED_CELL", r, c_idx, None, "blank", kind_label(act_row[c_idx].kind),
                                           None, "unexpected_value", "", cell_key(act_row[c_idx])[2:]))
        if act_row or all(c.kind == "E" for c in exp_row):
            rows_found += 1
        h.update(b"\n")
        h.update("|".join(keys).encode("utf-8"))
    extra_rows = max(0, sc.last_value_row - end_row) if n else max(0, sc.last_value_row - (start_row - 1))
    if extra_rows:
        mismatches.append(Mismatch("K24_EXTRA_ROWS", end_row + 1, None, None, "blank", "value", None, "extra_rows"))
    untouched_ok = untouched_digest_before is None or untouched_digest_before == sc.rows_digest_before
    if not untouched_ok:
        mismatches.append(Mismatch("K24_UNTOUCHED_CHANGED", None, None, None, None, None, None, "existing_rows_changed"))
    return VerificationResult(
        executed=True, cells_expected=n * len(expected.plan.columns), cells_matched=matched, rows_expected=n,
        rows_found=rows_found, extra_rows=extra_rows, untouched_ok=untouched_ok, mismatches=mismatches,
        mismatch_count=total + (1 if extra_rows else 0) + (0 if untouched_ok else 1),
        expected_fingerprint=expected.fingerprint, actual_fingerprint=h.hexdigest(), actual_cells=sc.cells,
    )


def expected_header_digest(headers: list[str]) -> str:
    """Digest of row 1 of a generated sheet as ``read_sheet_cells`` computes it (header row is untouched data)."""
    h = hashlib.sha256()
    cells = {i + 1: PlannedCell("T", str(hd)) for i, hd in enumerate(headers) if str(hd) != ""}
    if cells:
        h.update(b"1|")
        h.update("|".join(f"{k}={cell_key(v)}" for k, v in sorted(cells.items())).encode("utf-8"))
        h.update(b"\n")
    return h.hexdigest()
