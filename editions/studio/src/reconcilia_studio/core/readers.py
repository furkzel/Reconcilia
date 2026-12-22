"""High-speed offline dataset readers, OOXML recovery, and K17 safety inspector for Reconcilia Studio."""
from __future__ import annotations

import datetime as dt
import posixpath
import re
import uuid
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass, field
from decimal import Decimal
from pathlib import Path
from typing import Any

import fastexcel
import polars as pl

from .canonical import (
    bh,
    is_excel_error,
    normalize,
    parse_date_strict,
    parse_decimal_strict,
    sha256_cjson,
    sha256_file,
)
from .diagnostics import DiagnosticFinding, finding_from_exception, sanitize_diagnostic_text

MAX_OOXML_UNCOMPRESSED_BYTES = 512 * 1024 * 1024  # 512 MiB zip-bomb ceiling
MAX_OOXML_ENTRIES = 5000
MAX_OOXML_COMPRESSION_RATIO = 100.0
_XXE_RE = re.compile(rb"<!(?:DOCTYPE|ENTITY)\b", re.IGNORECASE)
_CELL_REF_RE = re.compile(r"^([A-Z]+)(\d+)$")
_BUILTIN_DATE_FMT_IDS = frozenset({14, 15, 16, 17, 18, 19, 20, 21, 22, 45, 46, 47})
_DATE_FMT_TOKEN_RE = re.compile(r"[dmyhs]", re.IGNORECASE)
_LONG_INT_TEXT_RE = re.compile(r"^-?\d{16,}$")
_LEADING_ZERO_TEXT_RE = re.compile(r"0\d+")

_OVERRIDE_MODES = frozenset({"auto", "numeric_id", "text", "date", "decimal"})


class IngestionError(RuntimeError):
    """Structured workbook/sheet ingestion error carrying an actionable DiagnosticFinding."""

    def __init__(self, message: str, finding: DiagnosticFinding) -> None:
        super().__init__(message)
        self.finding = finding


def col_index_to_letter(col_idx: int) -> str:
    n = col_idx
    chars: list[str] = []
    while n > 0:
        n, rem = divmod(n - 1, 26)
        chars.append(chr(65 + rem))
    return "".join(reversed(chars)) or "A"


def _col_letter_to_index(col_letters: str) -> int:
    total = 0
    for ch in col_letters.upper():
        if "A" <= ch <= "Z":
            total = total * 26 + (ord(ch) - ord("A") + 1)
    return total


def _parse_cell_ref(ref: str) -> tuple[int | None, int | None]:
    if not ref:
        return None, None
    m = _CELL_REF_RE.match(ref.strip().upper())
    if not m:
        return None, None
    return _col_letter_to_index(m.group(1)), int(m.group(2))


def classify_storage_path(path: Path) -> str:
    s = str(path)
    low = s.lower()
    if low.startswith(("http://", "https://", "sharepoint://")):
        return "cloud_url"
    if any(tok in low for tok in ("onedrive", "sharepoint", "dropbox", "google drive", "icloud")):
        return "cloud_synced_local"
    if low.startswith(("\\\\?\\", "\\\\.\\", "http:", "https:")) or "davwwwroot" in low:
        return "unsupported"
    if s.startswith("\\\\"):
        return "smb_unc"
    import os
    if os.name == "nt":
        import ctypes
        drive = ctypes.windll.kernel32.GetDriveTypeW(path.absolute().anchor)
        return {3: "local_ntfs", 4: "smb_unc"}.get(drive, "unsupported")
    return "local_ntfs"


@dataclass
class OOXMLSafetyReport:
    safe_for_preserve_update: bool
    unsupported_features: list[str] = field(default_factory=list)
    security_blocks: list[str] = field(default_factory=list)
    sheets: list[str] = field(default_factory=list)
    total_uncompressed_bytes: int = 0
    entry_count: int = 0
    has_vba: bool = False


@dataclass
class WorksheetInfo:
    """Metadata describing a worksheet discovered in read-only mode."""

    name: str
    index: int
    state: str = "visible"  # visible | hidden | veryHidden
    protected: bool = False
    is_empty_hint: bool = False

    def to_dict(self) -> dict[str, Any]:
        return {
            "name": self.name,
            "index": self.index,
            "state": self.state,
            "protected": self.protected,
            "is_empty_hint": self.is_empty_hint,
        }


@dataclass
class WorksheetDiscoveryResult:
    """Result of non-destructive worksheet discovery for source or target workbooks."""

    path: str
    exists: bool
    readable: bool
    format_ext: str
    sheets: list[WorksheetInfo] = field(default_factory=list)
    date1904: bool = False
    error_finding: DiagnosticFinding | None = None

    def sheet_names(self) -> list[str]:
        return [s.name for s in self.sheets]


@dataclass
class DatasetBundle:
    """Full safe ingestion bundle containing Polars frame, safely materialized rows, and findings."""

    df: pl.DataFrame
    sheet_name: str
    headers: list[str]
    rows: list[list[Any]]
    findings: list[DiagnosticFinding] = field(default_factory=list)
    workbook_meta: dict[str, Any] = field(default_factory=dict)


def inspect_ooxml_safety(
    path: str | Path,
    max_uncompressed_bytes: int = MAX_OOXML_UNCOMPRESSED_BYTES,
    max_entries: int = MAX_OOXML_ENTRIES,
    max_ratio: float = MAX_OOXML_COMPRESSION_RATIO,
) -> OOXMLSafetyReport:
    """Inspect OOXML (.xlsx/.xlsm) container BEFORE opening in openpyxl (K17 zip-bomb/XXE/feature gate)."""
    p = Path(path)
    ext = p.suffix.lower()
    if ext in (".csv", ".parquet"):
        return OOXMLSafetyReport(safe_for_preserve_update=False, unsupported_features=[f"non_ooxml:{ext}"])
    if ext == ".xlsb":
        return OOXMLSafetyReport(safe_for_preserve_update=False, unsupported_features=["xlsb_binary_format"])
    if not zipfile.is_zipfile(p):
        return OOXMLSafetyReport(
            safe_for_preserve_update=False,
            security_blocks=["invalid_zip_container"],
            unsupported_features=["invalid_zip_container"],
        )

    unsupported: list[str] = []
    security_blocks: list[str] = []
    total_uncompressed = 0
    has_vba = False
    sheets: list[str] = []

    with zipfile.ZipFile(p, "r") as zf:
        infos = zf.infolist()
        if len(infos) > max_entries:
            security_blocks.append(f"zip_entry_count_exceeded:{len(infos)}")

        for info in infos:
            total_uncompressed += info.file_size
            if info.file_size > max_uncompressed_bytes or total_uncompressed > max_uncompressed_bytes:
                security_blocks.append(f"zip_bomb_size_exceeded:{total_uncompressed}")
                break
            if info.compress_size > 0:
                ratio = info.file_size / info.compress_size
                if ratio > max_ratio and info.file_size > 1024 * 1024:
                    security_blocks.append(f"zip_bomb_ratio_exceeded:{ratio:.1f}")
                    break

            name = info.filename.lower()
            if name.endswith("vbaproject.bin"):
                has_vba = True
                unsupported.append("vba_macros")
            elif "pivottables/" in name or "pivotcache" in name:
                unsupported.append("pivot_tables")
            elif "charts/" in name:
                unsupported.append("charts")
            elif "querytables/" in name:
                unsupported.append("query_tables")
            elif "externallinks/" in name:
                unsupported.append("external_links")
            elif "customxml/" in name:
                unsupported.append("custom_xml")
            elif "threadedcomments/" in name:
                unsupported.append("threaded_comments")
            elif "comments" in name:
                unsupported.append("comments")
            elif "tables/" in name:
                unsupported.append("excel_tables")
            elif "drawings/" in name:
                unsupported.append("drawings")
            elif "slicers/" in name:
                unsupported.append("slicers")
            elif "timelines/" in name:
                unsupported.append("timelines")
            elif "ctrlprops/" in name:
                unsupported.append("form_controls")
            elif "activex/" in name:
                unsupported.append("activex_controls")
            elif "embeddings/" in name:
                unsupported.append("embedded_objects")

            if name.endswith((".xml", ".rels")) and info.file_size <= 20 * 1024 * 1024:
                with zf.open(info, "r") as fh:
                    head = fh.read(8192)
                    if _XXE_RE.search(head):
                        security_blocks.append(f"xxe_doctype_detected:{info.filename}")

        if not security_blocks and "xl/workbook.xml" in zf.namelist():
            wb_xml = zf.read("xl/workbook.xml")
            wb_text = wb_xml.decode("utf-8", errors="replace")
            try:
                wb_root = ET.fromstring(wb_xml)
                for elem in wb_root.iter():
                    tag = elem.tag.split("}")[-1]
                    if tag == "workbookProtection" and elem.attrib:
                        unsupported.append("workbook_protection")
                    elif tag == "definedName":
                        unsupported.append("defined_names")
                    elif tag == "sheet" and elem.attrib.get("name"):
                        sheets.append(elem.attrib["name"])
            except ET.ParseError:
                if "<workbookProtection" in wb_text:
                    unsupported.append("workbook_protection")
                if "<definedNames" in wb_text:
                    unsupported.append("defined_names")
                sheets = re.findall(r'<sheet\b[^>]*\bname="([^"]+)"', wb_text)

        if not security_blocks:
            ws_chunk_bytes = 4 * 1024 * 1024
            for name in zf.namelist():
                if name.lower().startswith("xl/worksheets/") and name.lower().endswith(".xml"):
                    tail = b""
                    with zf.open(name, "r") as sf:
                        while True:
                            chunk = sf.read(ws_chunk_bytes)
                            if not chunk:
                                break
                            buf = tail + chunk
                            if _XXE_RE.search(buf):
                                security_blocks.append(f"xxe_doctype_detected:{name}")
                            if b"<sheetProtection" in buf:
                                unsupported.append("sheet_protection")
                            if b"<tableParts" in buf:
                                unsupported.append("excel_tables")
                            if b"<autoFilter" in buf:
                                unsupported.append("auto_filter")
                            if b"<mergeCells" in buf:
                                unsupported.append("merged_cells")
                            tail = buf[-256:] if len(buf) > 256 else buf

    dedup_unsupported = sorted(set(unsupported + security_blocks))
    return OOXMLSafetyReport(
        safe_for_preserve_update=(len(dedup_unsupported) == 0),
        unsupported_features=dedup_unsupported,
        security_blocks=sorted(set(security_blocks)),
        sheets=sheets,
        total_uncompressed_bytes=total_uncompressed,
        entry_count=len(infos),
        has_vba=has_vba,
    )


def _is_date_format_code(code: str) -> bool:
    if not code:
        return False
    cleaned = re.sub(r'"[^"]*"', "", code)
    cleaned = re.sub(r"\[[^\]]*\]", "", cleaned)
    cleaned = re.sub(r"\\.", "", cleaned)
    return bool(_DATE_FMT_TOKEN_RE.search(cleaned)) and any(ch in cleaned.lower() for ch in ("y", "d", "/"))


def _read_ooxml_workbook_structure(zf: zipfile.ZipFile) -> dict[str, Any]:
    """Read xl/workbook.xml + xl/_rels/workbook.xml.rels to map sheet names, states, targets, date1904."""
    rels: dict[str, str] = {}
    if "xl/_rels/workbook.xml.rels" in zf.namelist():
        rel_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
        for elem in rel_root.iter():
            if elem.tag.split("}")[-1] == "Relationship":
                rid = elem.attrib.get("Id")
                target = elem.attrib.get("Target", "")
                if rid and target:
                    norm_t = target.lstrip("/")
                    if not norm_t.startswith("xl/"):
                        norm_t = posixpath.normpath(posixpath.join("xl", norm_t))
                    rels[rid] = norm_t

    date1904 = False
    sheets: list[dict[str, Any]] = []
    if "xl/workbook.xml" in zf.namelist():
        wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
        idx = 0
        for elem in wb_root.iter():
            tag = elem.tag.split("}")[-1]
            if tag == "workbookPr":
                val = str(elem.attrib.get("date1904", "")).strip().lower()
                if val in ("1", "true"):
                    date1904 = True
            elif tag == "sheet":
                name = elem.attrib.get("name")
                if not name:
                    continue
                idx += 1
                state = elem.attrib.get("state", "visible") or "visible"
                rid = None
                for k, v in elem.attrib.items():
                    if k.split("}")[-1] == "id":
                        rid = v
                        break
                target_path = rels.get(rid or "")
                sheets.append({
                    "name": name,
                    "index": idx,
                    "state": state,
                    "target_path": target_path,
                })
    return {"date1904": date1904, "sheets": sheets}


def _read_ooxml_date_style_indices(zf: zipfile.ZipFile) -> tuple[set[int], dict[int, str]]:
    """Return set of cellXfs indices that format numbers as dates, plus xf->formatCode preview."""
    if "xl/styles.xml" not in zf.namelist():
        return set(), {}
    date_styles: set[int] = set()
    fmt_codes: dict[int, str] = {}
    try:
        root = ET.fromstring(zf.read("xl/styles.xml"))
    except ET.ParseError:
        return set(), {}

    custom_fmts: dict[int, str] = {}
    for elem in root.iter():
        if elem.tag.split("}")[-1] == "numFmt":
            try:
                fid = int(elem.attrib.get("numFmtId", "-1"))
            except ValueError:
                continue
            custom_fmts[fid] = elem.attrib.get("formatCode", "")

    for elem in root.iter():
        if elem.tag.split("}")[-1] == "cellXfs":
            xf_idx = 0
            for child in elem:
                if child.tag.split("}")[-1] != "xf":
                    continue
                try:
                    num_fmt_id = int(child.attrib.get("numFmtId", "0"))
                except ValueError:
                    num_fmt_id = 0
                code = custom_fmts.get(num_fmt_id, "")
                if num_fmt_id in _BUILTIN_DATE_FMT_IDS or _is_date_format_code(code):
                    date_styles.add(xf_idx)
                    fmt_codes[xf_idx] = code or f"numFmtId={num_fmt_id}"
                xf_idx += 1
            break
    return date_styles, fmt_codes


def discover_worksheets(path: str | Path, *, role: str = "target") -> WorksheetDiscoveryResult:
    """Discover worksheets cleanly without mutating or locking the target workbook."""
    p = Path(path)
    ext = p.suffix.lower()
    if not str(path).strip() or not p.exists():
        return WorksheetDiscoveryResult(path=str(p), exists=False, readable=False, format_ext=ext)
    if p.is_dir():
        return WorksheetDiscoveryResult(
            path=str(p),
            exists=True,
            readable=False,
            format_ext=ext,
            error_finding=DiagnosticFinding(
                stage="worksheet_discovery",
                severity="blocking",
                category="workbook_unreadable",
                role=role,
                workbook_name=p.name,
                recommended_actions=["reload_workbook"],
                technical_detail=f"Path is a directory: {sanitize_diagnostic_text(str(p))}",
            ),
        )

    if ext == ".csv":
        return WorksheetDiscoveryResult(
            path=str(p),
            exists=True,
            readable=True,
            format_ext=ext,
            sheets=[WorksheetInfo(name="CSV", index=1)],
        )
    if ext == ".parquet":
        return WorksheetDiscoveryResult(
            path=str(p),
            exists=True,
            readable=True,
            format_ext=ext,
            sheets=[WorksheetInfo(name="Parquet", index=1)],
        )

    try:
        if ext in (".xlsx", ".xlsm") and zipfile.is_zipfile(p):
            with zipfile.ZipFile(p, "r") as zf:
                meta = _read_ooxml_workbook_structure(zf)
                names_in_zip = set(zf.namelist())
                sheets: list[WorksheetInfo] = []
                for entry in meta["sheets"]:
                    tpath = entry.get("target_path")
                    protected = False
                    is_empty = False
                    if tpath and tpath in names_in_zip:
                        with zf.open(tpath, "r") as sf:
                            head = sf.read(65536)
                        protected = b"<sheetProtection" in head
                        is_empty = b"<c " not in head and b"<c>" not in head
                    sheets.append(
                        WorksheetInfo(
                            name=entry["name"],
                            index=entry["index"],
                            state=entry["state"],
                            protected=protected,
                            is_empty_hint=is_empty,
                        )
                    )
                if not sheets:
                    reader = fastexcel.read_excel(p)
                    sheets = [WorksheetInfo(name=n, index=i) for i, n in enumerate(reader.sheet_names, 1)]
                return WorksheetDiscoveryResult(
                    path=str(p),
                    exists=True,
                    readable=True,
                    format_ext=ext,
                    sheets=sheets,
                    date1904=bool(meta["date1904"]),
                )

        reader = fastexcel.read_excel(p)
        sheets = [WorksheetInfo(name=n, index=i) for i, n in enumerate(reader.sheet_names, 1)]
        return WorksheetDiscoveryResult(
            path=str(p),
            exists=True,
            readable=True,
            format_ext=ext,
            sheets=sheets,
        )
    except Exception as exc:
        finding = finding_from_exception("worksheet_discovery", exc, role=role, workbook_name=p.name)
        return WorksheetDiscoveryResult(
            path=str(p),
            exists=True,
            readable=False,
            format_ext=ext,
            error_finding=finding,
        )


def list_sheets(path: str | Path) -> list[str]:
    p = Path(path)
    ext = p.suffix.lower()
    if ext == ".csv":
        return ["CSV"]
    if ext == ".parquet":
        return ["Parquet"]
    reader = fastexcel.read_excel(p)
    return list(reader.sheet_names)


def _format_clean_serial(serial: float) -> str:
    if abs(serial - round(serial)) < 1e-6:
        return str(int(round(serial)))
    txt = f"{serial:.10f}".rstrip("0").rstrip(".")
    return txt


def _serial_from_polars_raw(raw_val: int | float, is_datetime: bool, date1904: bool = False) -> str:
    days_since_unix = (float(raw_val) / 86_400_000.0) if is_datetime else float(raw_val)
    epoch_offset = 24107.0 if date1904 else 25569.0
    return _format_clean_serial(days_since_unix + epoch_offset)


def _format_raw_number_str(raw_v: str) -> str:
    s = raw_v.strip()
    if not s:
        return ""
    if re.fullmatch(r"-?\d+", s):
        return s
    if re.fullmatch(r"-?\d+\.0+", s):
        return s.split(".", 1)[0]
    try:
        dec = Decimal(s)
        if dec == dec.to_integral_value() and abs(dec) < Decimal("1e28"):
            return str(int(dec))
        return format(dec.normalize(), "f") if "e" in s.lower() and abs(dec) < Decimal("1e20") else s
    except Exception:
        return s


def _inspect_ooxml_sheet_details(
    path: Path,
    sheet_name: str,
    headers_count: int,
    text_cols: set[int] | None = None,
) -> dict[str, Any]:
    """Stream-inspect OOXML sheet cells for exact raw <v>, date-formatted numbers, errors, formulas, 1904 & serial 60."""
    details: dict[str, Any] = {
        "date1904": False,
        "date_styles": set(),
        "fmt_codes": {},
        "raw_cell_overrides": {},  # (excel_row_1based, col_idx_1based) -> raw value string
        "error_cells": [],  # list of (row1, col1, cell_ref, err_token)
        "uncached_formulas": [],  # list of (row1, col1, cell_ref)
        "cached_formula_count": 0,
        "serial60_cells": [],  # list of (row1, col1, cell_ref)
        "date_formatted_cells": {},  # col1 -> list[(row1, cell_ref, raw_v, fmt_code)]
        "large_numeric_cells": {},  # col1 -> list[(row1, cell_ref, raw_v)]
        "leading_zero_text_cells": set(),  # col1 set
        "row1_headers": {},  # col1 -> raw header string
        "typed_in_text_cols": {},  # (row1, col1) -> ("n"|"d"|"b", raw) for typed cells in columns read as text
        "origin_row": None,  # first row / column holding a value (start of the reader's used range)
        "origin_col": None,
    }
    if path.suffix.lower() not in (".xlsx", ".xlsm") or not zipfile.is_zipfile(path):
        return details

    with zipfile.ZipFile(path, "r") as zf:
        meta = _read_ooxml_workbook_structure(zf)
        details["date1904"] = bool(meta["date1904"])
        target_xml: str | None = None
        for s in meta["sheets"]:
            if s["name"] == sheet_name:
                target_xml = s.get("target_path")
                break
        if not target_xml or target_xml not in zf.namelist():
            return details

        date_styles, fmt_codes = _read_ooxml_date_style_indices(zf)
        details["date_styles"] = date_styles
        details["fmt_codes"] = fmt_codes

        shared_strings: list[str] = []
        if "xl/sharedStrings.xml" in zf.namelist():
            info_ss = zf.getinfo("xl/sharedStrings.xml")
            if info_ss.file_size <= 32 * 1024 * 1024:
                with zf.open(info_ss, "r") as ssf:
                    for _, elem in ET.iterparse(ssf, events=("end",)):
                        if elem.tag.split("}")[-1] == "si":
                            shared_strings.append("".join(elem.itertext()))
                            elem.clear()
        # Per-shared-string flags computed once (not once per referencing cell).
        n_ss = len(shared_strings)
        ss_leading_zero = [bool(_LEADING_ZERO_TEXT_RE.fullmatch(s.strip())) for s in shared_strings]
        ss_error = [is_excel_error(s) for s in shared_strings]

        is_1904 = details["date1904"]
        row1_headers = details["row1_headers"]
        error_cells = details["error_cells"]
        raw_overrides = details["raw_cell_overrides"]
        uncached = details["uncached_formulas"]
        serial60 = details["serial60_cells"]
        date_cells = details["date_formatted_cells"]
        large_cells = details["large_numeric_cells"]
        lz_cols = details["leading_zero_text_cells"]
        typed_cells = details["typed_in_text_cols"]
        max_col = max(1, headers_count)
        cached_formulas = 0
        col_cache: dict[str, int] = {}

        with zf.open(target_xml, "r") as sf:
            for _, elem in ET.iterparse(sf, events=("end",)):
                tag = elem.tag
                if tag[-2:] != "}c" and tag != "c":
                    if tag[-4:] == "}row" or tag == "row":
                        elem.clear()
                    continue
                ref = elem.get("r", "")
                letters = ref.rstrip("0123456789")
                digits = ref[len(letters):]
                col1 = col_cache.get(letters)
                if col1 is None:
                    col1, _unused = _parse_cell_ref(f"{letters}1") if letters else (None, None)
                    if col1 is not None:
                        col_cache[letters] = col1
                if col1 is None or not digits or not digits.isascii():
                    col1, row1 = _parse_cell_ref(ref)
                    if col1 is None or row1 is None:
                        elem.clear()
                        continue
                else:
                    row1 = int(digits)

                cell_type = elem.get("t", "n")
                v_text: str | None = None
                f_present = False
                is_inline = ""
                for child in elem:
                    ctag = child.tag
                    if ctag[-2:] == "}v" or ctag == "v":
                        if child.text is not None:
                            v_text = child.text
                    elif ctag[-2:] == "}f" or ctag == "f":
                        f_present = True
                    elif ctag[-3:] == "}is" or ctag == "is":
                        is_inline = "".join(child.itertext())

                if v_text is not None or is_inline or f_present:
                    if details["origin_row"] is None or row1 < details["origin_row"]:
                        details["origin_row"] = row1
                    if details["origin_col"] is None or col1 < details["origin_col"]:
                        details["origin_col"] = col1
                if row1 == 1:
                    if cell_type == "s" and v_text is not None and v_text.isdigit():
                        si_idx = int(v_text)
                        hdr_txt = shared_strings[si_idx] if 0 <= si_idx < n_ss else ""
                    elif is_inline:
                        hdr_txt = is_inline
                    else:
                        hdr_txt = v_text or ""
                    row1_headers[col1] = hdr_txt
                    elem.clear()
                    continue

                if row1 < 2 or col1 > max_col:
                    elem.clear()
                    continue

                if cell_type == "s":
                    if f_present:
                        if v_text is None and not is_inline:
                            uncached.append((row1, col1, ref))
                        else:
                            cached_formulas += 1
                    if v_text is not None and v_text.isdigit():
                        si_idx = int(v_text)
                        if 0 <= si_idx < n_ss:
                            if ss_leading_zero[si_idx]:
                                lz_cols.add(col1)
                            if ss_error[si_idx]:
                                error_cells.append((row1, col1, ref, shared_strings[si_idx].strip()))
                    elem.clear()
                    continue

                if cell_type == "e":
                    err_tok = (v_text or "#VALUE!").strip()
                    error_cells.append((row1, col1, ref, err_tok))
                    raw_overrides[(row1, col1)] = err_tok
                elif f_present and v_text is None and not is_inline:
                    uncached.append((row1, col1, ref))
                elif f_present and v_text is not None:
                    cached_formulas += 1

                if cell_type == "str" and v_text is not None:
                    if _LEADING_ZERO_TEXT_RE.fullmatch(v_text.strip()):
                        lz_cols.add(col1)
                    if is_excel_error(v_text):
                        error_cells.append((row1, col1, ref, v_text.strip()))
                elif cell_type == "b" and v_text is not None and text_cols and col1 in text_cols and not f_present:
                    typed_cells[(row1, col1)] = ("b", v_text.strip())
                if (cell_type == "n" or cell_type == "") and v_text is not None:
                    style_str = elem.get("s")
                    style_idx = int(style_str) if style_str and style_str.isdigit() else None
                    is_date_style = style_idx is not None and style_idx in date_styles
                    if text_cols and col1 in text_cols:
                        # A typed cell inside a column the frame reader degraded to text: keep its real type.
                        typed_cells[(row1, col1)] = ("d" if is_date_style else "n", v_text.strip())
                    # Only dates and potentially >=16-digit integers need the exact raw string.
                    if is_date_style or len(v_text) >= 16 or "E" in v_text or "e" in v_text:
                        raw_clean = _format_raw_number_str(v_text)
                        if is_date_style:
                            date_cells.setdefault(col1, []).append(
                                (row1, ref, raw_clean, fmt_codes.get(style_idx, "date"))
                            )
                            try:
                                serial_num = float(v_text)
                                if not is_1904 and abs(serial_num - 60.0) < 1e-6:
                                    serial60.append((row1, col1, ref))
                            except ValueError:
                                pass
                        if _LONG_INT_TEXT_RE.match(raw_clean):
                            large_cells.setdefault(col1, []).append((row1, ref, raw_clean))
                            raw_overrides[(row1, col1)] = raw_clean

                elem.clear()
        details["cached_formula_count"] = cached_formulas
    return details


def _safe_polars_column_values(
    series: pl.Series,
    *,
    is_datetime: bool,
    date1904: bool = False,
) -> tuple[list[Any], list[int]]:
    """Safely convert a Polars Date/Datetime column without triggering PyO3 year out-of-range ValueError."""
    if series.dtype not in (pl.Date, pl.Datetime) and not str(series.dtype).startswith("Datetime"):
        return series.to_list(), []

    years = series.dt.year()
    invalid_mask = (years < 1) | (years > 9999)
    bad_indices = [idx for idx, flag in enumerate(invalid_mask.to_list()) if flag]
    if not bad_indices:
        return series.to_list(), []

    # Materialize via the underlying Int64 representation so the Python date ctor never sees year > 9999.
    # Polars physical values are always relative to the Unix epoch (Date: days; Datetime: time_unit ticks),
    # independent of the workbook's 1900/1904 date system (fastexcel already applied that system).
    unit_per_ms = {"ms": 1, "us": 1_000, "ns": 1_000_000}.get(getattr(series.dtype, "time_unit", None) or "ms", 1)
    raw_ints = series.cast(pl.Int64).to_list()
    unix_epoch_date = dt.date(1970, 1, 1)
    unix_epoch_dt = dt.datetime(1970, 1, 1)
    bad_set = set(bad_indices)
    safe_vals: list[Any] = []
    for idx, raw_v in enumerate(raw_ints):
        if raw_v is None:
            safe_vals.append(None)
            continue
        if idx in bad_set:
            safe_vals.append(_serial_from_polars_raw(raw_v / unit_per_ms if is_datetime else raw_v,
                                                     is_datetime=is_datetime, date1904=date1904))
            continue
        try:
            if is_datetime:
                micros = (int(raw_v) * 1000) // unit_per_ms  # exact for ms/us; ns truncated to Python's us precision
                dval = unix_epoch_dt + dt.timedelta(microseconds=micros)
                safe_vals.append(dval if (dval.hour or dval.minute or dval.second or dval.microsecond) else dval.date())
            else:
                safe_vals.append(unix_epoch_date + dt.timedelta(days=int(raw_v)))
        except (OverflowError, ValueError):
            safe_vals.append(_serial_from_polars_raw(raw_v / unit_per_ms if is_datetime else raw_v,
                                                     is_datetime=is_datetime, date1904=date1904))
            bad_set.add(idx)
    return safe_vals, sorted(bad_set)


def _raw_unix_value(series: pl.Series, row0: int, is_datetime: bool) -> float | int | None:
    """Physical Unix-epoch value of one Date/Datetime cell (days, or milliseconds for Datetime)."""
    cache = _RAW_INT_CACHE.get(id(series))
    if cache is None or cache[0] is not series:
        _RAW_INT_CACHE.clear()
        cache = (series, series.cast(pl.Int64).to_list())
        _RAW_INT_CACHE[id(series)] = cache
    raw = cache[1][row0]
    if raw is None or not is_datetime:
        return raw
    unit_per_ms = {"ms": 1, "us": 1_000, "ns": 1_000_000}.get(getattr(series.dtype, "time_unit", None) or "ms", 1)
    return raw / unit_per_ms


_RAW_INT_CACHE: dict[int, tuple[pl.Series, list[Any]]] = {}


def _normalize_overrides(column_overrides: dict[str, str] | None) -> dict[str, str]:
    if not column_overrides:
        return {}
    out: dict[str, str] = {}
    for k, v in column_overrides.items():
        mode = str(v or "auto").strip().lower()
        if mode not in _OVERRIDE_MODES:
            continue
        key_raw = str(k).strip()
        if not key_raw:
            continue
        out[key_raw] = mode
        if not key_raw.startswith("col:"):
            out[normalize(key_raw)] = mode
    return out


def _lookup_override(overrides: dict[str, str], col_name: str, col_idx1: int) -> str:
    if not overrides:
        return "auto"
    # A physical-column key ("col:<n>") wins over header names so repeated headers never share a choice.
    for candidate in (f"col:{col_idx1}", col_name, normalize(col_name), str(col_idx1)):
        if candidate in overrides:
            return overrides[candidate]
    return "auto"


def _raw_number_value(raw: str) -> Any:
    """Exact Python value of a stored OOXML number: int when integral and exactly representable, else float.

    Integers beyond 15 digits stay exact text (a double could not hold them)."""
    txt = raw.strip()
    try:
        f = float(txt)
    except ValueError:
        return raw
    if f.is_integer():
        digits = txt.lstrip("+-").split(".")[0].split("E")[0].split("e")[0]
        if "e" not in txt.lower() and len(digits) > 15:
            return digits if not txt.startswith("-") else "-" + digits
        if abs(f) < 1e15:
            return int(f)
    return f


def _typed_date_from_serial(raw: str, date1904: bool) -> Any:
    try:
        serial = float(raw)
    except ValueError:
        return raw
    if not date1904 and abs(serial - 60.0) < 1e-6:
        return _raw_number_value(raw)  # 1900-02-29 does not exist; keep the stored number
    base = dt.datetime(1904, 1, 1) if date1904 else dt.datetime(1899, 12, 30)
    try:
        value = base + dt.timedelta(days=serial)
    except OverflowError:
        return _raw_number_value(raw)
    if not 1 <= value.year <= 9999:
        return _raw_number_value(raw)
    value = value.replace(microsecond=int(round(value.microsecond / 1000.0)) * 1000 % 1_000_000)
    return value.date() if value.time() == dt.time(0) else value


def _header_looks_like_identifier(header: str) -> bool:
    hn = normalize(header)
    return any(
        tok in hn
        for tok in ("POL", "TC", "VKN", "NO", "KOD", "ID", "MUSTERI", "CUSTOMER", "POLICY", "REF")
    )


def _raw_cell_to_iso_or_date(raw_str: str, date1904: bool) -> Any:
    ok, parsed = parse_date_strict(raw_str)
    if ok and parsed is not None:
        return parsed
    try:
        serial = float(raw_str)
        base = dt.date(1904, 1, 1) if date1904 else dt.date(1899, 12, 30)
        if not date1904 and 0 < serial < 60:
            base = dt.date(1899, 12, 31)
        day_int = int(serial)
        if abs(serial - 60.0) < 1e-6 and not date1904:
            return raw_str
        res = base + dt.timedelta(days=day_int)
        if 1 <= res.year <= 9999:
            return res
    except (OverflowError, ValueError):
        pass
    return raw_str


def read_dataset_df(path: str | Path, sheet_name: str | None = None) -> tuple[pl.DataFrame, str]:
    """Read CSV, Parquet, or Excel (.xlsx/.xlsm/.xlsb via fastexcel) as a Polars DataFrame."""
    p = Path(path)
    ext = p.suffix.lower()
    if ext == ".csv":
        # Identifier fidelity: columns holding leading-zero codes or >=16-digit integers stay text, so
        # schema inference can never turn "000123" into 123 or round a long policy number.
        raw = pl.read_csv(p, infer_schema=False)
        text_cols = {
            c: pl.Utf8 for c in raw.columns
            if raw[c].str.strip_chars().str.contains(r"^(?:0\d+|-?\d{16,})$").any()
        }
        df = pl.read_csv(
            p, infer_schema_length=10000, try_parse_dates=False, ignore_errors=False, schema_overrides=text_cols or None,
        )
        return df, "CSV"
    if ext == ".parquet":
        df = pl.read_parquet(p)
        return df, "Parquet"

    reader = fastexcel.read_excel(p)
    available = list(reader.sheet_names)
    if not available:
        return pl.DataFrame(), sheet_name or "Sheet1"
    if sheet_name is not None and sheet_name != "" and sheet_name not in available:
        raise ValueError(f"Worksheet '{sheet_name}' not found.")
    else:
        chosen = sheet_name if (sheet_name and sheet_name in available) else available[0]
    sheet = reader.load_sheet_by_name(chosen)
    df = sheet.to_polars()
    return df, chosen


def read_dataset_headers(path: str | Path, sheet_name: str | None = None) -> list[str]:
    """Return the reader's sheet column names without materializing data rows."""
    p = Path(path)
    if p.suffix.lower() == ".csv":
        return list(pl.read_csv(p, n_rows=0).columns)
    if p.suffix.lower() == ".parquet":
        return list(pl.read_parquet_schema(p))
    reader = fastexcel.read_excel(p)
    names = reader.sheet_names
    if not names:
        return []
    if sheet_name and sheet_name not in names:
        raise ValueError(f"Worksheet '{sheet_name}' not found.")
    chosen = sheet_name or names[0]
    sheet = reader.load_sheet(chosen, n_rows=0)
    return [column.name for column in sheet.available_columns()]


def df_to_headers_rows(df: pl.DataFrame, limit: int | None = None) -> tuple[list[str], list[list[Any]]]:
    """Materialize Polars DataFrame safely into Python rows (never crashing on out-of-range Date/Datetime)."""
    headers = [str(c) for c in df.columns]
    sliced = df.head(limit) if limit is not None else df
    if sliced.height == 0 or not headers:
        return headers, []

    has_date_col = any(
        dt_t in (pl.Date, pl.Datetime) or str(dt_t).startswith("Datetime")
        for dt_t in sliced.schema.values()
    )
    if not has_date_col:
        return headers, [list(r) for r in sliced.iter_rows()]

    cols_data: list[list[Any]] = []
    for h in headers:
        s = sliced[h]
        is_dt = str(s.dtype).startswith("Datetime")
        if s.dtype == pl.Date or is_dt:
            vals, _ = _safe_polars_column_values(s, is_datetime=is_dt)
            cols_data.append(vals)
        else:
            cols_data.append(s.to_list())

    n_rows = sliced.height
    rows = [[cols_data[c_idx][r_idx] for c_idx in range(len(headers))] for r_idx in range(n_rows)]
    return headers, rows


def read_dataset_bundle(
    path: str | Path,
    sheet_name: str | None = None,
    *,
    role: str = "source",
    column_overrides: dict[str, str] | None = None,
    strict_sheet: bool = False,
) -> DatasetBundle:
    """Safely read workbook/sheet into Python rows, recovering date-formatted IDs & producing smart diagnostics."""
    p = Path(path)
    ext = p.suffix.lower()
    if not p.exists():
        finding = DiagnosticFinding(
            stage="workbook_reading",
            severity="blocking",
            category="missing_file",
            role=role,
            workbook_name=p.name,
            worksheet_name=sheet_name,
            title_key="diag_title_missing_file",
            summary_key="diag_sum_missing_file",
            summary_params={"workbook": p.name, "sheet": sheet_name or "-", "column": "-"},
            recommended_actions=["reload_workbook"],
            technical_detail=f"File not found: {p.name}",
        )
        raise IngestionError(f"Workbook not found: {p.name}", finding)

    if ext in (".csv", ".parquet"):
        try:
            df, chosen = read_dataset_df(p, sheet_name)
        except Exception as exc:
            finding = finding_from_exception("workbook_reading", exc, role=role, workbook_name=p.name, worksheet_name=sheet_name)
            raise IngestionError(str(exc), finding) from exc
        headers, rows = df_to_headers_rows(df)
        return DatasetBundle(df=df, sheet_name=chosen, headers=headers, rows=rows, findings=[], workbook_meta={"format": ext})

    try:
        reader = fastexcel.read_excel(p)
        available = list(reader.sheet_names)
    except Exception as exc:
        finding = finding_from_exception("workbook_reading", exc, role=role, workbook_name=p.name, worksheet_name=sheet_name)
        raise IngestionError(sanitize_diagnostic_text(str(exc)), finding) from exc

    if not available:
        finding = DiagnosticFinding(
            stage="worksheet_discovery",
            severity="blocking",
            category="empty_workbook",
            role=role,
            workbook_name=p.name,
            title_key="diag_title_missing_sheet",
            summary_key="diag_sum_missing_sheet",
            summary_params={"workbook": p.name, "sheet": sheet_name or "-", "column": "-"},
            recommended_actions=["reload_workbook"],
            technical_detail="Workbook contains no readable worksheets.",
        )
        raise IngestionError("Workbook contains no readable worksheets.", finding)

    if sheet_name and sheet_name not in available:
        _ = strict_sheet  # an explicit selection is always strict (never a silent first-sheet fallback)
        finding = DiagnosticFinding(
            stage="worksheet_discovery",
            severity="blocking",
            category="missing_worksheet",
            role=role,
            workbook_name=p.name,
            worksheet_name=sheet_name,
            title_key="diag_title_missing_sheet",
            summary_key="diag_sum_missing_sheet",
            summary_params={"workbook": p.name, "sheet": sheet_name, "column": "-"},
            recommended_actions=["reload_workbook"],
            technical_detail=f"Worksheet '{sheet_name}' not found in {available}",
        )
        raise IngestionError(f"Worksheet '{sheet_name}' not found.", finding)
    chosen = sheet_name or available[0]

    try:
        df = reader.load_sheet_by_name(chosen).to_polars()
    except Exception as exc:
        finding = finding_from_exception("workbook_reading", exc, role=role, workbook_name=p.name, worksheet_name=chosen)
        raise IngestionError(sanitize_diagnostic_text(str(exc)), finding) from exc

    headers = [str(c) for c in df.columns]
    norm_overrides = _normalize_overrides(column_overrides)
    text_cols = {i for i, dtp in enumerate(df.dtypes, 1) if dtp == pl.Utf8 or dtp == pl.String}
    ooxml = _inspect_ooxml_sheet_details(p, chosen, len(headers), text_cols)
    # Typed-cell recovery assumes the reader's frame starts at A1 (the same assumption as the raw overrides).
    typed_cells: dict[tuple[int, int], tuple[str, str]] = (
        ooxml.get("typed_in_text_cols") or {} if (ooxml.get("origin_row") in (None, 1) and ooxml.get("origin_col") in (None, 1)) else {}
    )
    date1904 = bool(ooxml.get("date1904", False))
    findings: list[DiagnosticFinding] = []

    if date1904:
        findings.append(
            DiagnosticFinding(
                stage="workbook_reading",
                severity="warning",
                category="date_1904_system",
                role=role,
                workbook_name=p.name,
                worksheet_name=chosen,
                auto_recovered=True,
                data_modified=False,
                title_key="diag_title_1904",
                summary_key="diag_sum_1904",
                summary_params={"workbook": p.name, "sheet": chosen, "column": "-"},
                recommended_actions=["reload_workbook"],
                technical_detail="Workbook uses Excel 1904 date system.",
            )
        )

    # Check duplicate and unnamed headers (using raw OOXML row-1 headers when present before fastexcel deduplication)
    raw_row1: dict[int, str] = ooxml.get("row1_headers") or {}
    norm_seen: dict[str, int] = {}
    empty_hdr_cols: list[str] = []
    dup_hdr_cols: list[str] = []
    for idx1, h in enumerate(headers, 1):
        raw_h = raw_row1.get(idx1, h) if raw_row1 else h
        hn = normalize(raw_h)
        if not str(raw_h).strip() or h.startswith("__UNNAMED__") or not hn:
            empty_hdr_cols.append(f"{col_index_to_letter(idx1)}1")
        else:
            norm_seen[hn] = norm_seen.get(hn, 0) + 1
            if norm_seen[hn] > 1:
                dup_hdr_cols.append(f"{raw_h} ({col_index_to_letter(idx1)}1)")

    if empty_hdr_cols:
        findings.append(
            DiagnosticFinding(
                stage="schema_inference",
                severity="warning",
                category="empty_header",
                role=role,
                workbook_name=p.name,
                worksheet_name=chosen,
                cell_refs=empty_hdr_cols[:20],
                affected_count=len(empty_hdr_cols),
                title_key="diag_title_irregular_headers",
                summary_key="diag_sum_empty_headers",
                summary_params={"workbook": p.name, "sheet": chosen, "count": len(empty_hdr_cols)},
                recommended_actions=["reload_workbook"],
                technical_detail=f"Empty headers at: {', '.join(empty_hdr_cols[:10])}",
            )
        )

    if dup_hdr_cols:
        findings.append(
            DiagnosticFinding(
                stage="schema_inference",
                severity="auto_resolved",
                auto_recovered=True,
                data_modified=False,
                category="duplicate_header",
                role=role,
                workbook_name=p.name,
                worksheet_name=chosen,
                cell_refs=dup_hdr_cols[:20],
                affected_count=len(dup_hdr_cols),
                title_key="diag_title_irregular_headers",
                summary_key="diag_sum_dup_headers",
                summary_params={"workbook": p.name, "sheet": chosen, "count": len(dup_hdr_cols)},
                recommended_actions=[],
                technical_detail=f"Duplicate headers detected: {', '.join(dup_hdr_cols[:10])}",
            )
        )

    n_rows = df.height
    cols_values: list[list[Any]] = []
    col_letter_cache = {idx1: col_index_to_letter(idx1) for idx1 in range(1, len(headers) + 1)}

    for idx1, h in enumerate(headers, 1):
        series = df[h]
        is_dt = str(series.dtype).startswith("Datetime")
        is_date_col = series.dtype == pl.Date or is_dt
        override = _lookup_override(norm_overrides, h, idx1)
        date_fmt_cells = ooxml["date_formatted_cells"].get(idx1, [])
        large_num_cells = ooxml["large_numeric_cells"].get(idx1, [])
        raw_override_map: dict[tuple[int, int], str] = ooxml["raw_cell_overrides"]
        col_let = col_letter_cache[idx1]

        if is_date_col:
            safe_vals, bad_idx = _safe_polars_column_values(series, is_datetime=is_dt, date1904=date1904)
            # Determine plausible date count (1900..2200) vs abnormal/out-of-range
            plausible_count = 0
            for idx0, v in enumerate(safe_vals):
                if v is None or idx0 in bad_idx:
                    continue
                if isinstance(v, (dt.date, dt.datetime)) and 1900 <= v.year <= 2200:
                    plausible_count += 1

            # Recover exact OOXML numeric string where present for bad cells OR when overriding as numeric/text
            raw_by_row0: dict[int, tuple[str, str, str]] = {}
            for row1, cell_ref, raw_clean, fmt_code in date_fmt_cells:
                r0 = row1 - 2
                if 0 <= r0 < n_rows:
                    raw_by_row0[r0] = (cell_ref, raw_clean, fmt_code)

            if bad_idx or override != "auto":
                is_identifier_col = _header_looks_like_identifier(h)
                # Recover clean numeric strings for bad rows first
                for r0 in bad_idx:
                    if r0 in raw_by_row0:
                        safe_vals[r0] = _raw_number_value(raw_by_row0[r0][1])

                if override == "numeric_id":
                    converted: list[Any] = []
                    for r0, v in enumerate(safe_vals):
                        if r0 in raw_by_row0:
                            converted.append(raw_by_row0[r0][1])
                        elif v is None:
                            converted.append(None)
                        elif isinstance(v, (dt.date, dt.datetime)):
                            # Fallback to Polars raw serial if OOXML raw string absent
                            raw_num = _raw_unix_value(series, r0, is_dt)
                            converted.append(
                                _serial_from_polars_raw(raw_num, is_datetime=is_dt, date1904=date1904)
                                if raw_num is not None
                                else str(v)
                            )
                        else:
                            converted.append(str(v))
                    cols_values.append(converted)
                    findings.append(
                        DiagnosticFinding(
                            stage="data_validation",
                            severity="auto_resolved",
                            category="override_applied_numeric_id",
                            role=role,
                            workbook_name=p.name,
                            worksheet_name=chosen,
                            column_name=h,
                            column_index=idx1,
                            cell_refs=[f"{col_let}{r0 + 2}" for r0 in bad_idx[:20]]
                            or [c[1] for c in date_fmt_cells[:20]],
                            row_indices=[r0 + 2 for r0 in bad_idx[:20]],
                            expected_type="numeric_id",
                            detected_type="excel_date_formatted_numeric",
                            affected_count=max(len(bad_idx), len(converted)),
                            auto_recovered=True,
                            data_modified=False,
                            title_key="diag_title_override_applied",
                            summary_key="diag_sum_override_numeric",
                            summary_params={"workbook": p.name, "sheet": chosen, "column": h, "count": max(len(bad_idx), len(date_fmt_cells))},
                            recommended_actions=["interpret_as_date", "preserve_as_text", "review_cells"],
                            technical_detail=f"Applied operator override numeric_id on column '{h}'.",
                        )
                    )
                    continue

                if override == "text":
                    converted_txt: list[Any] = []
                    for r0, v in enumerate(safe_vals):
                        if r0 in raw_by_row0:
                            converted_txt.append(raw_by_row0[r0][1])
                        elif v is None:
                            converted_txt.append(None)
                        elif isinstance(v, dt.datetime):
                            converted_txt.append(v.strftime("%Y-%m-%d %H:%M:%S"))
                        elif isinstance(v, dt.date):
                            converted_txt.append(v.isoformat())
                        else:
                            converted_txt.append(str(v))
                    cols_values.append(converted_txt)
                    findings.append(
                        DiagnosticFinding(
                            stage="data_validation",
                            severity="auto_resolved",
                            category="override_applied_text",
                            role=role,
                            workbook_name=p.name,
                            worksheet_name=chosen,
                            column_name=h,
                            column_index=idx1,
                            cell_refs=[f"{col_let}{r0 + 2}" for r0 in bad_idx[:20]],
                            row_indices=[r0 + 2 for r0 in bad_idx[:20]],
                            expected_type="text",
                            detected_type="excel_date_formatted_numeric",
                            affected_count=max(len(bad_idx), len(converted_txt)),
                            auto_recovered=True,
                            data_modified=False,
                            title_key="diag_title_override_applied",
                            summary_key="diag_sum_override_text",
                            summary_params={"workbook": p.name, "sheet": chosen, "column": h, "count": max(len(bad_idx), len(date_fmt_cells))},
                            recommended_actions=["use_numeric_id", "interpret_as_date", "review_cells"],
                            technical_detail=f"Applied operator override text on column '{h}'.",
                        )
                    )
                    continue

                if override == "decimal":
                    converted_dec: list[Any] = []
                    invalid_dec_refs: list[str] = []
                    for r0, v in enumerate(safe_vals):
                        raw_str = raw_by_row0[r0][1] if r0 in raw_by_row0 else (None if v is None else str(v))
                        if raw_str is None:
                            converted_dec.append(None)
                            continue
                        ok_d, dec_v = parse_decimal_strict(raw_str)
                        if ok_d and dec_v is not None:
                            converted_dec.append(dec_v)
                        else:
                            converted_dec.append(raw_str)
                            invalid_dec_refs.append(f"{col_let}{r0 + 2}")
                    cols_values.append(converted_dec)
                    if invalid_dec_refs:
                        findings.append(
                            DiagnosticFinding(
                                stage="data_validation",
                                severity="blocking",
                                category="invalid_decimal_values",
                                role=role,
                                workbook_name=p.name,
                                worksheet_name=chosen,
                                column_name=h,
                                column_index=idx1,
                                cell_refs=invalid_dec_refs[:20],
                                affected_count=len(invalid_dec_refs),
                                auto_recovered=False,
                                title_key="diag_title_blocking_type",
                                summary_key="diag_sum_invalid_decimal",
                                summary_params={"workbook": p.name, "sheet": chosen, "column": h, "count": len(invalid_dec_refs)},
                                recommended_actions=["preserve_as_text", "review_cells"],
                            )
                        )
                    continue

                if override == "date":
                    if bad_idx:
                        previews = [
                            {
                                "cell_ref": f"{col_let}{r0 + 2}",
                                "row": str(r0 + 2),
                                "raw_value": raw_by_row0.get(r0, ("", str(safe_vals[r0]), ""))[1],
                                "interpreted_value": str(safe_vals[r0]),
                                "note": "Year out of 1..9999 Excel/Python date range",
                            }
                            for r0 in bad_idx[:15]
                        ]
                        findings.append(
                            DiagnosticFinding(
                                stage="data_validation",
                                severity="blocking",
                                category="out_of_range_date_serial",
                                role=role,
                                workbook_name=p.name,
                                worksheet_name=chosen,
                                column_name=h,
                                column_index=idx1,
                                cell_refs=[f"{col_let}{r0 + 2}" for r0 in bad_idx[:20]],
                                row_indices=[r0 + 2 for r0 in bad_idx[:20]],
                                expected_type="date",
                                detected_type="out_of_range_date_serial",
                                affected_count=len(bad_idx),
                                auto_recovered=False,
                                data_modified=False,
                                title_key="diag_title_out_of_range_date",
                                summary_key="diag_sum_out_of_range_date",
                                summary_params={"workbook": p.name, "sheet": chosen, "column": h, "count": len(bad_idx)},
                                recommended_actions=["use_numeric_id", "preserve_as_text", "review_cells"],
                                sample_preview=previews,
                                technical_detail=f"Out-of-range Excel date serial(s) in strict date column '{h}'.",
                            )
                        )
                    cols_values.append(safe_vals)
                    continue

                # override == "auto" with bad_idx present!
                if bad_idx:
                    previews = [
                        {
                            "cell_ref": f"{col_let}{r0 + 2}",
                            "row": str(r0 + 2),
                            "raw_value": raw_by_row0.get(r0, ("", str(safe_vals[r0]), ""))[1],
                            "interpreted_value": f"Recovered numeric: {safe_vals[r0]}",
                            "note": f"Format: {raw_by_row0.get(r0, ('', '', 'date'))[2]}",
                        }
                        for r0 in bad_idx[:15]
                    ]
                    # Purely out-of-range OR explicit identifier header -> safely recover exact numeric IDs
                    if plausible_count == 0 or is_identifier_col:
                        recovered_col: list[Any] = []
                        for r0, v in enumerate(safe_vals):
                            if r0 in raw_by_row0:
                                recovered_col.append(_raw_number_value(raw_by_row0[r0][1]))
                            elif v is None:
                                recovered_col.append(None)
                            elif isinstance(v, (dt.date, dt.datetime)):
                                raw_num = _raw_unix_value(series, r0, is_dt)
                                recovered_col.append(
                                    _serial_from_polars_raw(raw_num, is_datetime=is_dt, date1904=date1904)
                                    if raw_num is not None
                                    else str(v)
                                )
                            else:
                                recovered_col.append(str(v))
                        cols_values.append(recovered_col)
                        findings.append(
                            DiagnosticFinding(
                                stage="data_validation",
                                severity="auto_resolved",
                                category="date_formatted_numeric",
                                role=role,
                                workbook_name=p.name,
                                worksheet_name=chosen,
                                column_name=h,
                                column_index=idx1,
                                cell_refs=[f"{col_let}{r0 + 2}" for r0 in bad_idx[:20]],
                                row_indices=[r0 + 2 for r0 in bad_idx[:20]],
                                expected_type="numeric_id",
                                detected_type="excel_date_formatted_numeric",
                                affected_count=len(bad_idx),
                                auto_recovered=True,
                                data_modified=False,
                                title_key="diag_title_auto_recovered_id",
                                summary_key="diag_sum_auto_recovered_id",
                                summary_params={
                                    "workbook": p.name,
                                    "sheet": chosen,
                                    "column": h,
                                    "count": len(bad_idx),
                                },
                                recommended_actions=[
                                    "use_numeric_id",
                                    "preserve_as_text",
                                    "interpret_as_date",
                                    "review_cells",
                                ],
                                sample_preview=previews,
                                technical_detail=(
                                    f"Recovered exact numeric values for {len(bad_idx)} Excel date-formatted cell(s) "
                                    f"with out-of-range year in '{chosen}'!{h}."
                                ),
                            )
                        )
                    else:
                        # Mixed valid dates + out-of-range serials -> preserve safely & block until user resolves ambiguity
                        cols_values.append(safe_vals)
                        findings.append(
                            DiagnosticFinding(
                                stage="data_validation",
                                severity="blocking",
                                category="ambiguous_date_column",
                                role=role,
                                workbook_name=p.name,
                                worksheet_name=chosen,
                                column_name=h,
                                column_index=idx1,
                                cell_refs=[f"{col_let}{r0 + 2}" for r0 in bad_idx[:20]],
                                row_indices=[r0 + 2 for r0 in bad_idx[:20]],
                                expected_type="date_or_numeric_id",
                                detected_type="mixed_valid_and_out_of_range_dates",
                                affected_count=len(bad_idx),
                                auto_recovered=False,
                                data_modified=False,
                                title_key="diag_title_ambiguous_date",
                                summary_key="diag_sum_ambiguous_date",
                                summary_params={
                                    "workbook": p.name,
                                    "sheet": chosen,
                                    "column": h,
                                    "count": len(bad_idx),
                                },
                                recommended_actions=[
                                    "use_numeric_id",
                                    "preserve_as_text",
                                    "interpret_as_date",
                                    "review_cells",
                                ],
                                sample_preview=previews,
                                technical_detail=(
                                    f"Mixed column '{h}' contains both valid dates ({plausible_count}) and "
                                    f"out-of-range Excel serials ({len(bad_idx)})."
                                ),
                            )
                        )
                    continue

            cols_values.append(safe_vals)
            continue

        # Non-date Polars column
        vals = series.to_list()
        if typed_cells and idx1 in text_cols and override in ("auto", "decimal", "date"):
            # Numbers, dates and booleans in a column that also holds text were read as strings by the frame
            # reader; restore each cell's real Excel type from the raw sheet (exact stored value, never parsed text).
            for r0 in range(len(vals)):
                tc = typed_cells.get((r0 + 2, idx1))
                if tc is None or not isinstance(vals[r0], str):
                    continue
                kind, raw = tc
                if kind == "b":
                    vals[r0] = raw in ("1", "true")
                elif kind == "d":
                    vals[r0] = _typed_date_from_serial(raw, date1904)
                else:
                    vals[r0] = _raw_number_value(raw)
        # Apply OOXML raw overrides for Excel error tokens and >=16-digit IDs lost by Float64!
        if large_num_cells:
            for row1, _ref, raw_clean in large_num_cells:
                r0 = row1 - 2
                if 0 <= r0 < len(vals):
                    vals[r0] = raw_clean
        for row1, col_e, _ref, err_tok in ooxml["error_cells"]:
            if col_e == idx1:
                r0 = row1 - 2
                if 0 <= r0 < len(vals):
                    vals[r0] = err_tok

        if override == "text":
            vals = [None if v is None else str(v) for v in vals]
        elif override == "numeric_id":
            out_ids: list[Any] = []
            for r0, v in enumerate(vals):
                ov = raw_override_map.get((r0 + 2, idx1))
                if ov is not None:
                    out_ids.append(ov)
                elif isinstance(v, float) and v.is_integer():
                    out_ids.append(str(int(v)))
                elif v is None:
                    out_ids.append(None)
                else:
                    out_ids.append(str(v).strip())
            vals = out_ids
        elif override == "date":
            out_dates: list[Any] = []
            for r0, v in enumerate(vals):
                if v is None:
                    out_dates.append(None)
                elif isinstance(v, (dt.date, dt.datetime)):
                    out_dates.append(v)
                else:
                    out_dates.append(_raw_cell_to_iso_or_date(str(v), date1904))
            vals = out_dates

        cols_values.append(vals)

    # Emit warnings for OOXML errors / uncached formulas / serial 60
    if ooxml["error_cells"]:
        err_refs = [c[2] for c in ooxml["error_cells"][:20]]
        previews = [
            {
                "cell_ref": ref,
                "row": str(r1),
                "raw_value": tok,
                "interpreted_value": tok,
                "note": "Excel error token preserved for validation",
            }
            for r1, _c1, ref, tok in ooxml["error_cells"][:15]
        ]
        findings.append(
            DiagnosticFinding(
                stage="data_validation",
                severity="warning",
                category="excel_error_value",
                role=role,
                workbook_name=p.name,
                worksheet_name=chosen,
                cell_refs=err_refs,
                row_indices=[c[0] for c in ooxml["error_cells"][:20]],
                affected_count=len(ooxml["error_cells"]),
                auto_recovered=True,
                data_modified=False,
                title_key="diag_title_excel_errors",
                summary_key="diag_sum_excel_errors",
                summary_params={"workbook": p.name, "sheet": chosen, "count": len(ooxml["error_cells"])},
                recommended_actions=["review_cells", "reload_workbook"],
                sample_preview=previews,
                technical_detail=f"Excel error tokens preserved: {', '.join(err_refs[:10])}",
            )
        )

    if ooxml["uncached_formulas"]:
        f_refs = [c[2] for c in ooxml["uncached_formulas"][:20]]
        findings.append(
            DiagnosticFinding(
                stage="workbook_reading",
                severity="warning",
                category="formula_without_cached_value",
                role=role,
                workbook_name=p.name,
                worksheet_name=chosen,
                cell_refs=f_refs,
                row_indices=[c[0] for c in ooxml["uncached_formulas"][:20]],
                affected_count=len(ooxml["uncached_formulas"]),
                auto_recovered=False,
                data_modified=False,
                title_key="diag_title_uncached_formulas",
                summary_key="diag_sum_uncached_formulas",
                summary_params={"workbook": p.name, "sheet": chosen, "count": len(ooxml["uncached_formulas"])},
                recommended_actions=["reload_workbook"],
                technical_detail=f"Formula cells missing cached value in workbook: {', '.join(f_refs[:10])}",
            )
        )

    if ooxml["serial60_cells"]:
        s60_refs = [c[2] for c in ooxml["serial60_cells"][:20]]
        findings.append(
            DiagnosticFinding(
                stage="data_validation",
                severity="warning",
                category="invalid_calendar_date",
                role=role,
                workbook_name=p.name,
                worksheet_name=chosen,
                cell_refs=s60_refs,
                row_indices=[c[0] for c in ooxml["serial60_cells"][:20]],
                affected_count=len(ooxml["serial60_cells"]),
                auto_recovered=False,
                data_modified=False,
                title_key="diag_title_serial60",
                summary_key="diag_sum_serial60",
                summary_params={"workbook": p.name, "sheet": chosen, "count": len(ooxml["serial60_cells"])},
                recommended_actions=["review_cells"],
                technical_detail=f"Excel 1900 leap-year serial 60 found at: {', '.join(s60_refs[:10])}",
            )
        )

    _RAW_INT_CACHE.clear()
    rows = [list(r) for r in zip(*cols_values)] if cols_values else [[] for _ in range(n_rows)]
    return DatasetBundle(
        df=df,
        sheet_name=chosen,
        headers=headers,
        rows=rows,
        findings=findings,
        workbook_meta={
            "date1904": date1904,
            "cached_formula_count": ooxml["cached_formula_count"],
            "available_sheets": available,
            # Provenance: Excel row of data row i = header_row + 1 + i; physical column of reader column j
            # = origin_col + j - 1. Unknown (None) for non-OOXML inputs; never guessed.
            "header_row": ooxml.get("origin_row") or 1,
            "origin_col": ooxml.get("origin_col") or 1,
        },
    )


def infer_column_type(values: list[Any]) -> tuple[str, int | None, int, int, int]:
    """Infer contract-compatible DatasetSchema column type and counts from sample values."""
    non_null: list[Any] = []
    null_count = 0
    error_count = 0
    max_len = 0
    max_scale = 0
    for v in values:
        if v is None or (isinstance(v, str) and v.strip() == ""):
            null_count += 1
            continue
        if is_excel_error(v):
            error_count += 1
            max_len = max(max_len, len(str(v)))
            continue
        max_len = max(max_len, len(str(v)))
        non_null.append(v)

    if error_count > 0 and not non_null:
        return "ERROR", None, null_count, error_count, max_len
    if not non_null:
        return "EMPTY", None, null_count, error_count, max_len

    kinds: set[str] = set()
    for v in non_null:
        if isinstance(v, bool):
            kinds.add("BOOLEAN")
        elif isinstance(v, dt.datetime):
            kinds.add("DATETIME")
        elif isinstance(v, dt.date):
            kinds.add("DATE")
        elif isinstance(v, int):
            kinds.add("INTEGER")
        elif isinstance(v, (float, Decimal)):
            kinds.add("DECIMAL")
            d = Decimal(str(v)) if isinstance(v, float) else v
            exp = d.as_tuple().exponent
            if isinstance(exp, int) and exp < 0:
                max_scale = min(8, max(max_scale, -exp))
        else:
            s = str(v).strip()
            ok_d, _ = parse_date_strict(s)
            if ok_d and ("-" in s or "." in s or "/" in s) and not re.fullmatch(r"-?\d+(\.\d+)?", s):
                kinds.add("DATE")
                continue
            ok_n, dec = parse_decimal_strict(s)
            if ok_n and dec is not None:
                if dec == dec.to_integral_value() and "." not in s and "," not in s:
                    kinds.add("INTEGER")
                else:
                    kinds.add("DECIMAL")
                    exp = dec.as_tuple().exponent
                    if isinstance(exp, int) and exp < 0:
                        max_scale = min(8, max(max_scale, -exp))
            else:
                kinds.add("TEXT")

    if kinds == {"INTEGER"}:
        return "INTEGER", 0, null_count, error_count, max_len
    if kinds <= {"INTEGER", "DECIMAL"}:
        return "DECIMAL", max_scale, null_count, error_count, max_len
    if kinds == {"DATE"}:
        return "DATE", None, null_count, error_count, max_len
    if kinds <= {"DATE", "DATETIME"}:
        return "DATETIME" if "DATETIME" in kinds else "DATE", None, null_count, error_count, max_len
    if kinds == {"BOOLEAN"}:
        return "BOOLEAN", None, null_count, error_count, max_len
    if kinds == {"TEXT"}:
        return "TEXT", None, null_count, error_count, max_len
    return "MIXED", None, null_count, error_count, max_len


def _storage_type(values: list[Any]) -> str | None:
    kinds: set[str] = set()
    for v in values:
        if v is None or (isinstance(v, str) and v.strip() == "") or is_excel_error(v):
            continue
        if isinstance(v, bool):
            kinds.add("BOOLEAN")
        elif isinstance(v, dt.datetime):
            kinds.add("DATETIME")
        elif isinstance(v, dt.date):
            kinds.add("DATE")
        elif isinstance(v, int):
            kinds.add("INTEGER")
        elif isinstance(v, (float, Decimal)):
            kinds.add("DECIMAL")
        else:
            kinds.add("TEXT")
    if not kinds:
        return None
    if kinds == {"INTEGER"}:
        return "INTEGER"
    if kinds <= {"INTEGER", "DECIMAL"}:
        return "DECIMAL"
    if kinds <= {"DATE", "DATETIME"}:
        return "DATETIME" if "DATETIME" in kinds else "DATE"
    if len(kinds) == 1:
        return next(iter(kinds))
    return None


def build_workbook_identity(path: str | Path, sheet_name: str, sheet_index: int, headers: list[str]) -> dict[str, Any]:
    p = Path(path).resolve()
    stat = p.stat()
    mtime_utc = dt.datetime.fromtimestamp(stat.st_mtime, tz=dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    return {
        "contract_version": "2.0.0",
        "workbook_guid": str(uuid.uuid4()),
        "canonical_path": str(p),
        "display_name": p.name,
        "storage_class": classify_storage_path(p),
        "file_size_bytes": int(stat.st_size),
        "mtime_utc": mtime_utc,
        "file_sha256": sha256_file(p),
        "is_saved": True,
        "is_read_only": not bool(stat.st_mode & 0o200),
        "sheet_name": sheet_name,
        "sheet_index": max(1, sheet_index),
        "header_row_index": 1,
        "header_canonical_hash": sha256_cjson([bh(h) for h in headers]),
    }


def build_dataset_schema(
    path: str | Path,
    df: pl.DataFrame,
    sheet_name: str,
    sheet_index: int = 1,
    sample_limit: int = 5000,
    mandatory_cols: set[int] | None = None,
    *,
    rows_override: list[list[Any]] | None = None,
) -> dict[str, Any]:
    headers = [str(c) for c in df.columns]
    row_count = int(df.height)
    sample_strategy = "full_scan" if row_count <= sample_limit else "stratified_deterministic"
    if rows_override is not None:
        step = max(1, len(rows_override) // sample_limit) if len(rows_override) > sample_limit else 1
        sampled_rows = rows_override[::step][:sample_limit]
    else:
        sample_df = df if row_count <= sample_limit else df.gather_every(max(1, row_count // sample_limit)).head(sample_limit)
        _, sampled_rows = df_to_headers_rows(sample_df)

    seen_norms: dict[str, int] = {}
    columns: list[dict[str, Any]] = []
    mandatory = mandatory_cols or set()
    for idx1, h in enumerate(headers, 1):
        nh = normalize(h)
        seen_norms[nh] = seen_norms.get(nh, 0) + 1
        vals = [r[idx1 - 1] for r in sampled_rows if (idx1 - 1) < len(r)] if sampled_rows else []
        inferred, scale, null_cnt, err_cnt, max_len = infer_column_type(vals)
        # The declared (expected) type reflects how the cells are actually STORED, so a text cell that looks
        # like a number ("000100") makes the column text, never numeric (K05 compares against this).
        declared = _storage_type(vals)
        columns.append({
            "col_index": idx1,
            "col_letter": col_index_to_letter(idx1),
            "raw_header": h,
            "normalized_header": nh,
            "duplicate_ordinal": seen_norms[nh],
            "inferred_type": inferred,
            "declared_type": declared,
            "is_mandatory": idx1 in mandatory,
            "mandatory_source": "policy_metadata" if idx1 in mandatory else "none",
            "currency_code": None,
            "decimal_scale": scale,
            "null_count": null_cnt,
            "error_count": err_cnt,
            "formula_count": 0,
            "max_text_length": max_len,
        })

    return {
        "contract_version": "2.0.0",
        "schema_version": "2.0.0",
        "workbook_identity": build_workbook_identity(path, sheet_name, sheet_index, headers),
        "row_count_estimate": row_count,
        "column_count": len(headers),
        "sample_strategy": sample_strategy,
        "columns": columns,
    }
