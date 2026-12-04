"""High-speed offline dataset readers and K17 OOXML safety inspector for Reconcilia Studio."""
from __future__ import annotations

import datetime as dt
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

MAX_OOXML_UNCOMPRESSED_BYTES = 512 * 1024 * 1024  # 512 MiB zip-bomb ceiling
MAX_OOXML_ENTRIES = 5000
MAX_OOXML_COMPRESSION_RATIO = 100.0
_XXE_RE = re.compile(rb"<!(?:DOCTYPE|ENTITY)\b", re.IGNORECASE)


def col_index_to_letter(col_idx: int) -> str:
    n = col_idx
    chars: list[str] = []
    while n > 0:
        n, rem = divmod(n - 1, 26)
        chars.append(chr(65 + rem))
    return "".join(reversed(chars)) or "A"


def classify_storage_path(path: Path) -> str:
    s = str(path)
    low = s.lower()
    if low.startswith(("http://", "https://", "sharepoint://")):
        return "cloud_url"
    if s.startswith("\\\\"):
        return "smb_unc"
    if any(tok in low for tok in ("onedrive", "sharepoint", "dropbox", "google drive", "icloud")):
        return "cloud_synced_local"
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


def list_sheets(path: str | Path) -> list[str]:
    p = Path(path)
    ext = p.suffix.lower()
    if ext == ".csv":
        return ["CSV"]
    if ext == ".parquet":
        return ["Parquet"]
    reader = fastexcel.read_excel(p)
    return list(reader.sheet_names)


def read_dataset_df(path: str | Path, sheet_name: str | None = None) -> tuple[pl.DataFrame, str]:
    """Read CSV, Parquet, or Excel (.xlsx/.xlsm/.xlsb via fastexcel) as a Polars DataFrame."""
    p = Path(path)
    ext = p.suffix.lower()
    if ext == ".csv":
        df = pl.read_csv(p, infer_schema_length=10000, try_parse_dates=False, ignore_errors=False)
        return df, "CSV"
    if ext == ".parquet":
        df = pl.read_parquet(p)
        return df, "Parquet"

    reader = fastexcel.read_excel(p)
    available = list(reader.sheet_names)
    if not available:
        return pl.DataFrame(), sheet_name or "Sheet1"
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
    sheet = reader.load_sheet(sheet_name if sheet_name else names[0], n_rows=0)
    return [column.name for column in sheet.available_columns()]


def df_to_headers_rows(df: pl.DataFrame, limit: int | None = None) -> tuple[list[str], list[list[Any]]]:
    headers = [str(c) for c in df.columns]
    sliced = df.head(limit) if limit is not None else df
    rows = [list(r) for r in sliced.iter_rows()]
    return headers, rows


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
) -> dict[str, Any]:
    headers = [str(c) for c in df.columns]
    row_count = int(df.height)
    sample_strategy = "full_scan" if row_count <= sample_limit else "stratified_deterministic"
    sample_df = df if row_count <= sample_limit else df.gather_every(max(1, row_count // sample_limit)).head(sample_limit)

    seen_norms: dict[str, int] = {}
    columns: list[dict[str, Any]] = []
    mandatory = mandatory_cols or set()
    for idx1, h in enumerate(headers, 1):
        nh = normalize(h)
        seen_norms[nh] = seen_norms.get(nh, 0) + 1
        vals = sample_df[h].to_list() if row_count > 0 else []
        inferred, scale, null_cnt, err_cnt, max_len = infer_column_type(vals)
        declared = inferred if inferred in {"TEXT", "INTEGER", "DECIMAL", "DATE", "DATETIME", "BOOLEAN"} else None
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
