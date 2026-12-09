"""K17 capability model for appending rows to an existing workbook (Preserve & Update).

A workbook-level feature inventory is not the risk of a specific write. This module separates:
  (a) security / protection blocks that must stay hard,
  (b) preservation risks of the selected operation on the selected sheet, and
  (c) ordinary features that the preserving writer keeps byte-for-byte or that the append does not touch.
The preserving writer copies every package member except the target worksheet (and, when required, the
style table, calcChain references and expanded table/filter references) byte-for-byte; ``verify_package``
proves that after the write. Tables and filters that end on the last data row are extended to the new rows;
cases where correct expansion cannot be guaranteed are blocked with a specific reason and a safe alternative.
"""
from __future__ import annotations

import posixpath
import re
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from ..core.readers import inspect_ooxml_safety
from .output_model import col_letter, col_number

_REF_RE = re.compile(r"^\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$")
_TABLE_REF_ATTR_RE = re.compile(rb'(<table\b[^>]*?\bref=")([^"]+)(")')
_AF_REF_ATTR_RE = re.compile(rb'(<autoFilter\b[^>]*?\bref=")([^"]+)(")')
_SHEET_AF_RE = re.compile(rb'<autoFilter\b[^>]*?\bref="([^"]+)"')


@dataclass
class CapabilityItem:
    code: str
    severity: str        # "block" | "adjust" | "info"
    feature: str         # human-readable feature key (i18n: cap_<feature>)
    detail: str = ""
    member: str | None = None

    def to_dict(self) -> dict[str, Any]:
        return {"code": self.code, "severity": self.severity, "feature": self.feature, "detail": self.detail}


@dataclass
class UpdateCapability:
    allowed: bool
    items: list[CapabilityItem] = field(default_factory=list)
    last_row: int = 0
    table_refs: dict[str, tuple[str, str]] = field(default_factory=dict)   # member -> (first col letter+row, last col letter)
    sheet_autofilter: tuple[str, str] | None = None
    filter_db_name: bool = False
    sheet_index: int = 0

    @property
    def blocking(self) -> list[CapabilityItem]:
        return [i for i in self.items if i.severity == "block"]

    def patches_for(self, n_rows: int, zf_path: str | Path | None = None) -> dict[str, bytes]:
        """Replacement bytes for table parts whose reference must grow to cover the appended rows."""
        if not self.table_refs or n_rows <= 0 or zf_path is None:
            return {}
        end_row = self.last_row + n_rows
        out: dict[str, bytes] = {}
        with zipfile.ZipFile(zf_path, "r") as zf:
            for member, (start, last_col) in self.table_refs.items():
                raw = zf.read(member)
                new_ref = f"{start}:{last_col}{end_row}".encode("ascii")
                raw = _TABLE_REF_ATTR_RE.sub(lambda m: m.group(1) + new_ref + m.group(3), raw, count=1)
                raw = _AF_REF_ATTR_RE.sub(lambda m: m.group(1) + new_ref + m.group(3), raw, count=1)
                out[member] = raw
        return out

    def workbook_patch(self, n_rows: int, zf_path: str | Path) -> dict[str, bytes]:
        """Extend the hidden ``_xlnm._FilterDatabase`` name together with the sheet filter range."""
        if not (self.filter_db_name and self.sheet_autofilter and n_rows > 0):
            return {}
        with zipfile.ZipFile(zf_path, "r") as zf:
            wb_xml = zf.read("xl/workbook.xml")
        found = _filter_db_name(wb_xml, self.sheet_index)
        if not found or not found[1]:
            return {}
        elem, (start, end, new_ref_fn) = found[0], found[1]
        new_elem = new_ref_fn(self.last_row + n_rows)
        return {"xl/workbook.xml": wb_xml.replace(elem, new_elem, 1)}

    def sheet_replacements(self, n_rows: int) -> list[tuple[bytes, bytes]]:
        if not self.sheet_autofilter or n_rows <= 0:
            return []
        old_ref, start = self.sheet_autofilter
        last_col = _REF_RE.match(old_ref).group(3) or _REF_RE.match(old_ref).group(1)  # type: ignore[union-attr]
        new_ref = f"{start}:{last_col}{self.last_row + n_rows}"
        return [(f'ref="{old_ref}"'.encode(), f'ref="{new_ref}"'.encode())]

    def summary(self) -> dict[str, Any]:
        return {"allowed": self.allowed, "items": [i.to_dict() for i in self.items], "last_row": self.last_row}


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _rels_path(part: str) -> str:
    d, f = posixpath.split(part)
    return posixpath.join(d, "_rels", f + ".rels")


def _resolve(base_part: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(base_part), target))


def _sheet_part(zf: zipfile.ZipFile, sheet_name: str) -> tuple[str | None, int | None, str]:
    wb = ET.fromstring(zf.read("xl/workbook.xml"))
    rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    rid_map = {e.get("Id"): e.get("Target", "") for e in rels.iter() if _local(e.tag) == "Relationship"}
    idx = -1
    for e in wb.iter():
        if _local(e.tag) == "sheet":
            idx += 1
            if e.get("name") == sheet_name:
                rid = next((v for k, v in e.attrib.items() if _local(k) == "id"), None)
                tgt = rid_map.get(rid or "")
                return (_resolve("xl/workbook.xml", tgt) if tgt else None), idx, e.get("state", "visible") or "visible"
    return None, None, "visible"


def _scan_sheet(zf: zipfile.ZipFile, part: str) -> dict[str, Any]:
    info: dict[str, Any] = {"last_row": 0, "protected": False, "autofilter": None, "query_table": False}
    seq = 0
    with zf.open(part) as fh:
        for _, elem in ET.iterparse(fh, events=("end",)):
            ln = _local(elem.tag)
            if ln == "row":
                r = elem.get("r")
                seq = int(r) if r and r.isdigit() else seq + 1
                info["last_row"] = max(info["last_row"], seq)
                elem.clear()
            elif ln == "sheetProtection":
                if (elem.get("sheet") or "").lower() in ("1", "true"):
                    info["protected"] = True
            elif ln == "autoFilter" and info["autofilter"] is None:
                info["autofilter"] = elem.get("ref")
    return info


def assess_update_capability(path: str | Path, sheet_name: str, target_cols: list[int]) -> UpdateCapability:
    """Evaluate whether appending to *sheet_name* can be done with proven preservation."""
    p = Path(path)
    items: list[CapabilityItem] = []
    safety = inspect_ooxml_safety(p)
    for b in safety.security_blocks:
        items.append(CapabilityItem("K17_SECURITY_BLOCK", "block", "unsafe_package", b))
    if items:
        return UpdateCapability(False, items)
    if p.suffix.lower() not in (".xlsx", ".xlsm"):
        return UpdateCapability(False, [CapabilityItem("K17_FORMAT", "block", "format_not_updatable", p.suffix)])
    cap = UpdateCapability(True)
    with zipfile.ZipFile(p, "r") as zf:
        names = zf.namelist()
        lower = [n.lower() for n in names]
        try:
            part, sheet_index, state = _sheet_part(zf, sheet_name)
        except (KeyError, ET.ParseError) as exc:
            return UpdateCapability(False, [CapabilityItem("K17_MALFORMED_PACKAGE", "block", "malformed_package", type(exc).__name__)])
        cap.sheet_index = sheet_index or 0
        if not part or part not in names:
            return UpdateCapability(False, [CapabilityItem("K17_SHEET_MISSING", "block", "sheet_missing", sheet_name)])
        if any(n.startswith("_xmlsignatures/") for n in lower):
            items.append(CapabilityItem("K17_SIGNED_PACKAGE", "block", "digital_signature",
                                        "Changing a digitally signed workbook would invalidate its signature."))
        if any("activex/" in n for n in lower):
            items.append(CapabilityItem("K17_ACTIVEX", "block", "activex_controls"))
        if any("embeddings/" in n for n in lower):
            items.append(CapabilityItem("K17_EMBEDDED_OBJECTS", "block", "embedded_objects"))
        wb_xml = zf.read("xl/workbook.xml")
        if re.search(rb"<fileSharing\b[^>]*(reservationPassword|hashValue)", wb_xml):
            items.append(CapabilityItem("K17_WRITE_RESERVATION", "block", "write_reservation"))
        sheet = _scan_sheet(zf, part)
        cap.last_row = sheet["last_row"]
        if sheet["protected"]:
            items.append(CapabilityItem("K17_SHEET_PROTECTED", "block", "sheet_protection", sheet_name))
        if state != "visible":
            items.append(CapabilityItem("K17_HIDDEN_SHEET", "info", "hidden_sheet", sheet_name))
        if safety.has_vba:
            items.append(CapabilityItem("K17_VBA_PRESERVED", "info", "vba_macros", "Macros are kept unchanged and never run."))
        for feat, key in (("pivot", "pivot_tables"), ("charts/", "charts"), ("drawings/", "drawings"),
                          ("externallinks/", "external_links"), ("slicers/", "slicers"), ("timelines/", "timelines"),
                          ("comments", "comments"), ("connections.xml", "connections")):
            if any(feat in n for n in lower):
                items.append(CapabilityItem("K17_PRESERVED", "info", key))
        if re.search(rb"<definedName\b", wb_xml):
            items.append(CapabilityItem("K17_PRESERVED", "info", "defined_names", "Named ranges keep their current reference."))
        # Sheet-scoped relationships: tables and query tables on the target sheet.
        rels_part = _rels_path(part)
        sheet_rels = []
        if rels_part in names:
            sheet_rels = [(e.get("Type", ""), e.get("Target", ""), e.get("TargetMode", ""))
                          for e in ET.fromstring(zf.read(rels_part)).iter() if _local(e.tag) == "Relationship"]
        max_col = max(target_cols or [1])
        min_col = min(target_cols or [1])
        for rtype, target, mode in sheet_rels:
            if mode == "External":
                continue
            member = _resolve(part, target)
            if rtype.endswith("/table") and member in names:
                troot = ET.fromstring(zf.read(member))
                ref = troot.get("ref", "")
                m = _REF_RE.match(ref)
                if not m:
                    items.append(CapabilityItem("K17_TABLE_UNREADABLE", "block", "excel_tables", ref, member))
                    continue
                c1, r1, c2, r2 = col_number(m.group(1)), int(m.group(2)), col_number(m.group(3) or m.group(1)), int(m.group(4) or m.group(2))
                touches = r2 >= cap.last_row and not (max_col < c1 or min_col > c2)
                if not touches:
                    items.append(CapabilityItem("K17_TABLE_UNAFFECTED", "info", "excel_tables", ref, member))
                    continue
                if int(troot.get("totalsRowCount", "0") or 0) > 0 or (troot.get("totalsRowShown") == "1" and int(troot.get("totalsRowCount", "0") or 0) > 0):
                    items.append(CapabilityItem("K17_TABLE_TOTALS_ROW", "block", "excel_tables",
                                                f"Table {troot.get('displayName', '')} has a totals row; rows cannot be appended below it.", member))
                    continue
                if any(_local(e.tag) == "calculatedColumnFormula" for e in troot.iter()):
                    items.append(CapabilityItem("K17_TABLE_CALCULATED", "block", "excel_tables",
                                                f"Table {troot.get('displayName', '')} has calculated columns that new rows would not receive.", member))
                    continue
                if min_col < c1 or max_col > c2:
                    items.append(CapabilityItem("K17_TABLE_COLUMNS", "block", "excel_tables",
                                                f"Written columns extend outside table {troot.get('displayName', '')} ({ref}).", member))
                    continue
                cap.table_refs[member] = (f"{m.group(1)}{r1}", m.group(3) or m.group(1))
                items.append(CapabilityItem("K17_TABLE_EXTENDED", "adjust", "excel_tables",
                                            f"Table {troot.get('displayName', '')} will be extended to include the new rows.", member))
            elif rtype.endswith("/queryTable"):
                items.append(CapabilityItem("K17_QUERY_TABLE", "block", "query_tables",
                                            "A refreshable query writes into this sheet; a refresh could overwrite appended rows."))
        af = sheet["autofilter"]
        if af and not cap.table_refs:
            m = _REF_RE.match(af)
            if m and int(m.group(4) or m.group(2)) >= cap.last_row:
                c1, c2 = col_number(m.group(1)), col_number(m.group(3) or m.group(1))
                if min_col < c1 or max_col > c2:
                    items.append(CapabilityItem("K17_FILTER_COLUMNS", "block", "auto_filter",
                                                f"Written columns extend outside the filter range {af}."))
                else:
                    fdb = _filter_db_name(wb_xml, sheet_index or 0)
                    if fdb is not None and not fdb[1]:
                        items.append(CapabilityItem("K17_FILTER_DATABASE", "block", "auto_filter",
                                                    "The filter's workbook name has an unexpected form; reapply the filter after the transfer or write to a new output."))
                        cap.items = items
                        cap.allowed = False
                        return cap
                    cap.filter_db_name = fdb is not None
                    cap.sheet_autofilter = (af, f"{m.group(1)}{m.group(2)}")
                    items.append(CapabilityItem("K17_FILTER_EXTENDED", "adjust", "auto_filter", "The filter range will include the new rows."))
            elif m:
                items.append(CapabilityItem("K17_FILTER_UNAFFECTED", "info", "auto_filter", af))
    cap.items = items
    cap.allowed = not any(i.severity == "block" for i in items)
    return cap


_FDB_RE = re.compile(rb'<definedName\b[^>]*>[^<]*</definedName>')
_FDB_REF_RE = re.compile(rb"^(.*!\$?[A-Z]+\$?\d+:\$?[A-Z]+\$?)(\d+)$")


def _filter_db_name(wb_xml: bytes, sheet_index: int) -> tuple[bytes, Any] | None:
    """Locate the sheet's ``_xlnm._FilterDatabase`` definedName. Returns (element, rewriter|None) or None."""
    for m in _FDB_RE.finditer(wb_xml):
        el = m.group(0)
        if b'name="_xlnm._FilterDatabase"' not in el or f'localSheetId="{sheet_index}"'.encode() not in el:
            continue
        open_end = el.index(b">") + 1
        close_start = el.rindex(b"</definedName>")
        text = el[open_end:close_start]
        rm = _FDB_REF_RE.match(text)
        if not rm:
            return el, None
        head = el[:open_end] + rm.group(1)
        tail = el[close_start:]
        return el, (rm.group(1), rm.group(2), lambda end_row, h=head, t=tail: h + str(end_row).encode() + t)
    return None


def package_digest(path: str | Path) -> dict[str, tuple[int, int]]:
    with zipfile.ZipFile(path, "r") as zf:
        return {i.filename: (i.CRC, i.file_size) for i in zf.infolist()}


def verify_package(before: dict[str, tuple[int, int]], after_path: str | Path, changed: list[str]) -> list[str]:
    """Return members that changed or disappeared although the writer did not declare them as changed."""
    after = package_digest(after_path)
    allowed = set(changed)
    problems = [n for n, d in before.items() if n not in allowed and after.get(n) != d]
    problems += [n for n in after if n not in before and n not in allowed]
    return sorted(problems)
