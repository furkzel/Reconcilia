"""Transaction-local working-data corrections (never applied to the source workbook).

A correction replaces one source cell value inside the transfer's in-memory working copy. It is part of the
mapping plan (and therefore of ``plan_hash`` and the approval), records the original value it expects, and
is re-validated against the freshly read source at preflight and under the transfer lock. If the source
cell no longer holds the recorded original, the correction is rejected instead of being applied blindly.

Correction record::

    {"source_row": <Excel row>, "source_col": <1-based reader column>, "original": "<type>:<value>",
     "replacement": {"type": "text"|"number"|"date"|"blank", "value": "<operator text>"}, "reason": "..."}
"""
from __future__ import annotations

import datetime as dt
from decimal import Decimal
from typing import Any

from ..core.canonical import parse_date_strict, parse_decimal_strict

MAX_CORRECTIONS = 5000


def value_token(value: Any) -> str:
    """Stable identity of an original cell value (type-sensitive, so 101 and "101" differ)."""
    if value is None:
        return "none:"
    if isinstance(value, bool):
        return f"bool:{int(value)}"
    if isinstance(value, dt.datetime):
        return f"datetime:{value.isoformat()}"
    if isinstance(value, dt.date):
        return f"date:{value.isoformat()}"
    if isinstance(value, float):
        return f"float:{value!r}"
    return f"{type(value).__name__}:{value}"


def parse_replacement(rep: dict[str, Any]) -> tuple[bool, Any, str]:
    """Validate an operator replacement. Returns (ok, value, reason). Never invents a value."""
    kind = str(rep.get("type") or "").lower()
    raw = rep.get("value")
    text = "" if raw is None else str(raw)
    if kind == "blank":
        return True, None, ""
    if kind == "text":
        return True, text, ""
    if kind == "number":
        ok, dec = parse_decimal_strict(text.strip())
        if not ok or dec is None:
            return False, None, "not_a_number"
        return True, dec, ""
    if kind == "date":
        ok, d = parse_date_strict(text.strip())
        if not ok or d is None:
            return False, None, "not_a_date"
        return True, d, ""
    return False, None, "unknown_type"


def apply_cell_corrections(
    rows: list[list[Any]], header_row: int, corrections: list[dict[str, Any]],
) -> tuple[list[list[Any]], list[dict[str, Any]], list[dict[str, Any]]]:
    """Return (rows with corrections applied, problems, applied evidence). The input list is not mutated."""
    if not corrections:
        return rows, [], []
    out = list(rows)
    problems: list[dict[str, Any]] = []
    applied: list[dict[str, Any]] = []
    if len(corrections) > MAX_CORRECTIONS:
        return rows, [{"code": "TOO_MANY_CORRECTIONS", "count": len(corrections)}], []
    seen: set[tuple[int, int]] = set()
    for c in corrections:
        try:
            excel_row = int(c["source_row"])
            col = int(c["source_col"])
        except (KeyError, TypeError, ValueError):
            problems.append({"code": "MALFORMED_CORRECTION"})
            continue
        r0 = excel_row - header_row - 1
        if (excel_row, col) in seen:
            problems.append({"code": "DUPLICATE_CORRECTION", "source_row": excel_row, "source_col": col})
            continue
        seen.add((excel_row, col))
        if r0 < 0 or r0 >= len(out) or col < 1:
            problems.append({"code": "CORRECTION_OUT_OF_RANGE", "source_row": excel_row, "source_col": col})
            continue
        current_row = out[r0]
        current = current_row[col - 1] if col - 1 < len(current_row) else None
        if value_token(current) != str(c.get("original")):
            problems.append({"code": "CORRECTION_SOURCE_CHANGED", "source_row": excel_row, "source_col": col})
            continue
        ok, value, why = parse_replacement(c.get("replacement") or {})
        if not ok:
            problems.append({"code": "CORRECTION_INVALID", "source_row": excel_row, "source_col": col, "reason": why})
            continue
        new_row = list(current_row) + [None] * max(0, col - len(current_row))
        new_row[col - 1] = value
        out[r0] = new_row
        applied.append({"source_row": excel_row, "source_col": col, "original": c.get("original"),
                        "replacement_type": (c.get("replacement") or {}).get("type"), "reason": str(c.get("reason") or "")[:200]})
    return out, problems, applied


def decimal_from_text(text: str) -> Decimal | None:
    ok, dec = parse_decimal_strict(text)
    return dec if ok else None
