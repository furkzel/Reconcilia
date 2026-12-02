"""Pure-stdlib M14 Filter DSL parser and evaluator matching Excel and Studio semantics."""
from __future__ import annotations

import datetime as dt
import re
from dataclasses import dataclass
from decimal import Decimal
from typing import Any

from .canonical import bh, parse_date_strict, parse_decimal_strict

F_EQ = "EQ"
F_NE = "NE"
F_GT = "GT"
F_GTE = "GTE"
F_LT = "LT"
F_LTE = "LTE"
F_WILDCARD = "WILDCARD"
F_IS_EMPTY = "IS_EMPTY"
F_IS_NOT_EMPTY = "IS_NOT_EMPTY"


@dataclass(frozen=True)
class FilterClause:
    op: str
    raw_operand: str
    num_val: Decimal | None = None
    date_val: dt.date | None = None
    wildcard_re: re.Pattern[str] | None = None


def _compile_wildcard(pattern: str) -> re.Pattern[str]:
    folded = bh(pattern)
    parts = ["^"]
    for ch in folded:
        if ch == "*":
            parts.append(".*")
        elif ch == "?":
            parts.append(".")
        else:
            parts.append(re.escape(ch))
    parts.append("$")
    return re.compile("".join(parts))


def _parse_single_clause(token: str) -> FilterClause:
    t = token.strip()
    upper = bh(t)
    if upper == "BOS":
        return FilterClause(F_IS_EMPTY, t)
    if upper == "DOLU":
        return FilterClause(F_IS_NOT_EMPTY, t)

    if t.startswith("<>"):
        arg = t[2:].strip()
        _, d = parse_decimal_strict(arg)
        _, dt_v = parse_date_strict(arg)
        return FilterClause(F_NE, arg, d, dt_v, _compile_wildcard(arg) if ("*" in arg or "?" in arg) else None)
    if t.startswith(">="):
        arg = t[2:].strip()
        _, d = parse_decimal_strict(arg)
        _, dt_v = parse_date_strict(arg)
        return FilterClause(F_GTE, arg, d, dt_v)
    if t.startswith("<="):
        arg = t[2:].strip()
        _, d = parse_decimal_strict(arg)
        _, dt_v = parse_date_strict(arg)
        return FilterClause(F_LTE, arg, d, dt_v)
    if t.startswith(">"):
        arg = t[1:].strip()
        _, d = parse_decimal_strict(arg)
        _, dt_v = parse_date_strict(arg)
        return FilterClause(F_GT, arg, d, dt_v)
    if t.startswith("<"):
        arg = t[1:].strip()
        _, d = parse_decimal_strict(arg)
        _, dt_v = parse_date_strict(arg)
        return FilterClause(F_LT, arg, d, dt_v)
    if t.startswith("="):
        arg = t[1:].strip()
        _, d = parse_decimal_strict(arg)
        _, dt_v = parse_date_strict(arg)
        return FilterClause(F_EQ, arg, d, dt_v)

    if "*" in t or "?" in t:
        return FilterClause(F_WILDCARD, t, wildcard_re=_compile_wildcard(t))
    _, d = parse_decimal_strict(t)
    _, dt_v = parse_date_strict(t)
    return FilterClause(F_EQ, t, d, dt_v)


def parse_filter_expression(expr: str, known_values: set[str] | None = None) -> list[FilterClause]:
    """Parse M14 filter expression; handles literal commas present in known column values."""
    s = (expr or "").strip()
    if not s:
        return []
    if known_values and "," in s and ";" not in s:
        folded_known = {bh(v.strip()) for v in known_values if v is not None}
        if bh(s) in folded_known:
            return [_parse_single_clause("=" + s)]
    parts = [p.strip() for p in re.split(r"[;,]", s) if p.strip()]
    return [_parse_single_clause(p) for p in parts]


def _clause_matches(cell: Any, clause: FilterClause) -> bool:
    is_blank = cell is None or (isinstance(cell, str) and cell.strip() == "")
    if clause.op == F_IS_EMPTY:
        return is_blank
    if clause.op == F_IS_NOT_EMPTY:
        return not is_blank

    if clause.op in (F_GT, F_GTE, F_LT, F_LTE):
        if is_blank:
            return False
        if clause.num_val is not None:
            ok, c_num = parse_decimal_strict(cell)
            if not ok or c_num is None:
                return False
            if clause.op == F_GT:
                return c_num > clause.num_val
            if clause.op == F_GTE:
                return c_num >= clause.num_val
            if clause.op == F_LT:
                return c_num < clause.num_val
            return c_num <= clause.num_val
        if clause.date_val is not None:
            ok, c_dt = parse_date_strict(cell)
            if not ok or c_dt is None:
                return False
            if clause.op == F_GT:
                return c_dt > clause.date_val
            if clause.op == F_GTE:
                return c_dt >= clause.date_val
            if clause.op == F_LT:
                return c_dt < clause.date_val
            return c_dt <= clause.date_val
        return False

    if clause.op == F_WILDCARD and clause.wildcard_re is not None:
        return bool(clause.wildcard_re.match(bh("" if cell is None else str(cell).strip())))

    # Equality / inequality
    matched = False
    if clause.num_val is not None:
        ok, c_num = parse_decimal_strict(cell)
        if ok and c_num is not None and c_num == clause.num_val:
            matched = True
    if not matched and clause.date_val is not None:
        ok, c_dt = parse_date_strict(cell)
        if ok and c_dt is not None and c_dt == clause.date_val:
            matched = True
    if not matched:
        if clause.wildcard_re is not None:
            matched = bool(clause.wildcard_re.match(bh("" if cell is None else str(cell).strip())))
        else:
            cell_txt = "" if cell is None else str(cell).strip()
            matched = bh(cell_txt) == bh(clause.raw_operand)

    return (not matched) if clause.op == F_NE else matched


def evaluate_filter_expression(cell: Any, clauses: list[FilterClause]) -> bool:
    """Negated clauses (<>) are ANDed; positive clauses are ORed (matching M14_Filtre)."""
    if not clauses:
        return True
    negs = [c for c in clauses if c.op == F_NE]
    pos = [c for c in clauses if c.op != F_NE]
    for c in negs:
        if not _clause_matches(cell, c):
            return False
    if not pos:
        return True
    return any(_clause_matches(cell, c) for c in pos)


def filter_rows(rows: list[dict[str, Any]], filters: dict[str, str]) -> list[dict[str, Any]]:
    if not filters:
        return list(rows)
    compiled: dict[str, list[FilterClause]] = {}
    for col, expr in filters.items():
        if expr and expr.strip():
            known = {str(r.get(col, "")) for r in rows if r.get(col) is not None}
            compiled[col] = parse_filter_expression(expr, known_values=known)
    out = []
    for r in rows:
        if all(evaluate_filter_expression(r.get(col), cl) for col, cl in compiled.items()):
            out.append(r)
    return out
