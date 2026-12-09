"""Physical-column references for the mapping UI.

Columns are identified by their 1-based position in the reader's header list (letter + original header),
never by name alone: two columns may legitimately share a header, and a source column must never be
confused with a same-named target column.
"""
from __future__ import annotations

from dataclasses import dataclass
from typing import Any

from ..i18n import t
from ..tx.output_model import col_letter

SOURCE = "source"
TARGET = "target"


def origin_col(state: dict[str, Any], role: str) -> int:
    """1-based Excel column of the reader's column 1 (defaults to A)."""
    raw = state.get(f"{role}_origin_col")
    return raw if isinstance(raw, int) and not isinstance(raw, bool) and raw >= 1 else 1


def letter_of(state: dict[str, Any], role: str, index: int) -> str:
    return col_letter(origin_col(state, role) + int(index) - 1)


def role_headers(state: dict[str, Any], role: str, mappings: list[dict[str, Any]] | None = None) -> list[str]:
    """Header list of a workbook role; reconstructed from the mappings when no inspection is available."""
    headers = [str(h) if h is not None else "" for h in (state.get(f"{role}_headers") or [])]
    if headers:
        return headers
    idx_key, name_key = f"{role}_col_index", f"{role}_header_normalized"
    found: dict[int, str] = {}
    for m in mappings or []:
        idx = m.get(idx_key)
        if isinstance(idx, int) and not isinstance(idx, bool) and idx >= 1:
            found[idx] = str(m.get(name_key) or "")
    return [found.get(i, "") for i in range(1, max(found, default=0) + 1)]


def header_at(headers: list[str], index: int) -> str | None:
    return headers[index - 1] if isinstance(index, int) and 1 <= index <= len(headers) else None


def column_label(state: dict[str, Any], role: str, index: int, headers: list[str], lang: str) -> str:
    """'B · partner', 'C · (blank)' or 'AY · (missing)' for an index outside the known header list."""
    letter = letter_of(state, role, index)
    header = header_at(headers, index)
    if header is None:
        return f"{letter} · {t('map_missing_column', lang)}"
    return f"{letter} · {header.strip() or t('map_blank_header', lang)}"


def column_choices(state: dict[str, Any], role: str, headers: list[str], lang: str) -> list[tuple[int, str]]:
    return [(i, column_label(state, role, i, headers, lang)) for i in range(1, len(headers) + 1)]


@dataclass(frozen=True)
class MappingIssue:
    row: int
    code: str  # map_issue_dup_target | map_issue_target_range | map_issue_source_missing
    side: str  # "source" | "target"
    col_index: Any
    count: int = 0


def _as_index(value: Any) -> int | None:
    return value if isinstance(value, int) and not isinstance(value, bool) and value >= 1 else None


def find_mapping_issues(mappings: list[dict[str, Any]], source_count: int, target_count: int) -> list[MappingIssue]:
    """Structural problems that make a plan unapprovable (K01 blocks these too; this explains why).

    Range checks are skipped when the corresponding header list is unknown (count 0).
    """
    issues: list[MappingIssue] = []
    by_target: dict[int, list[int]] = {}
    for row, m in enumerate(mappings):
        s_idx = _as_index(m.get("source_col_index"))
        t_idx = _as_index(m.get("target_col_index"))
        if source_count and (s_idx is None or s_idx > source_count):
            issues.append(MappingIssue(row, "map_issue_source_missing", SOURCE, m.get("source_col_index"), source_count))
        if t_idx is None or (target_count and t_idx > target_count):
            issues.append(MappingIssue(row, "map_issue_target_range", TARGET, m.get("target_col_index"), target_count))
        if t_idx is not None:
            by_target.setdefault(t_idx, []).append(row)
    for t_idx, rows in by_target.items():
        if len(rows) > 1:
            issues.extend(MappingIssue(row, "map_issue_dup_target", TARGET, t_idx) for row in rows)
    return sorted(issues, key=lambda i: (i.row, i.code))


def issue_text(issue: MappingIssue, state: dict[str, Any], lang: str) -> str:
    idx = _as_index(issue.col_index)
    col = letter_of(state, issue.side, idx) if idx else str(issue.col_index)
    return t(issue.code, lang, col=col, count=issue.count)
