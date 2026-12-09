"""Qt-free Resolution Center model: one grouped, de-duplicated issue list from control findings and diagnostics.

The list is derived only from evidence the engine already produced (preflight results, capability items and
ingestion diagnostics). It never invents coordinates: a location is shown only when the evidence carries it,
otherwise the operator sees "location unavailable". Passing and not-applicable controls are kept apart for the
collapsed Details section.
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from ..core.controls import CONTROL_CATALOG_NAMES
from ..i18n import t
from .column_refs import SOURCE, TARGET, column_label, role_headers

SEV_CORRECTION = "correction"
SEV_REVIEW = "review"
SEV_CANNOT = "cannot"
SEVERITY_LABEL_KEYS = {
    SEV_CORRECTION: "op_state_needs_correction", SEV_REVIEW: "op_state_review_needed",
    SEV_CANNOT: "op_state_cannot_safely_transfer",
}
_SEV_RANK = {SEV_CANNOT: 0, SEV_CORRECTION: 1, SEV_REVIEW: 2}

CATEGORY_ORDER = ("data", "mapping", "output", "workbook", "checks", "system")

FRENCH_CONTROL_NAMES = (
    "Classeur et correspondances", "Détection des transferts en double", "Dernière ligne et séparation du pied",
    "Complétude des colonnes obligatoires", "Types et compatibilité des constantes", "Conservation des codes longs",
    "Rapprochement des lignes et montants", "Chronologie de survenance et déclaration", "Unicité de la clé composite",
    "Bornes de période et d’horizon", "Plausibilité actuarielle (Z/Benford)", "Dérive du schéma et des ventilations",
    "Rapprochement stratifié", "Provenance de la source et du plan", "Alignement des enregistrements",
    "Préparation de la transaction et manifeste", "Objets OOXML et sécurité", "Cohérence des devises ISO 4217",
    "Intégrité de la lecture décimale exacte", "Intégrité référentielle", "Sécurité des formules et des liens",
    "Chargement incrémentiel ou photographie", "Chronologie actuarielle étendue", "Vérification SHA-256 par ligne",
    "Couverture de l’horizon d’observation", "Verrou et classe de stockage", "Capacité et limite de lignes",
    "Bornes de la politique", "Intégrité de l’audit et de la récupération", "Persistance de l’écriture",
)

# Controls whose own failure means the transfer is unsafe regardless of what the operator edits.
_CANNOT_CONTROLS = frozenset({"K02", "K14", "K16", "K17", "K21", "K24", "K26", "K27", "K28", "K29", "K30"})
_SOURCE_COL_CONTROLS = frozenset({"K06", "K07", "K10", "K19", "K20", "K21"})
_TARGET_COL_CONTROLS = frozenset({"K04", "K05"})

_DIAG_DATA_CATEGORIES = frozenset({
    "invalid_decimal_values", "ambiguous_date_column", "out_of_range_date_serial", "invalid_calendar_date",
    "excel_error_value", "formula_without_cached_value",
})
_DIAG_MAPPING_CATEGORIES = frozenset({"duplicate_header", "empty_header"})
_DIAG_WORKBOOK_CATEGORIES = frozenset({"missing_file", "missing_worksheet", "workbook_unreadable", "empty_workbook"})

BLOCK_CAPABILITY_FEATURES = (
    "excel_tables", "auto_filter", "sheet_protection", "digital_signature", "activex_controls", "embedded_objects",
    "write_reservation", "query_tables", "unsafe_package", "malformed_package", "sheet_missing", "format_not_updatable",
)
ALL_CAPABILITY_FEATURES = BLOCK_CAPABILITY_FEATURES + (
    "charts", "drawings", "pivot_tables", "defined_names", "external_links", "vba_macros", "comments",
    "connections", "slicers", "timelines", "hidden_sheet",
)

# Priority of the issue kind that supplies the text/primary action when evidence is merged (lower wins).
_KIND_PRIORITY = {
    "diagnostic": 0, "type_conflict": 1, "not_representable": 2, "text_as_type": 2, "invalid_amount": 3,
    "unprotected_id": 4,
}

DIAG_ACTION_LABEL_KEYS = {
    "use_numeric_id": "diag_act_numeric_id", "preserve_as_text": "diag_act_text", "interpret_as_date": "diag_act_date",
    "review_cells": "diag_act_review_cells", "reload_workbook": "diag_act_reload",
}
ACTION_LABEL_KEYS = {
    "interpret": "res_act_interpret", "correct_cells": "res_act_correct", "new_output": "res_act_new_output",
    "write_new_output": "res_act_write_new", "open_mapping": "res_act_open_mapping",
    "choose_amount": "res_act_choose_amount", "remove_corrections": "res_act_remove_corrections",
    "text_as_decimal": "res_act_as_decimal", "text_as_date": "res_act_as_date", "keep_text": "res_act_keep_text",
    **DIAG_ACTION_LABEL_KEYS,
}
# Interpretation chosen by each "text stored where a number/date is expected" action (K05 text-as-type warning).
TEXT_AS_ACTION_MODES = {"text_as_decimal": "decimal", "text_as_date": "date", "keep_text": "text"}


def control_name(cid: str, lang: str) -> str:
    if lang == "fr":
        return FRENCH_CONTROL_NAMES[int(cid[1:]) - 1]
    return CONTROL_CATALOG_NAMES.get(cid, (cid, cid))[0 if lang == "tr" else 1]


def action_label(action_id: str, lang: str) -> str:
    return t(ACTION_LABEL_KEYS.get(action_id, "res_act_open_mapping"), lang)


# --------------------------------------------------------------------------- localized control findings

# code -> (message key, regex over the engine's English technical message that supplies the placeholders).
# The engine text stays available as technical detail (tooltip / details); operators read the localized sentence.
_FINDING_SPECS: dict[str, tuple[str, str | None]] = {
    "K11_LARGE_CLAIM": ("res_fnd_k11_large", r"Amount (?P<amount>\S+) >= (?P<threshold>\S+?)\.?$"),
    "K11_BENFORD_MAD": ("res_fnd_k11_benford", r"MAD (?P<value>\S+) > (?P<threshold>\S+?)\.?$"),
    "K11_Z_ANOMALY": ("res_fnd_k11_z", r"z-score (?P<value>\S+) > (?P<threshold>\S+?)\.?$"),
    "K06_UNPROTECTED_ID": ("res_fnd_k06_id", None),
    "K06_NUMERIC_LONG_ID": ("res_fnd_k06_long", None),
    "K09_KEY_COLLISION": ("res_fnd_k09_collision", None),
    "K09_BLANK_KEY": ("res_fnd_k09_blank", None),
    "K09_EXACT_DUP_ROW": ("res_fnd_k09_dup", None),
    "K18_INVALID_CURRENCY": ("res_fnd_k18_invalid", r"code (?P<code>.+?)\.?$"),
    "K18_MIXED_CURRENCIES": ("res_fnd_k18_mixed", r"\[(?P<currencies>.*)\]"),
    "K19_PARSE_FAILURE": ("res_fnd_k19_parse", None),
    "K19_FORBIDDEN_AMOUNT_TYPE": ("res_fnd_k19_type", None),
    "K10_OUT_OF_BOUNDS": ("res_fnd_k10_bounds", r"Date (?P<date>\S+) outside \[(?P<low>[^,\]]+), (?P<high>[^\]]+)\]"),
    "K08_REPORT_BEFORE_LOSS": ("res_fnd_k08_report", r"Report date (?P<report>\S+) < loss date (?P<loss>\S+?)\.?$"),
    "K04_BLANK_MANDATORY": ("res_fnd_k04_blank", r"^(?P<blanks>\d+) blank"),
    "K05_TEXT_AS_NUMBER": ("res_fnd_k05_text_number", r"^(?P<count>\d+) "),
    "K05_TEXT_AS_DATE": ("res_fnd_k05_text_date", r"^(?P<count>\d+) "),
    "K05_TYPE_DECIMAL": ("res_fnd_k05_type_decimal", r"^(?P<count>\d+) "),
    "K05_TYPE_DATE": ("res_fnd_k05_type_date", r"^(?P<count>\d+) "),
}


def localize_finding(finding: dict[str, Any], lang: str, count: int = 1) -> str | None:
    """Operator-language sentence for a known control finding code, or None when the code has no template."""
    spec = _FINDING_SPECS.get(str(finding.get("code")))
    if spec is None:
        return None
    key, pattern = spec
    params: dict[str, Any] = {"count": count, "blanks": count}
    for name in ("amount", "threshold", "value", "code", "currencies", "date", "low", "high", "report", "loss"):
        params[name] = "—"
    match = re.search(pattern, str(finding.get("message") or "")) if pattern else None
    found = {k: v for k, v in (match.groupdict() if match else {}).items() if v is not None}
    for name, value in found.items():
        params[name] = int(value) if name in ("count", "blanks") else value.replace("'", "").replace('"', "")
    try:
        return t(key, lang, **params)
    except (KeyError, IndexError, ValueError):  # never fail rendering on an unexpected template/message pairing
        return None


def localize_findings(findings: list[dict[str, Any]], lang: str) -> str:
    """One localized line per finding code (counts aggregated); falls back to the engine text for unknown codes."""
    groups: dict[str, list[dict[str, Any]]] = {}
    for f in findings:
        groups.setdefault(str(f.get("code")), []).append(f)
    lines = []
    for items in groups.values():
        text = localize_finding(items[0], lang, count=len(items))
        lines.append(text if text else str(items[0].get("message") or ""))
    return "\n".join(line for line in lines if line)


# --------------------------------------------------------------------------- output file names

def unique_output_path(path: str | Path, exists: Any = None) -> Path:
    """A non-existing ``.xlsx`` path next to ``path`` (``name_2.xlsx``, ``name_3.xlsx`` ...). Never overwrites."""
    check = exists or (lambda p: Path(p).exists())
    p = Path(path)
    suffix = p.suffix if p.suffix.lower() == ".xlsx" else ".xlsx"
    stem = p.stem if p.suffix else p.name
    candidate = p.with_name(stem + suffix)
    if not check(candidate) and candidate == p:
        return p
    match = re.match(r"^(.*)_(\d+)$", stem)
    base, n = (match.group(1), int(match.group(2)) + 1) if match else (stem, 2)
    while True:
        candidate = p.with_name(f"{base}_{n}{suffix}")
        if not check(candidate):
            return candidate
        n += 1


# --------------------------------------------------------------------------- model

@dataclass
class Issue:
    key: str
    kind: str
    severity: str
    category: str
    role: str                     # "source" | "target" | ""
    column: int | None            # 1-based reader column of ``role``
    column_label: str
    title: str
    body: str
    location: str
    count: int = 0
    rows: list[int] = field(default_factory=list)
    controls: list[str] = field(default_factory=list)
    codes: list[str] = field(default_factory=list)
    action: str | None = None
    actions: list[str] = field(default_factory=list)
    payload: dict[str, Any] = field(default_factory=dict)
    finding: dict[str, Any] | None = None
    detail: str = ""

    @property
    def all_actions(self) -> list[str]:
        return ([self.action] if self.action else []) + list(self.actions)


@dataclass
class Resolution:
    issues: list[Issue] = field(default_factory=list)
    detail_rows: list[list[Any]] = field(default_factory=list)   # [id, name, status, detail, evidence]
    passed: int = 0
    not_applicable: int = 0
    auto_handled: int = 0


def _col_int(value: Any) -> int | None:
    try:
        n = int(str(value))
    except (TypeError, ValueError):
        return None
    return n if n >= 1 else None


def _fmt_rows(rows: list[int], lang: str, limit: int = 5) -> str:
    uniq = sorted({int(r) for r in rows if isinstance(r, int) and r >= 1})
    if not uniq:
        return ""
    head = ", ".join(str(r) for r in uniq[:limit])
    more = f" ({t('res_loc_more', lang, count=len(uniq) - limit)})" if len(uniq) > limit else ""
    return t("res_loc_rows", lang, rows=head + more)


class _Builder:
    def __init__(self, result: dict[str, Any] | None, state: dict[str, Any], lang: str) -> None:
        self.result = result or {}
        self.state = state
        self.lang = lang
        self.tx = self.result.get("transaction") or {}
        self.mappings = (self.tx.get("plan") or {}).get("column_mappings") or state.get("mappings") or []
        self.issues: dict[str, Issue] = {}

    # ---- helpers
    def sheet_of(self, role: str) -> str | None:
        if role == TARGET:
            return self.tx.get("target_sheet") or self.state.get("target_sheet")
        return self.tx.get("source_sheet") or self.state.get("source_sheet")

    def col_label(self, role: str, index: int | None) -> str:
        if not index:
            return ""
        headers = role_headers(self.state, role, self.mappings)
        return column_label(self.state, role, index, headers, self.lang)

    def location(self, role: str, index: int | None, rows: list[int], rows_hint: str = "") -> str:
        parts: list[str] = []
        sheet = self.sheet_of(role) if role else None
        if sheet:
            parts.append(t("res_loc_sheet", self.lang, sheet=sheet))
        if index:
            parts.append(t("res_loc_column", self.lang, column=self.col_label(role, index)))
        rows_txt = _fmt_rows(rows, self.lang)
        if index or sheet:
            parts.append(rows_txt or rows_hint or t("res_loc_rows_unavailable", self.lang))
        elif rows_txt:
            parts.append(rows_txt)
        return " · ".join(parts) if parts else t("res_loc_unavailable", self.lang)

    def add(self, issue: Issue) -> None:
        existing = self.issues.get(issue.key)
        if existing is None:
            self.issues[issue.key] = issue
            return
        self.issues[issue.key] = _merge(existing, issue)

    def make(self, key: str, kind: str, severity: str, category: str, title_key: str, body_key: str, *, role: str = "",
             column: int | None = None, count: int = 0, rows: list[int] | None = None, controls: list[str] | None = None,
             codes: list[str] | None = None, action: str | None = None, actions: list[str] | None = None,
             payload: dict[str, Any] | None = None, detail: str = "", rows_hint: str = "", **params: Any) -> Issue:
        rows = sorted({int(r) for r in rows or [] if isinstance(r, int) and r >= 1})
        label = self.col_label(role, column)
        fmt = {"count": count, "column": label or "—", "sheet": self.sheet_of(role) or "—", **params}
        return Issue(
            key=key, kind=kind, severity=severity, category=category, role=role, column=column, column_label=label,
            title=t(title_key, self.lang, **fmt), body=t(body_key, self.lang, **fmt),
            location=self.location(role, column, rows, rows_hint), count=count, rows=rows,
            controls=list(controls or []), codes=list(codes or []), action=action, actions=list(actions or []),
            payload={**(payload or {}), "rows_hint": rows_hint}, detail=detail,
        )

    # ---- controls
    def add_control(self, res: dict[str, Any]) -> None:
        cid = res["control_id"]
        findings = list(res.get("findings") or [])
        status = res["status"]
        handler = getattr(self, f"_c_{cid.lower()}", None)
        handled = handler(res, findings, status) if handler else False
        if not handled:
            self._generic(cid, findings, status)

    def _sev(self, status: str, fixable: bool = True) -> str:
        if status in ("BLOCK", "ERROR"):
            return SEV_CORRECTION if fixable else SEV_CANNOT
        return SEV_REVIEW

    def _generic(self, cid: str, findings: list[dict[str, Any]], status: str) -> None:
        groups: dict[Any, list[dict[str, Any]]] = {}
        for f in findings or [{"code": cid, "message": "", "row_ref": None, "col_ref": None}]:
            groups.setdefault((f.get("code"), f.get("col_ref")), []).append(f)
        for (code, col_ref), items in groups.items():
            role = SOURCE if cid in _SOURCE_COL_CONTROLS else TARGET if cid in _TARGET_COL_CONTROLS else ""
            column = _col_int(col_ref) if role else None
            if column is None:
                role = ""
            message = str(items[0].get("message") or "")
            issue = self.make(
                f"chk:{cid}:{code}:{role}:{column}", "generic", self._sev(status, cid not in _CANNOT_CONTROLS),
                "checks", "res_generic_title", "res_generic_body", role=role, column=column, count=len(items),
                controls=[cid], codes=[str(code)], detail=message, message=message or "—", name=control_name(cid, self.lang),
            )
            issue.title = control_name(cid, self.lang)
            localized = localize_finding(items[0], self.lang, count=len(items))
            if localized:
                issue.body = localized  # the engine's English text stays only as technical detail (tooltip)
            self.add(issue)

    def _c_k01(self, res: dict[str, Any], findings: list[dict[str, Any]], status: str) -> bool:
        spec = {
            "K01_TARGET_EXISTS": ("target_exists", "output", "res_target_exists_t", "res_target_exists_b", "new_output"),
            "K01_OUTPUT_PLAN": ("output_plan", "mapping", "res_output_plan_t", "res_output_plan_b", "open_mapping"),
            "K01_UNAPPROVED_SUGGESTIONS": ("unapproved", "mapping", "res_unapproved_t", "res_unapproved_b", "open_mapping"),
            "K01_MISSING_MAPPING": ("missing_mapping", "mapping", "res_missing_map_t", "res_missing_map_b", "open_mapping"),
        }
        for f in findings:
            code = str(f.get("code"))
            if code not in spec:
                self._generic("K01", [f], status)
                continue
            kind, cat, tk, bk, act = spec[code]
            self.add(self.make(
                f"{kind}", kind, self._sev(status), cat, tk, bk, controls=["K01"], codes=[code], action=act,
                count=1, detail=str(f.get("message") or ""),
            ))
        return True

    def _c_k04(self, res: dict[str, Any], findings: list[dict[str, Any]], status: str) -> bool:
        for f in findings:
            col = _col_int(f.get("col_ref"))
            self.add(self.make(
                f"mandatory:{col}:{f.get('code')}", "mandatory", self._sev(status), "mapping", "res_mandatory_t",
                "res_mandatory_b", role=TARGET, column=col, count=1, controls=["K04"],
                codes=[str(f.get("code"))], action="open_mapping", detail=str(f.get("message") or ""),
            ))
        return True

    def _c_k05(self, res: dict[str, Any], findings: list[dict[str, Any]], status: str) -> bool:
        columns = (res.get("metrics") or {}).get("columns") or {}
        total_repr = int((res.get("metrics") or {}).get("not_representable_count") or 0)
        repr_groups: dict[tuple[str, int | None], list[dict[str, Any]]] = {}
        for f in findings:
            code = str(f.get("code"))
            if code in ("K05_TYPE_DECIMAL", "K05_TYPE_DATE"):
                info = columns.get(str(f.get("col_ref"))) or {}
                src = _col_int(info.get("source_col"))
                rows = [int(r) for r in info.get("rows") or [] if isinstance(r, int)]
                expected = info.get("expected") or ("DECIMAL" if code.endswith("DECIMAL") else "DATE")
                other = "decimal" if expected == "DECIMAL" else "date"
                self.add(self.make(
                    f"data:source:{src}" if src else f"k05:{f.get('col_ref')}", "type_conflict", self._sev(status),
                    "data", "res_type_dec_t" if expected == "DECIMAL" else "res_type_date_t",
                    "res_type_dec_b" if expected == "DECIMAL" else "res_type_date_b",
                    role=SOURCE if src else TARGET, column=src or _col_int(f.get("col_ref")),
                    count=int(info.get("count") or 1), rows=rows, controls=["K05"], codes=[code],
                    action="interpret" if src else None, actions=["correct_cells"] if src else [],
                    payload={"source_col": src, "options": ["text", other], "preselect": None, "expected": expected,
                             "rows": rows, "samples": [f.get("sample_value")] if f.get("sample_value") else []},
                    detail=str(f.get("message") or ""),
                ))
            elif code in ("K05_TEXT_AS_NUMBER", "K05_TEXT_AS_DATE"):
                info = columns.get(str(f.get("col_ref"))) or {}
                src = _col_int(info.get("source_col"))
                if not src:
                    self._generic("K05", [f], status)
                    continue
                number = code.endswith("NUMBER")
                rows = [int(r) for r in info.get("text_rows") or [] if isinstance(r, int)]
                self.add(self.make(
                    f"data:source:{src}", "text_as_type", SEV_REVIEW, "data",
                    "res_text_as_num_t" if number else "res_text_as_date_t",
                    "res_text_as_num_b" if number else "res_text_as_date_b",
                    role=SOURCE, column=src, count=int(info.get("text_count") or 1), rows=rows, controls=["K05"],
                    codes=[code], action="text_as_decimal" if number else "text_as_date", actions=["keep_text"],
                    payload={"source_col": src, "expected": "DECIMAL" if number else "DATE", "rows": rows, "samples": []},
                    detail=str(f.get("message") or ""),
                ))
            elif code.startswith("K05_NOT_REPRESENTABLE_"):
                src = _col_int(f.get("col_ref"))
                repr_groups.setdefault((code, src), []).append(f)
            elif code.startswith("K05_CORRECTION_"):
                self.add(self.make(
                    "correction_stale", "correction_stale", SEV_CORRECTION, "data", "res_corr_stale_t", "res_corr_stale_b",
                    count=1, rows=[f["row_ref"]] if isinstance(f.get("row_ref"), int) else [], controls=["K05"],
                    codes=[code], action="remove_corrections",
                    role=SOURCE if f.get("col_ref") else "", column=_col_int(f.get("col_ref")),
                    detail=str(f.get("message") or ""),
                ))
            else:
                self._generic("K05", [f], status)
        for (code, src), items in repr_groups.items():
            rows = [f["row_ref"] for f in items if isinstance(f.get("row_ref"), int)]
            count = max(len(items), total_repr) if len(repr_groups) == 1 else len(items)
            precision = code.endswith("NUMBER_PRECISION")
            self.add(self.make(
                f"data:source:{src}" if src else f"k05repr:{code}", "not_representable", self._sev(status), "data",
                "res_repr_prec_t" if precision else "res_repr_other_t",
                "res_repr_prec_b" if precision else "res_repr_other_b",
                role=SOURCE if src else "", column=src, count=count, rows=rows, controls=["K05"], codes=[code],
                action="interpret" if precision else "correct_cells", actions=["correct_cells"] if precision else [],
                payload={"source_col": src, "options": ["text"], "preselect": "text", "rows": sorted(set(rows)),
                         "samples": [f.get("sample_value") for f in items if f.get("sample_value")][:10]},
                detail=str(items[0].get("message") or ""),
            ))
        return True

    def _c_k06(self, res: dict[str, Any], findings: list[dict[str, Any]], status: str) -> bool:
        groups: dict[int | None, list[dict[str, Any]]] = {}
        for f in findings:
            groups.setdefault(_col_int(f.get("col_ref")), []).append(f)
        for col, items in groups.items():
            self.add(self.make(
                f"data:source:{col}" if col else "k06", "unprotected_id", SEV_REVIEW, "data", "res_id_t", "res_id_b",
                role=SOURCE if col else "", column=col, count=len(items), controls=["K06"],
                codes=sorted({str(f.get("code")) for f in items}), action="interpret" if col else None,
                payload={"source_col": col, "options": ["text"], "preselect": "text", "rows": [],
                         "samples": [f.get("sample_value") for f in items if f.get("sample_value")][:10]},
                detail=str(items[0].get("message") or ""),
            ))
        return True

    def _amount_group(self, cid: str, findings: list[dict[str, Any]], status: str) -> None:
        groups: dict[int | None, list[dict[str, Any]]] = {}
        for f in findings:
            groups.setdefault(_col_int(f.get("col_ref")), []).append(f)
        for col, items in groups.items():
            self.add(self.make(
                f"data:source:{col}" if col else f"amt:{cid}", "invalid_amount", self._sev(status), "data",
                "res_amount_t", "res_amount_b", role=SOURCE if col else "", column=col, count=len(items),
                controls=[cid], codes=sorted({str(f.get("code")) for f in items}),
                action="correct_cells" if col else "choose_amount",
                payload={"source_col": col, "scan": "decimal", "rows": [],
                         "samples": [f.get("sample_value") for f in items if f.get("sample_value")][:10]},
                detail=str(items[0].get("message") or ""), rows_hint=t("res_loc_rows_review", self.lang),
            ))

    def _c_k07(self, res: dict[str, Any], findings: list[dict[str, Any]], status: str) -> bool:
        invalid = [f for f in findings if f.get("code") == "K07_INVALID_AMOUNT"]
        unmapped = [f for f in findings if f.get("code") == "K07_ROLE_UNMAPPED"]
        rest = [f for f in findings if f not in invalid and f not in unmapped]
        if invalid:
            self._amount_group("K07", invalid, status)
        if unmapped:
            self.add(self.make(
                "role_unmapped", "role_unmapped", self._sev(status), "mapping", "res_role_unmapped_t", "res_role_unmapped_b",
                count=len(unmapped), controls=["K07"], codes=["K07_ROLE_UNMAPPED"], action="choose_amount",
                actions=["open_mapping"], detail=str(unmapped[0].get("message") or ""),
            ))
        for f in rest:
            self._generic("K07", [f], status)
        return True

    def _c_k19(self, res: dict[str, Any], findings: list[dict[str, Any]], status: str) -> bool:
        self._amount_group("K19", findings, status)
        return True

    def _c_k03(self, res: dict[str, Any], findings: list[dict[str, Any]], status: str) -> bool:
        for f in findings:
            code = str(f.get("code"))
            if code == "K03_ZERO_ROWS":
                self.add(self.make("zero_rows", "zero_rows", self._sev(status), "checks", "res_zero_rows_t", "res_zero_rows_b",
                                   controls=["K03"], codes=[code], action="open_mapping", count=1))
            elif code == "K03_TAIL_EXCLUDED":
                n = int((res.get("metrics") or {}).get("excluded_tail_rows") or 0)
                self.add(self.make("tail", "tail", SEV_REVIEW, "checks", "res_tail_t", "res_tail_b", controls=["K03"],
                                   codes=[code], count=n, role=SOURCE, detail=str(f.get("message") or "")))
            else:
                self._generic("K03", [f], status)
        return True

    def _c_k02(self, res: dict[str, Any], findings: list[dict[str, Any]], status: str) -> bool:
        for f in findings:
            self.add(self.make("dup_content", "dup_content", self._sev(status, False), "output", "res_dup_content_t",
                               "res_dup_content_b", controls=["K02"], codes=[str(f.get("code"))], count=1,
                               detail=str(f.get("message") or "")))
        return True

    def _c_k17(self, res: dict[str, Any], findings: list[dict[str, Any]], status: str) -> bool:
        if status not in ("BLOCK", "ERROR"):
            return False
        items = [i for i in ((self.tx.get("capability") or {}).get("items") or []) if i.get("severity") == "block"]
        if not items:
            metric_items = [i for i in ((res.get("metrics") or {}).get("capability") or []) if i.get("severity") == "block"]
            items = metric_items
        if not items:
            return False
        grouped: dict[str, list[dict[str, Any]]] = {}
        for item in items:
            grouped.setdefault(str(item.get("feature")), []).append(item)
        for feature, rows in grouped.items():
            name = t(f"cap_{feature}", self.lang) if feature in ALL_CAPABILITY_FEATURES else feature
            why_key = f"cap_why_{feature}"
            why = t(why_key, self.lang) if feature in BLOCK_CAPABILITY_FEATURES else str(rows[0].get("detail") or "")
            self.add(self.make(
                f"cap:{feature}", "capability", SEV_CANNOT, "workbook", "res_cap_t", "res_cap_b", role=TARGET,
                count=len(rows), controls=["K17"], codes=sorted({str(r.get("code")) for r in rows}),
                action="write_new_output", payload={"feature": feature},
                detail="; ".join(str(r.get("detail") or "") for r in rows if r.get("detail")),
                feature=name, why=why,
            ))
        return True

    # ---- diagnostics
    def add_diagnostic(self, f: dict[str, Any]) -> bool:
        """Add an ingestion diagnostic; returns False when it is informational (goes to Details)."""
        sev = str(f.get("severity") or "warning")
        category = str(f.get("category") or "")
        if sev == "auto_resolved" or category.startswith("override_applied"):
            return False
        role = str(f.get("role") or "source")
        col = _col_int(f.get("column_index"))
        if sev in ("blocking", "unexpected") and not (f.get("recommended_actions") or []):
            severity = SEV_CANNOT
        elif sev in ("blocking", "resolution_available"):
            severity = SEV_CORRECTION
        elif sev == "unexpected":
            severity = SEV_CANNOT
        else:
            severity = SEV_REVIEW
        cat = ("data" if category in _DIAG_DATA_CATEGORIES else "mapping" if category in _DIAG_MAPPING_CATEGORIES
               else "workbook" if category in _DIAG_WORKBOOK_CATEGORIES else "system" if sev == "unexpected" else "data")
        params = dict(f.get("summary_params") or {})
        params.setdefault("workbook", f.get("workbook_name") or "-")
        params.setdefault("sheet", f.get("worksheet_name") or "-")
        params.setdefault("column", f.get("column_name") or "-")
        params.setdefault("count", f.get("affected_count", 0))
        try:
            body = t(str(f.get("summary_key") or "diag_sum_unexpected"), self.lang, **params)
        except Exception:  # noqa: BLE001 - never fail rendering on a malformed finding
            body = str(f.get("technical_detail") or t("operation_failed", self.lang))
        cell_refs = [str(c) for c in f.get("cell_refs") or []]
        parts = []
        if f.get("worksheet_name"):
            parts.append(t("res_loc_sheet", self.lang, sheet=f["worksheet_name"]))
        label = self.col_label(role, col) if col else str(f.get("column_name") or "")
        if label:
            parts.append(t("res_loc_column", self.lang, column=label))
        if cell_refs:
            parts.append(t("res_loc_cells", self.lang, cells=", ".join(cell_refs[:5]) + (
                f" ({t('res_loc_more', self.lang, count=len(cell_refs) - 5)})" if len(cell_refs) > 5 else "")))
        elif parts:
            parts.append(t("res_loc_rows_unavailable", self.lang))
        actions = [a for a in f.get("recommended_actions") or [] if a in DIAG_ACTION_LABEL_KEYS]
        data_key = category in _DIAG_DATA_CATEGORIES and col is not None
        issue = Issue(
            key=f"data:{role}:{col}" if data_key else f"diag:{category}:{role}:{col}:{f.get('worksheet_name')}",
            kind="diagnostic", severity=severity, category=cat, role=role, column=col, column_label=label,
            title=t(str(f.get("title_key") or "diag_title_unexpected"), self.lang), body=body,
            location=" · ".join(parts) if parts else t("res_loc_unavailable", self.lang),
            count=int(f.get("affected_count") or 0), rows=[], codes=[category],
            action=actions[0] if actions else None, actions=actions[1:], payload={"source_col": col if role == SOURCE else None},
            finding=dict(f), detail=str(f.get("technical_detail") or ""),
        )
        self.add(issue)
        return True


def _merge(a: Issue, b: Issue) -> Issue:
    hi, lo = (b, a) if _KIND_PRIORITY.get(b.kind, 9) < _KIND_PRIORITY.get(a.kind, 9) else (a, b)
    hi.controls = sorted(set(hi.controls) | set(lo.controls))
    hi.codes = sorted(set(hi.codes) | set(lo.codes))
    hi.rows = sorted(set(hi.rows) | set(lo.rows))
    hi.count = max(hi.count, lo.count)
    if _SEV_RANK[lo.severity] < _SEV_RANK[hi.severity]:
        hi.severity = lo.severity
    seen = set(hi.all_actions)
    for act in lo.all_actions:
        if act not in seen:
            hi.actions.append(act)
            seen.add(act)
    if hi.action is None and hi.actions:
        hi.action = hi.actions.pop(0)
    if hi.finding is None:
        hi.finding = lo.finding
    for k, v in lo.payload.items():
        if hi.payload.get(k) in (None, [], "") and v not in (None, [], ""):
            hi.payload[k] = v
    hi.detail = hi.detail or lo.detail
    return hi


def build_resolution(
    result: dict[str, Any] | None, state: dict[str, Any], lang: str, diagnostics: list[dict[str, Any]] | None = None,
) -> Resolution:
    """Unified, grouped issue list plus the Details rows (passing / not-applicable controls, auto-handled items)."""
    b = _Builder(result, state, lang)
    out = Resolution()
    results = list(((result or {}).get("evaluation") or {}).get("results") or [])
    diags = [d for d in list((result or {}).get("diagnostics") or []) + list(diagnostics or []) if isinstance(d, dict)]
    # Diagnostics first so their richer actions win when merged with control evidence for the same column.
    auto_titles: list[str] = []
    for d in diags:
        if not b.add_diagnostic(d):
            auto_titles.append(t(str(d.get("title_key") or "diag_title_unexpected"), lang))
    for res in results:
        if res["status"] in ("BLOCK", "ERROR", "WARN", "NOT_RUN"):
            b.add_control(res)
        elif res["status"] == "PASS":
            out.passed += 1
        else:
            out.not_applicable += 1
    status_keys = {"PASS": "status_pass", "NOT_APPLICABLE": "not_applicable"}
    for res in sorted(results, key=lambda r: r["control_id"]):
        if res["status"] in status_keys:
            out.detail_rows.append([
                res["control_id"], control_name(res["control_id"], lang), t(status_keys[res["status"]], lang),
                res.get("na_justification") or "", str(res.get("evidence_hash") or "")[:16],
            ])
    for title in dict.fromkeys(auto_titles):
        out.detail_rows.append(["—", title, t("res_auto_handled", lang), "", ""])
    out.auto_handled = len(set(auto_titles))
    for issue in b.issues.values():
        if issue.kind != "diagnostic":
            issue.location = b.location(issue.role, issue.column, issue.rows, str(issue.payload.get("rows_hint") or ""))
    out.issues = sorted(
        b.issues.values(),
        # Most severe first: "cannot safely transfer" and blocking corrections must never sit below the fold behind
        # informational review items. Within one severity the order is by category, role and column.
        key=lambda i: (_SEV_RANK[i.severity], CATEGORY_ORDER.index(i.category) if i.category in CATEGORY_ORDER else 9,
                       i.role, i.column or 0, i.key),
    )
    return out
