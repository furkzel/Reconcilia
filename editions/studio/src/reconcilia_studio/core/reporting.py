"""Operator transfer report rendering (TXT / CSV / XLSX) from the persisted, immutable transfer report.

Reports are rendered only from evidence stored with the transaction at commit time; they are never
recomputed from current inputs. Unavailable metrics are shown as "—", never as zero, and amounts are
exact Decimal strings without cross-currency totals.
"""
from __future__ import annotations

import csv
import io
from pathlib import Path
from typing import Any

from ..i18n import t

_DASH = "—"


def _v(value: Any) -> str:
    if value is None or value == "":
        return _DASH
    return str(value)


def report_rows(report: dict[str, Any], lang: str) -> list[tuple[str, str, str]]:
    """Flatten a report into (section, label, value) rows shared by every output format."""
    rows: list[tuple[str, str, str]] = []
    add = rows.append
    sec = t("rpt_sec_transfer", lang)
    add((sec, t("rpt_tx_id", lang), _v(report.get("transaction_id"))))
    add((sec, t("rpt_outcome", lang), _v(report.get("outcome"))))
    add((sec, t("rpt_completed", lang), _v(report.get("completed_at_utc"))))
    src = report.get("source") or {}
    tgt = report.get("target") or {}
    add((sec, t("rpt_source", lang), f'{_v(src.get("file"))} / {_v(src.get("sheet"))}'))
    add((sec, t("rpt_target", lang), f'{_v(tgt.get("file"))} / {_v(tgt.get("sheet"))} ({_v(tgt.get("mode"))})'))
    set_ref = report.get("set") or {}
    add((sec, t("rpt_set", lang), f'{set_ref.get("name")} v{set_ref.get("version")}' if set_ref.get("name") else _DASH))
    add((sec, t("rpt_period", lang), _v(report.get("accounting_period"))))
    filters = report.get("filters") or []
    add((sec, t("rpt_filters", lang), "; ".join(
        f'{f.get("column_name_or_index")} {f.get("expression")}' for f in filters if f.get("expression")
    ) or _DASH))

    sec = t("rpt_sec_rows", lang)
    r = report.get("rows") or {}
    for key in ("read", "excluded_by_filters", "eligible", "planned", "written", "verified"):
        add((sec, t(f"rpt_rows_{key}", lang), _v(r.get(key))))

    sec = t("rpt_sec_amounts", lang)
    if len(report.get("currencies_observed") or []) > 1:
        add((sec, t("rpt_currency", lang), t("mixed_currency_unavailable", lang)))
    for a in report.get("amounts") or []:
        cur = a.get("currency") or ""
        label = f'{a.get("column")} {cur}'.strip()
        add((sec, f'{label} · {t("rpt_amt_source", lang)}', _v(a.get("source_total"))))
        add((sec, f'{label} · {t("rpt_amt_before", lang)}', _v(a.get("target_before"))))
        add((sec, f'{label} · {t("rpt_amt_after", lang)}', _v(a.get("target_after"))))
        add((sec, f'{label} · {t("rpt_amt_delta", lang)}', _v(a.get("target_delta"))))
        add((sec, f'{label} · {t("rpt_amt_diff", lang)}', _v(a.get("difference"))))
    if not report.get("amounts"):
        add((sec, t("rpt_amounts", lang), t("receipt_unavailable", lang)))
    add((sec, t("rpt_tolerance", lang), _v(report.get("tolerance"))))

    sec = t("rpt_sec_controls", lang)
    pre = report.get("preflight") or {}
    counts = pre.get("counts_by_status") or {}
    add((sec, t("rpt_preflight_counts", lang), ", ".join(f"{k} {v}" for k, v in counts.items() if v) or _DASH))
    add((sec, t("rpt_coverage", lang), f'{_v(pre.get("weighted_coverage_pct"))} %'))
    post = report.get("post_write_checks") or {}
    add((sec, t("rpt_post_checks", lang), ", ".join(f"{k} {v}" for k, v in post.items()) or _DASH))
    warns = report.get("approved_warnings") or []
    add((sec, t("rpt_approved_warnings", lang), "; ".join(f'{w["control_id"]}: {w["justification"]}' for w in warns) or _DASH))
    add((sec, t("rpt_auto_corrections", lang), ", ".join(report.get("automatic_corrections") or []) or _DASH))

    sec = t("rpt_sec_timing", lang)
    times = report.get("stage_times") or {}
    for phase in ("preflight", "transfer"):
        for stage, secs in (times.get(phase) or {}).items():
            add((sec, f"{phase} · {stage}", f"{secs}"))
    persisted = report.get("persisted") or {}
    add((t("rpt_sec_state", lang), t("rpt_target_sha", lang), _v(persisted.get("target_sha256"))))
    add((t("rpt_sec_state", lang), t("rpt_backup", lang), t("yes", lang) if persisted.get("backup_available") else t("no", lang)))
    return rows


def format_report_text(report: dict[str, Any], lang: str) -> str:
    lines = [t("rpt_title", lang), "=" * len(t("rpt_title", lang))]
    current = None
    for section, label, value in report_rows(report, lang):
        if section != current:
            lines += ["", section, "-" * len(section)]
            current = section
        lines.append(f"{label}: {value}")
    return "\n".join(lines) + "\n"


def format_report_csv(report: dict[str, Any], lang: str) -> str:
    buf = io.StringIO()
    writer = csv.writer(buf, lineterminator="\n")
    writer.writerow([t("rpt_section", lang), t("rpt_item", lang), t("rpt_value", lang)])
    for row in report_rows(report, lang):
        # Neutralize spreadsheet formula triggers in exported text.
        writer.writerow([("'" + c) if c[:1] in "=+-@" and not _is_number(c) else c for c in row])
    return buf.getvalue()


def _is_number(text: str) -> bool:
    try:
        float(text)
        return True
    except ValueError:
        return False


def write_report_xlsx(report: dict[str, Any], path: str | Path, lang: str) -> Path:
    import xlsxwriter

    out = Path(path)
    wb = xlsxwriter.Workbook(str(out), {"strings_to_formulas": False, "strings_to_urls": False})
    try:
        ws = wb.add_worksheet(t("rpt_sheet", lang)[:31])
        bold = wb.add_format({"bold": True, "bg_color": "#1E293B", "font_color": "#FFFFFF"})
        sec_fmt = wb.add_format({"bold": True})
        ws.write_row(0, 0, [t("rpt_section", lang), t("rpt_item", lang), t("rpt_value", lang)], bold)
        for i, (section, label, value) in enumerate(report_rows(report, lang), 1):
            ws.write_string(i, 0, section, sec_fmt)
            ws.write_string(i, 1, label)
            ws.write_string(i, 2, value)  # exact text, no float conversion of Decimal evidence
        ws.set_column(0, 0, 22)
        ws.set_column(1, 1, 38)
        ws.set_column(2, 2, 70)
        ws.freeze_panes(1, 0)
    finally:
        wb.close()
    return out
