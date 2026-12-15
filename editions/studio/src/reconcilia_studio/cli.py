"""Command-line interface for Reconcilia Studio (headless automation & GUI launcher)."""
from __future__ import annotations

import argparse
import datetime as dt
import json
import sys
import uuid
from decimal import Decimal
from pathlib import Path
from .workspace import default_workspace
from typing import Any

from .core import analytics as an_mod
from .core.profiles import ProfileStore, build_mapping_plan, make_company_profile, suggest_column_mappings
from .core.readers import read_dataset_bundle, read_dataset_headers
from .i18n import SUPPORTED_LANGS, normalize_lang, t
from .tx.engine import ReconciliaTxEngine, TransactionError


def _emit(payload: Any, as_json: bool) -> None:
    text = json.dumps(payload, ensure_ascii=False, indent=2, default=str)
    for stream in (sys.stdout, sys.stderr):
        if stream is not None and not stream.isatty() and hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="backslashreplace")
    print(text)


def _load_or_build_plan(args: argparse.Namespace, src_path: Path, tgt_path: Path) -> dict[str, Any]:
    if getattr(args, "plan", None):
        return json.loads(Path(args.plan).read_text(encoding="utf-8"))

    # Header metadata only: the full dataset is read once, by the preflight itself.
    src_headers = read_dataset_headers(src_path, getattr(args, "source_sheet", None))
    if tgt_path.exists():
        tgt_headers = read_dataset_headers(tgt_path, getattr(args, "target_sheet", "Ana"))
    else:
        tgt_headers = list(src_headers)

    mappings = suggest_column_mappings(src_headers, tgt_headers)
    if getattr(args, "approve_suggestions", False):
        # Explicit operator decision on the command line; otherwise fuzzy suggestions stay unapproved (K01).
        for m in mappings:
            if m["approval_state"] == "suggested":
                m["approval_state"] = "approved_manual"
    return build_mapping_plan(
        source_workbook_id=str(uuid.uuid4()),
        target_workbook_id=str(uuid.uuid4()),
        write_mode="patch_existing_range" if getattr(args, "mode", "generate") == "preserve_update" else "append_sheet_bottom",
        column_mappings=mappings,
        control_roles=getattr(args, "control_roles", None) or {},
    )


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(prog="reconcilia-studio", description="Reconcilia Studio CLI")
    ap.add_argument("--lang", choices=SUPPORTED_LANGS)
    ap.add_argument("--workspace", default=str(default_workspace()), help="Transaction & ledger directory")
    ap.add_argument("--json", action="store_true", help="Machine-readable JSON output")

    sub = ap.add_subparsers(dest="cmd", required=True)

    p_ins = sub.add_parser("inspect", help="Inspect dataset schema & OOXML safety")
    p_ins.add_argument("source", type=Path)
    p_ins.add_argument("--sheet", dest="source_sheet", default=None)

    p_pre = sub.add_parser("preflight", help="Run K01-K30 preflight controls")
    p_pre.add_argument("source", type=Path)
    p_pre.add_argument("target", type=Path)
    p_pre.add_argument("--source-sheet", default=None)
    p_pre.add_argument("--target-sheet", default="Ana")
    p_pre.add_argument("--mode", default="generate", choices=["generate", "preserve_update"])
    p_pre.add_argument("--plan", default=None, help="Path to MappingPlan JSON")

    p_tr = sub.add_parser("transfer", help="Preflight + atomic verified transfer")
    p_tr.add_argument("source", type=Path)
    p_tr.add_argument("target", type=Path)
    p_tr.add_argument("--source-sheet", default=None)
    p_tr.add_argument("--target-sheet", default="Ana")
    p_tr.add_argument("--mode", default="generate", choices=["generate", "preserve_update"])
    p_tr.add_argument("--plan", default=None)
    p_tr.add_argument("--ack", default=None, help="Operator acknowledgment phrase")
    p_tr.add_argument(
        "--approve-warning", action="append", default=[], metavar="KXX=REASON",
        help="Acknowledge one policy-overridable preflight WARN with a reason (repeat per control)",
    )
    for p_any in (p_pre, p_tr):
        p_any.add_argument(
            "--approve-suggestions", action="store_true",
            help="Approve fuzzy column-mapping suggestions (exact matches never need this)",
        )

    p_rb = sub.add_parser("rollback", help="Rollback a committed transaction")
    p_rb.add_argument("transaction_id")

    p_an = sub.add_parser("analyze", help="Run A1-A9 analytical template")
    p_an.add_argument("source", type=Path)
    p_an.add_argument("--sheet", default=None)
    p_an.add_argument("--template", default="A1", choices=["A1", "A2", "A3", "A4", "A5", "A6", "A7", "A8", "A9"])
    p_an.add_argument("--date-col", default=None)
    p_an.add_argument("--dev-col", default=None)
    p_an.add_argument("--amount-col", default=None)
    p_an.add_argument("--row-col", default=None)
    p_an.add_argument("--col-col", default=None)
    p_an.add_argument("--key-col", default=None)
    p_an.add_argument("--exposure-col", default=None)
    p_an.add_argument("--valuation-date", default=None)
    p_an.add_argument("--horizon-date", default=None)

    sub.add_parser("audit-verify", help="Verify cryptographic AuditEvent SHA-256 hash chain")

    p_prof = sub.add_parser("profile", help="List/save/load company profiles")
    p_prof_sub = p_prof.add_subparsers(dest="profile_cmd", required=True)
    p_prof_sub.add_parser("list")
    p_prof_show = p_prof_sub.add_parser("show")
    p_prof_show.add_argument("name")
    p_prof_save = p_prof_sub.add_parser("save")
    p_prof_save.add_argument("json_file", type=Path)

    sub.add_parser("gui", help="Launch Reconcilia Studio Desktop UI")

    args = ap.parse_args(argv)
    lang = normalize_lang(args.lang)
    engine = ReconciliaTxEngine(args.workspace)

    if args.cmd == "gui":
        from .ui.app import launch_gui
        return launch_gui(workspace=args.workspace, lang=args.lang)

    if args.cmd == "inspect":
        out = engine.inspect_source(args.source, args.source_sheet)
        out["preview_rows"] = out["preview_rows"][:10]
        _emit(out, args.json)
        return 0

    if args.cmd == "preflight":
        plan = _load_or_build_plan(args, args.source, args.target)
        res = engine.run_preflight(
            args.source,
            args.target,
            plan,
            source_sheet=args.source_sheet,
            target_sheet=args.target_sheet,
            studio_mode=args.mode,
        )
        _emit(res, args.json)
        return 0 if res["evaluation"]["summary"]["critical_controls_status"] == "ALL_PASS" else 2

    if args.cmd == "transfer":
        plan = _load_or_build_plan(args, args.source, args.target)
        pre = engine.run_preflight(
            args.source,
            args.target,
            plan,
            source_sheet=args.source_sheet,
            target_sheet=args.target_sheet,
            studio_mode=args.mode,
            operator_ack_phrase=args.ack,
        )
        if pre["evaluation"]["summary"]["critical_controls_status"] != "ALL_PASS":
            _emit(pre, args.json)
            return 2
        acks = []
        for item in args.approve_warning:
            cid, sep, reason = item.partition("=")
            if not sep:
                _emit({"error": f"--approve-warning expects KXX=REASON, got {item!r}"}, args.json)
                return 2
            acks.append({"control_id": cid.strip().upper(), "justification": reason.strip()})
        try:
            res = engine.execute_transfer(
                pre["transaction"]["transaction_id"], operator_ack_phrase=args.ack, overridden_warnings=acks,
            )
            _emit(res, args.json)
            return 0
        except TransactionError as exc:
            _emit({"error": str(exc)}, args.json)
            return 2

    if args.cmd == "rollback":
        try:
            res = engine.rollback_transaction(args.transaction_id)
            _emit(res, args.json)
            return 0
        except TransactionError as exc:
            _emit({"error": str(exc)}, args.json)
            return 2

    if args.cmd == "analyze":
        bundle = read_dataset_bundle(args.source, args.sheet, role="source")
        headers, rows = bundle.headers, bundle.rows
        dicts = [dict(zip(headers, r)) for r in rows]
        tpl = args.template
        required = {"A2": ["date", "amount"], "A3": ["row", "col", "amount"],
                    "A4": ["date", "dev", "amount"], "A5": ["date", "dev"],
                    "A6": ["key", "amount"], "A9": ["date", "amount"]}
        for role in required.get(tpl, []):
            if getattr(args, role + "_col") not in headers:
                ap.error(f"{tpl} requires an explicit --{role}-col matching the source")
        if tpl == "A1":
            out = an_mod.a1_profile(headers, rows)
        elif tpl == "A2":
            out = an_mod.a2_mom_zscore(dicts, args.date_col or headers[1], args.amount_col or headers[-1])
        elif tpl == "A3":
            out = an_mod.a3_breakdown_company(dicts, args.row_col or headers[0], args.col_col or headers[1], args.amount_col or headers[-1])
        elif tpl == "A4":
            if not args.valuation_date:
                ap.error("A4 requires --valuation-date YYYY-MM-DD")
            val_d = dt.date.fromisoformat(args.valuation_date)
            hor_d = dt.date.fromisoformat(args.horizon_date) if args.horizon_date else val_d
            out = an_mod.a4_chain_ladder(dicts, args.date_col or headers[1], args.dev_col or headers[2], args.amount_col or headers[-1], val_d, hor_d)
        elif tpl == "A5":
            out = an_mod.a5_reporting_delay(dicts, args.date_col or headers[1], args.dev_col or headers[2], key_col=args.key_col)
        elif tpl == "A6":
            out = an_mod.a6_large_losses(dicts, args.key_col or headers[0], args.amount_col or headers[-1])
        elif tpl == "A7":
            from .core.reporting import report_from_transaction
            active = (tx for tx in engine.list_transactions() if tx.get("state") == "COMMITTED_VERIFIED")
            out = {"scope": "verified_receipt", "report": report_from_transaction(
                max(active, key=lambda tx: tx.get("updated_at_utc") or "", default={}))}
        elif tpl == "A8":
            hist = []
            for ev in engine.list_audit_events(500):
                m = str(ev.get("timestamp_utc", ""))[:7]
                for cid, st in (ev.get("control_statuses") or {}).items():
                    hist.append({"month": m, "control_id": cid, "status": st})
            out = an_mod.a8_control_trend(hist)
        else:
            out = an_mod.a9_frequency_severity(dicts, args.date_col or headers[1], args.amount_col or headers[-1], key_col=args.key_col, exposure_col=args.exposure_col)
        _emit(out, args.json)
        return 0

    if args.cmd == "audit-verify":
        ok, errs, count = engine.verify_audit_chain()
        msg = t("msg_chain_valid", lang) if ok else t("msg_chain_broken", lang)
        _emit({"valid": ok, "event_count": count, "errors": errs, "message": msg}, args.json)
        return 0 if ok else 2

    if args.cmd == "profile":
        store = ProfileStore(Path(args.workspace) / "profiles.sqlite3")
        if args.profile_cmd == "list":
            _emit({"profiles": store.list_profiles()}, args.json)
        elif args.profile_cmd == "show":
            _emit(store.load_profile(args.name), args.json)
        elif args.profile_cmd == "save":
            data = json.loads(args.json_file.read_text(encoding="utf-8"))
            if "profile_id" not in data:
                data = make_company_profile(**data)
            store.save_profile(data)
            _emit({"saved": data["profile_name"]}, args.json)
        return 0

    return 1


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
