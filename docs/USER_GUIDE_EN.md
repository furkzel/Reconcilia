# Reconcilia v2.0 Stable (2.0.0) — User Guide (English)

## Overview

**Reconcilia — Actuarial Data Operations** runs offline on Windows. Both editions share the domain contracts `K01`–`K30`, `A1`–`A9`, `R2-CELL-v1` and `CJSON-R2`. See the [team quick start](operations/TEAM_QUICK_START.md) for everyday steps and the [operations guide](operations/TEAM_OPERATIONS.md) for installation boundaries and recovery.

- **Reconcilia Excel (`Reconcilia_Excel_v2.0.xlsm`):** Standalone native VBA workbook engine with zero external runtime dependencies.
- **Reconcilia Studio (`reconcilia-studio`).** Offline desktop application and CLI for Windows x64 with CPython 3.12, 3.13, or 3.15 (`wheels.zip`).

---

## 1. Reconcilia Excel (Standalone VBA Workflow)

1. **Prepare (`Yenile`):** Select your source workbook/sheet and target workbook/sheet, set transfer mode (`Sayfanin en alti`, `Geri alinan araliga`, or `SEC`), and click **Yenile**.
2. **Map and verify.** Review automatic mappings and suggestions, configure filters, load reusable profiles or sets, then run **Ön Kontrol**. Review the evidence-bound `K01`–`K30` detail on `Kontroller`.
3. **Transfer & Undo (`Aktar` / `AktarSecili` / `GeriAl`):** Execute verified transfer with exact `Decimal` sums, `R2-CELL-v1` SHA-256 fingerprints, exclusive locks, and `K29`-enforced undo protection.
4. **Audit & Analytics (`Denetim` & `Analiz`):** Refresh the single-page A4 scorecard (`Denetim`) and execute actuarial/operational templates `A1`–`A9` (`AnalizCalistir`).

---

## 2. Reconcilia Studio (Desktop UI & CLI Workflow)

### Launching Desktop UI
```powershell
reconcilia-studio --lang en --workspace .reconcilia gui
```

Use the installed launcher for ordinary desktop work. In the **Transfer Workspace**, select source and target workbooks (existing target workbooks automatically discover worksheets into the dropdown, labeling hidden/protected/empty sheets without silent fallback), review mappings, column data-type overrides, and rules, run preflight, inspect any inline smart diagnostic banner or single-click type overrides (`Use as numeric identifier`, `Preserve as text`, `Interpret as date`), then approve the transfer and review the receipt. Choose **Preserve & Update** for supported existing workbooks. K17 checks the workbook's structure before in-place update. Mapping and rules include text-code preservation, profiles, filters (`>3000`, `100..500`, `BOS`, `DOLU`), accounting period, valuation date, observation horizon and tolerance.

Use **Set Library** to reuse a configuration or exchange an `.rset.json` file. **History & Recovery** shows transaction and audit evidence, including the chain verification action. **Analytics** provides A1–A9. **Settings & Diagnostics** contains language, theme, workspace info, and a non-destructive **Local Diagnostics & Health Check** with sanitized report export. Use **Guide** for the optional 7-step interactive walkthrough and **Help** for daily and operator guidance.

### Daily workflow: four actions

1. **Files & sheets** — choose the source and target and pick sheets from the dropdowns, then choose *Generate* or *Preserve & Update*. Only sheet metadata is read here.
2. **Mapping** — exact header matches are approved automatically. Fuzzy suggestions are marked *Suggestion — needs approval*; approve the selected ones or all of them. Roles, period, filters, type choices and tolerance are in the drawer below.
3. **Run Preflight** — one click validates K01–K30 against a frozen snapshot. Nothing else (navigation, theme, language, the guide, diagnostic choices) starts it. If you change an input afterwards, the result stays visible but is marked **out of date**, and transfer is locked until you run preflight again.
4. **Approve & Transfer** — one deliberate approval. Fresh lock, identity and integrity checks and the post-write verification run automatically. The receipt shows rows read/eligible/written/verified and exact totals, and offers **Undo** and report export (TXT/CSV/XLSX).

For a saved set you only pick the files and sheets, run preflight once, review any warnings and approve.

**Statuses:** `PASS` passed · `WARN` review required · `BLOCK` cannot continue · `ERROR` could not evaluate · `NOT_RUN` not executed · `NOT_APPLICABLE` not relevant (the reason is shown). Checks that belong to the post-write phase are never reported as failed preflight checks. Coverage counts only applicable controls and is not an approval.

**Warnings:** each `WARN` must be ticked and given a short reason (at least 3 characters), or acknowledged as a group with one explicit reason. Only policy-overridable warnings can be acknowledged; `BLOCK`, `ERROR` and mandatory `NOT_RUN` must be resolved. The acknowledgement is bound to that preflight's evidence and is used once.

### Headless CLI Commands
```powershell
reconcilia-studio --json inspect source.xlsx
reconcilia-studio --json preflight source.xlsx target.xlsx
reconcilia-studio --json transfer source.xlsx target.xlsx --ack "APPROVED" --approve-warning "K11=Known large claim, reviewed"
reconcilia-studio --json analyze source.xlsx --template A4 --date-col HASAR --dev-col IHBAR --amount-col TUTAR
reconcilia-studio --json audit-verify
reconcilia-studio --json rollback <transaction_id>
```


## Storage, Repair, Troubleshooting & Limits

- **Local Workspace Storage:** Reconcilia Studio keeps sets, SQLite WAL state (`reconcilia_studio.db`), and recovery backups strictly inside your local `workspace/` directory. Never store active SQLite databases on SMB network shares or cloud-synced folders while running transfers.
- **Repair & Reinstall:** To repair a broken `.venv` without losing sets or transaction history, run:
  `& '<approved-python.exe>' -B .\Reconcilia.txt --repair --wheelhouse '<approved-wheelhouse>' --lang en`
- **Target File Locked or Permission Denied:** Close open Excel windows locking the destination workbook before confirming transfer; Studio rolls back atomically (`ROLLED_BACK_VERIFIED`) if a post-commit check fails.
- **Blocked Macros in Excel:** Managed workstations block unsigned `.xlsm` files (`RT-25` signing pending). Do not disable Excel macro policies—request an IT-signed build via [CORPORATE_SIGNING_WORKFLOW.md](operations/CORPORATE_SIGNING_WORKFLOW.md).
- **Known Technical Limits:**
  - Supported Python versions: **CPython 3.12, 3.13, and 3.15** (`win_amd64` only).
  - Excel precision limit: IEEE-754 double (15 significant digits) vs Studio/Oracle exact `Decimal` (up to `1,048,576` rows per worksheet; OOXML `K17` preflight check).
  - Full references: [INSTALLATION_USER.md](operations/INSTALLATION_USER.md), [KNOWN_LIMITATIONS.md](architecture/KNOWN_LIMITATIONS.md), [LICENSE_NOTICE.md](../LICENSE_NOTICE.md), [NOTICE.md](../NOTICE.md), [SECURITY.md](../SECURITY.md).
