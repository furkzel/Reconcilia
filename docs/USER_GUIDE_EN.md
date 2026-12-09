# Reconcilia v2.0.1 — User Guide (English)

## Overview

**Reconcilia — Actuarial Data Operations** runs offline on Windows. Both editions share the domain contracts `K01`–`K30`, `A1`–`A9`, `R2-CELL-v1` and `CJSON-R2`. See the [team quick start](operations/TEAM_QUICK_START.md) for everyday steps and the [operations guide](operations/TEAM_OPERATIONS.md) for installation boundaries and recovery.

- **Reconcilia Excel (`Reconcilia_Excel_v2.0.xlsm`):** Standalone native VBA workbook engine with zero external runtime dependencies.
- **Reconcilia Studio (`reconcilia-studio`).** Offline desktop application and CLI for Windows x64 with CPython 3.12, 3.13, or 3.15 (`wheels.zip`). Python 3.14 is not supported.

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

Use the installed launcher for ordinary desktop work (see [INSTALLATION_USER.md](operations/INSTALLATION_USER.md)). The left navigation contains **Overview**, **Transfer Workspace**, **Analytics (A1–A9)**, **History & Recovery**, **Set Library** and **Settings & Diagnostics**. The Transfer Workspace holds the four-step workflow below. **Set Library** reuses a configuration or exchanges an `.rset.json` file. **History & Recovery** shows transaction and audit evidence, including the chain verification action. **Settings & Diagnostics** contains language, theme, workspace info, and a non-destructive **Local Diagnostics & Health Check** with sanitized report export. Use **Guide** for the optional interactive walkthrough and **Help** for daily and operator guidance.

### Daily workflow: four steps

1. **Files & sheets** — choose the source and target and pick sheets from the dropdowns, then choose the output mode. Only sheet metadata is read here.
   - **Create new workbook** writes a brand-new file. It never overwrites an existing file; if the chosen name is taken, a free name such as `name_2.xlsx` is proposed.
   - **Append to existing sheet** adds rows below the last row of the selected sheet of an existing workbook. A verified backup is kept and **Undo** is available.
2. **Mapping** — exact header matches are approved automatically. Fuzzy suggestions are marked *Suggestion — needs approval*; approve the selected ones or all of them. Each mapping row shows `letter · header`, so repeated headers are never confused. Roles, period, filters, type choices and tolerance are in the drawer below.
3. **Run Preflight** — one explicit click validates `K01`–`K30` against a frozen snapshot. Nothing else (navigation, theme, language, the guide, diagnostic choices) starts it. If you change an input afterwards, the result stays visible but is marked **Results out of date**, and transfer is locked until you run preflight again. Preflight runs once per changed plan, not after every individual correction.
4. **Approve & Transfer** — one deliberate approval, with a final confirmation that names the mode, file, sheet and expected rows. Fresh lock, identity and integrity checks and the post-write verification run automatically. The receipt shows rows read/eligible/written/verified and exact totals, and offers **Undo** and report export (TXT/CSV/XLSX).

For a saved set you only pick the files and sheets, run preflight once, review any warnings and approve.

### Resolution Center (Preflight step)

When preflight finds something to fix, the **Resolution Center** shows one grouped list of issues (data values, column mapping, output file, workbook compatibility, other checks, technical issues). Each issue has a plain-language title, where it is (sheet, column, Excel row or cell) and **one primary action**. Passed and not-applicable checks are folded into a details section; nothing is hidden that needs your decision.

| Action | What it does |
|---|---|
| **Interpret column as…** | Choose how Studio reads a column: *Text/identifier*, *Decimal* or *Date*. A preview of affected cells is shown. Only the draft plan changes; the source file is never touched. |
| **Correct cells…** | Fix individual values for this transfer only. You see the original and the proposed value for each cell, give one reason (at least 3 characters) and press a single **Apply corrections**. Corrections live in the transaction's working data. They are **never written to the source file**, they are bound to the approval, and if the source cell changes afterwards the correction is rejected instead of applied. |
| **Choose a new output file** | Pick a different file name when the output file already exists. |
| **Write to a new output file instead (master NOT updated)** | Offered only when the existing workbook cannot be updated safely (see K17 below). It is applied only when you click it, and it switches to *Create new workbook* so the master workbook is not changed. |
| **Open column mapping** / **Choose amount column** | Jump to the place where the issue is fixed. |

The amount column is *suggested* (for example "Suggested: TUTAR") and is applied only when you click **Use**. Without an amount column Studio shows "No amount column selected — record verification still required": record counts are still reconciled (`K07`), only amount totals are not.

After you finish all corrections, run **Run Preflight** once more. Applying corrections or an interpretation marks the previous result out of date but does not start preflight by itself.

**Operator states** shown in the status area: *Ready for preflight*, *Checking*, *Ready to transfer*, *Review needed*, *Needs correction*, *Cannot safely transfer*, *Results out of date*, *Writing*, *Verifying*, *Transfer verified*, *Stopped before writing*, *Failed, restored and verified*, *Recovery required*, *Cancelled* (and *Undo verified* after an undo).

### How integrity is checked

- **Expected output first.** Before anything is written, Studio plans every cell of the output (mapped columns, constants, your type choices and any corrections) and binds that plan to your approval.
- **Independent read-back (`K24`).** After writing, Studio reads the saved file again with a separate reader and compares every written cell with the plan, including constants. It also checks the row count and order, that there are no extra rows, that the rows that were already in the workbook are unchanged, and that the untouched parts of the workbook are unchanged.
- **Automatic rollback.** If any check fails, the target is restored (or the new file removed) and verified. The failed receipt lists exact cell locations (cell, column, header, source row, expected vs found kind) but **no cell values**, and it survives a restart. The approval is consumed and cannot be reused; after fixing the cause you must run a new preflight.
- **Record counts always reconcile (`K07`).** Amount totals are reconciled in addition when an amount column is mapped.
- **How values are stored.** Blank or empty text is stored as blank. Text is stored exactly as it is; text that looks like a formula (starting with `=`, `+`, `-` or `@`) is kept as text with Excel's quote-prefix and is not altered. Numbers are stored exactly (shortest round-trip form). Numbers with more than 15 significant digits and dates before 1900-03-01 cannot be held exactly by Excel; preflight offers to store them as text. Date-times are kept to the millisecond. Workbooks that use the 1904 date system are honoured.

### Workbook compatibility when appending (`K17`)

Studio decides by what the append would actually affect, not by a list of features in the file.

- **Blocked (safety and protection):** unsafe or malformed packages, digital signatures, ActiveX controls, embedded OLE objects, a write-reservation password, a protected target sheet, a refreshable query table on the target sheet, tables with a totals row or calculated columns that touch the append area, and written columns that fall outside a touching table or filter.
- **Kept byte-for-byte and verified after the write:** charts, drawings, pivot tables (not refreshed), defined names (references are not extended), comments, external links (never refreshed), macros (never run) and all other sheets, including protected ones.
- **Extended to the new rows:** table ranges and sheet filter ranges that end on the last row (including the hidden filter name).
- **Not extended:** conditional formatting, data validation, defined names and pivot sources. Excel removes the calculation chain part and rebuilds it on open.

When a workbook cannot be updated safely, the Resolution Center offers writing to a new output file (master not updated). Studio does not drive Excel itself; for workbooks that Studio cannot update safely, use the Excel edition. See [SUPPORTED_CAPABILITIES.md](architecture/SUPPORTED_CAPABILITIES.md) and [KNOWN_LIMITATIONS.md](architecture/KNOWN_LIMITATIONS.md).

**Statuses:** `PASS` passed · `WARN` review required · `BLOCK` cannot continue · `ERROR` could not evaluate · `NOT_RUN` not executed · `NOT_APPLICABLE` not relevant (the reason is shown). Checks that belong to the post-write phase are never reported as failed preflight checks. Coverage counts only applicable controls and is not an approval.

**Warnings:** each `WARN` must be ticked and given a short reason (at least 3 characters), or acknowledged as a group with one explicit reason. Only policy-overridable warnings can be acknowledged; `BLOCK`, `ERROR` and mandatory `NOT_RUN` must be resolved. The acknowledgement is bound to that preflight's evidence and is used once.

### Reports

Each transfer stores an operator report: rows read, excluded, eligible, planned, written and verified; exact source totals, target before/after and difference per amount column; preflight status counts; verified cells ("N of M matched"); post-write checks; acknowledged warnings; working-data corrections (original value, new value and reason); stage times. A failed transfer report adds the failed stage, root cause, target state, failed controls and the difference locations without values. Export as TXT, CSV or XLSX.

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
- **Upgrade & Repair:** To move to a new version or repair a broken `.venv` without losing sets or transaction history, extract the new package into a new folder and run from that folder:
  `& '<approved-python.exe>' -B .\Reconcilia.txt --repair --wheelhouse '<approved-wheelhouse>' --lang en`
  Ledgers written by 2.0.0 stay readable and undoable after the upgrade.
- **Target File Locked or Permission Denied:** Close open Excel windows locking the destination workbook before confirming transfer. If a post-write check fails, Studio rolls back and verifies the target (`ROLLED_BACK_VERIFIED`), and the failed receipt shows the exact locations.
- **Blocked Macros in Excel:** Managed workstations block unsigned `.xlsm` files (`RT-25` signing pending). Do not disable Excel macro policies—request an IT-signed build via [CORPORATE_SIGNING_WORKFLOW.md](operations/CORPORATE_SIGNING_WORKFLOW.md).
- **Known Technical Limits:**
  - Supported Python versions: **CPython 3.12, 3.13, and 3.15** (`win_amd64` only).
  - Excel precision limit: IEEE-754 double (15 significant digits) vs Studio/Oracle exact `Decimal` (up to `1,048,576` rows per worksheet; OOXML `K17` preflight check).
  - Append only: Studio adds rows below the last row; it does not insert or patch existing rows in update mode.
  - Managed-workstation user acceptance testing is pending and must be run by an authorized user.
  - Full references: [INSTALLATION_USER.md](operations/INSTALLATION_USER.md), [KNOWN_LIMITATIONS.md](architecture/KNOWN_LIMITATIONS.md), [LICENSE_NOTICE.md](../LICENSE_NOTICE.md), [NOTICE.md](../NOTICE.md), [SECURITY.md](../SECURITY.md).
