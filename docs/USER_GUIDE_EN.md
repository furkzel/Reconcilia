# Reconcilia 2.0.0rc4 — User Guide (English)

## Overview

**Reconcilia — Actuarial Data Operations** runs offline on Windows. Both editions share the domain contracts `K01`–`K30`, `A1`–`A9`, `R2-CELL-v1` and `CJSON-R2`. See the [team quick start](operations/TEAM_QUICK_START.md) for everyday steps and the [operations guide](operations/TEAM_OPERATIONS.md) for installation boundaries and recovery.

- **Reconcilia Excel (`Reconcilia_Excel_v2.0.xlsm`):** Standalone native VBA workbook engine with zero external runtime dependencies.
- **Reconcilia Studio (`reconcilia-studio`).** Offline desktop application and CLI for Windows x64 with Python 3.12 or 3.13.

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

Use the installed launcher for ordinary desktop work. In the **Transfer Workspace**, select files, review mappings and rules, run preflight, then approve the transfer and review the receipt. Choose **Preserve & Update** for supported existing workbooks. K17 checks the workbook's structure before in-place update. Mapping and rules include text-code preservation, profiles, filters (`>3000`, `100..500`, `BOS`, `DOLU`), accounting period, valuation date, observation horizon and tolerance.

Use **Set Library** to reuse a configuration or exchange an `.rset.json` file. **History & Recovery** shows transaction and audit evidence, including the chain verification action. **Analytics** provides A1–A9. **Settings & Diagnostics** contains language, theme and workspace information. Use the **Help** button for daily and operator guidance.

### Headless CLI Commands
```powershell
reconcilia-studio --json inspect source.xlsx
reconcilia-studio --json preflight source.xlsx target.xlsx
reconcilia-studio --json transfer source.xlsx target.xlsx --ack "APPROVED"
reconcilia-studio --json analyze source.xlsx --template A4 --date-col HASAR --dev-col IHBAR --amount-col TUTAR
reconcilia-studio --json audit-verify
reconcilia-studio --json rollback <transaction_id>
```
