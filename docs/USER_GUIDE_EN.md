# Reconcilia v2.0 — User Guide (English)

## Overview

**Reconcilia — Actuarial Data Operations** runs 100% offline on Windows workstations across two synchronized editions sharing the same domain contracts (`K01`–`K30`, `A1`–`A9`, `R2-CELL-v1`, `CJSON-R2`):

- **Reconcilia Excel (`Reconcilia_Excel_v2.0.xlsm`):** Standalone native VBA workbook engine with zero external runtime dependencies.
- **Reconcilia Studio (`reconcilia-studio`):** Offline Python (`3.12`–`3.15`) desktop application and CLI powered by `Polars`, `fastexcel`, `XlsxWriter`, scoped `openpyxl`, `sqlite3` WAL, and `PySide6-Essentials`.

---

## 1. Reconcilia Excel (Standalone VBA Workflow)

1. **Prepare (`Yenile`):** Select your source workbook/sheet and target workbook/sheet, set transfer mode (`Sayfanin en alti`, `Geri alinan araliga`, or `SEC`), and click **Yenile**.
2. **Map & Verify (`OtomatikEslestir` & `OnKontrol`):** Run automatic exact/fuzzy column mapping, approve suggestions (`OneriOnayla`), configure filters (`M14`), save/load reusable Profiles or Sets, and run **On Kontrol** (`K1`–`K14` + `K15`–`K30` manifest generation).
3. **Transfer & Undo (`Aktar` / `AktarSecili` / `GeriAl`):** Execute verified transfer with exact `Decimal` sums, `R2-CELL-v1` SHA-256 fingerprints, exclusive locks, and `K29`-enforced undo protection.
4. **Audit & Analytics (`Denetim` & `Analiz`):** Refresh the single-page A4 scorecard (`Denetim`) and execute actuarial/operational templates `A1`–`A9` (`AnalizCalistir`).

---

## 2. Reconcilia Studio (Desktop UI & CLI Workflow)

### Launching Desktop UI
```powershell
reconcilia-studio gui --lang en --workspace .reconcilia
```
Navigate through the 9 views in order:
1. **Sources:** Browse source/target files, choose `Generate (XlsxWriter)` or `Preserve & Update (openpyxl, K17-gated)`, and inspect `K17` OOXML safety.
2. **Mapping & Profiles:** Generate auto-mappings, verify preserved text-code flags, and save/load Company Profiles.
3. **Filters & Constants:** Apply `M14` filter DSL expressions (`AXA, MAPFRE`, `>3000`, `100..500`, `BOS`, `DOLU`), accounting period, valuation/horizon dates, dataset kind, and tolerance.
4. **Preflight (`K01`–`K30`):** Evaluate all 30 controls, review quality/coverage scores, and generate an `ApprovalManifest`.
5. **Transfer & Reconcile:** Execute atomic commit under exclusive `.reconcilia.lock` with automatic post-write `K07`/`K13`/`K24`/`K30` read-back and verified rollback on any failure.
6. **Audit Log:** View every cryptographically chained `AuditEvent` and run **Verify Chain**.
7. **Undo & Recovery:** Inspect transactions and roll back cleanly (`K29` blocks undo if target file changed externally).
8. **Analytics (`A1`–`A9`):** Run column profiling, MoM Z-score, Breakdown pivot, Chain-Ladder triangles, Reporting Delay, Top-N Large Losses, Transfer Impact, Control Trend, and Frequency/Severity.
9. **Settings & Help:** Live `tr-TR` / `en-US` language switch and offline workspace inspection.

### Headless CLI Commands
```powershell
reconcilia-studio --json inspect source.xlsx
reconcilia-studio --json preflight source.xlsx target.xlsx
reconcilia-studio --json transfer source.xlsx target.xlsx --ack "APPROVED"
reconcilia-studio --json analyze source.xlsx --template A4 --date-col HASAR --dev-col IHBAR --amount-col TUTAR
reconcilia-studio --json audit-verify
reconcilia-studio --json rollback <transaction_id>
```
