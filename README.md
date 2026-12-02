# Reconcilia — Actuarial Data Operations (v2.0 Release Candidate)

**Reconcilia** is an offline-first, dual-edition actuarial data operations platform reformed from legacy *pnL / Aktarım Paneli v1.1* (`162f314e978c16a57baeed29b4915dbda9625c18`). Both engines enforce shared domain contracts (`K01`–`K30`, `A1`–`A9`, `R2-CELL-v1`, `CJSON-R2`) with zero telemetry or cloud data uploads.

---

## Two Editions, One Contract Standard

- **Reconcilia Excel (`editions/excel/`):** Standalone native VBA workbook edition preserving zero-install corporate workbook deployment, multi-panel sets, `M14` filtering, `K01`–`K30` controls, exact `Decimal` reconciliation, `R2-CELL-v1` `SHA-256` fingerprints, `K29` undo guards, and `A1`–`A9` analytics.
- **Reconcilia Studio (`editions/studio/`):** Offline Python (`3.12`–`3.15`) desktop & CLI edition powered by `Polars 2.2.0`, `fastexcel 0.21.0`, `XlsxWriter 3.3.5`, `K17`-gated `openpyxl 3.1.5`, `sqlite3` WAL recoverable transactions, hash-chained `AuditEvent` ledger, and a 9-view bilingual (`tr-TR` / `en-US`) `PySide6-Essentials` UI.

### Türkçe Özet

**Reconcilia**, aktüeryal veri aktarım, ön kontrol (`K01`–`K30`), katmanlı mutabakat, kriptografik denetim kaydı ve hasar analitiği (`A1`–`A9`) süreçlerini iki eşgüdümlü sürümle (*Reconcilia Excel* ve çevrimdışı *Reconcilia Studio*) güvenli ve doğrulanabilir hale getiren kurumsal masaüstü platformudur.

---

## Repository Structure

```text
contracts/                  JSON Schema 2020-12 contracts (14 schemas), K01-K30 catalog, SHA-256 vectors
docs/architecture/          Binding architecture specs, acceptance matrix, known limitations
docs/verification/          Cross-engine parity, 10k-1M benchmarks, migration, Excel & offline package reports
editions/excel/             Reconcilia Excel VBA sources (M01-M19, cls) and COM build/E2E tools
editions/studio/            Reconcilia Studio Python package, CLI, tests, and 9-view PySide6 desktop UI
packaging/                  Locked dependencies, CycloneDX SBOM, wheelhouse builder & offline PowerShell installers
portal/                     Sanitized bilingual static portal & Cloudflare capability-link worker template
verification/               Reference Oracle, cross-engine parity suite, 10k-1M benchmark runner, contract tests
scripts/                    Repository hygiene & OPSEC gates
tools/                      Guarded release publisher (Publish-ApprovedRelease.ps1)
```

---

## Verification & Quick Start

```powershell
# 1. Portable VBA source, lint, contracts, Oracle & hygiene checks
python -B editions/excel/tools/build.py --check
$env:PYTHONPATH = "$PWD\editions\excel\tools"
python -B -m unittest test_source_checks test_vba_lint -v
Remove-Item Env:PYTHONPATH
python -B -m unittest verification/legacy_regression/test_karma_model.py verification/contracts/test_contracts_valid.py verification/oracle/test_oracle.py -v
python -B scripts/check_repo_hygiene.py

# 2. Reconcilia Studio unit, transaction, Hypothesis & headless UI tests
$env:QT_QPA_PLATFORM = "offscreen"
.local\.venv-studio\Scripts\python.exe -B -m pytest -p no:cacheprovider editions/studio/tests -v

# 3. Three-way cross-engine parity (Reference Oracle == Studio == Excel COM)
.local\.venv-studio\Scripts\python.exe -B -m pytest -p no:cacheprovider verification/parity/test_cross_engine_parity.py -v
```

See [docs/USER_GUIDE_EN.md](docs/USER_GUIDE_EN.md), [docs/USER_GUIDE_TR.md](docs/USER_GUIDE_TR.md), and [SECURITY.md](SECURITY.md) for operator instructions and trust boundaries.
