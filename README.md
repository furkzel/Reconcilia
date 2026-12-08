# Reconcilia — Actuarial Data Operations (v2.0 Release Candidate)

**Reconcilia** is an offline-first, dual-edition actuarial data operations platform reformed from legacy *pnL / Aktarım Paneli v1.1* (`162f314e978c16a57baeed29b4915dbda9625c18`). Both engines enforce shared domain contracts (`K01`–`K30`, `A1`–`A9`, `R2-CELL-v1`, `CJSON-R2`) with zero telemetry or cloud data uploads.

---

## Two Editions, One Contract Standard

- **Reconcilia Excel (`editions/excel/`):** Standalone native VBA workbook edition (`M01`–`M20`, `Sozluk.cls`) preserving zero-install corporate workbook deployment, persistent Row 2 active-set ribbon, full `.rset.json` v2 Set Library & `Kontroller` `K01`–`K30` catalog, multi-panel sets, `M14` filtering, exact `Decimal` reconciliation, `R2-CELL-v1` `SHA-256` fingerprints, `K29` undo guards, and `A1`–`A9` analytics.
- **Reconcilia Studio (`editions/studio/`):** Offline Python (`3.12`, `3.13`, and `3.15` verified `win_amd64` unified `wheels.zip` wheelhouse) desktop & CLI edition powered by `Polars`, `fastexcel`, `XlsxWriter`, `K17`-gated `openpyxl`, `sqlite3` WAL recoverable transactions, hash-chained `AuditEvent` ledger, native `QPainter` A1–A9 charts, `.rset.json` v2 Set Library, and a 5+1 bilingual (`tr-TR` / `en-US`, Light/Dark) `PySide6-Essentials` UI.

### Türkçe Özet

**Reconcilia**, aktüeryal veri aktarım, ön kontrol (`K01`–`K30`), katmanlı mutabakat, kriptografik denetim kaydı ve hasar analitiği (`A1`–`A9`) süreçlerini iki eşgüdümlü sürümle (*Reconcilia Excel* ve çevrimdışı *Reconcilia Studio*) güvenli ve doğrulanabilir hale getiren kurumsal masaüstü platformudur.

---

## Repository Structure

```text
contracts/                  JSON Schema 2020-12 contracts (15 schemas incl. transfer_set v2), K01-K30, vectors
docs/architecture/          Binding architecture specs, acceptance matrix, known limitations
docs/design/                Functional Minimalism shared Design System specification
docs/operations/            Corporate VBA signing workflow and deployment runbooks
docs/verification/          Cross-engine parity, 10k-1M benchmarks, migration, Excel & offline package reports
editions/excel/             Reconcilia Excel VBA sources (M01-M20, cls) and COM build/E2E tools
editions/studio/            Reconcilia Studio Python package, CLI, tests, and 5+1 PySide6 desktop UI
packaging/                  Locked dependencies, CycloneDX SBOM, wheelhouse builder & offline PowerShell installers
portal/                     Turkish, English and French static portal and capability-link worker template
verification/               Reference Oracle, cross-engine parity suite, 10k-1M benchmark runner, contract tests
scripts/                    Repository hygiene & OPSEC gates
tools/                      Guarded release publisher (Publish-ApprovedRelease.ps1)
```

---

## Verification & Quick Start

Use the [installation guide](docs/operations/INSTALLATION_USER.md) for Excel and Studio or the [technical distribution runbook](docs/operations/RC4_DISTRIBUTION.md) to build and verify a package.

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
