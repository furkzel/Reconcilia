# Reconcilia — Actuarial Data Operations (v2.0 Foundation)

**Reconcilia** is an offline-first, dual-edition actuarial data operations platform reformed from the legacy *pnL / Aktarım Paneli v1.1* codebase (`162f314e978c16a57baeed29b4915dbda9625c18`).

> **Current Phase:** Master Prompt I — Foundation, Legacy Assessment & Reformation Charter.  
> Full v2.0 implementation (`WP-01`–`WP-10`) proceeds under Master Prompt II.

---

## Two Editions, One Contract Standard

- **Reconcilia Excel (`editions/excel/`):** Standalone native VBA edition preserving zero-install corporate workbook deployment and the 4-step workflow (`Prepare` → `Map & Verify` → `Transfer & Undo` → `Audit & Analytics`).
- **Reconcilia Studio (`editions/studio/`):** Offline Windows desktop edition (`Python 3.12–3.15`, `Polars`, `fastexcel`, `XlsxWriter`, scoped `openpyxl`, `sqlite3`, `PySide6-Essentials`) with bounded-memory streaming, `K17` OOXML structural protection, atomic `os.replace` commits, and bilingual (`tr-TR` / `en-US`) UI.

### Türkçe Özet

**Reconcilia**, aktüeryal veri aktarım, doğrulama, katmanlı mutabakat ve hasar analitiği süreçlerini iki eşgüdümlü sürümle (*Reconcilia Excel* ve çevrimdışı *Reconcilia Studio*) güvenilir ve izlenebilir hale getiren kurumsal veri operasyonları platformudur. Tüm finansal veriler yerelde kalır; bulut yüklemesi veya telemetri içermez.

---

## Repository Structure

```text
contracts/                  Versioned JSON Schemas (2.0.0), K01-K30 catalog, SHA-256 vectors
docs/architecture/          Binding Reformation Charter, Traceability, Contracts, Transaction,
                            Capabilities, Acceptance Matrix, Performance Protocol, ADRs
editions/excel/             Reconcilia Excel VBA sources (src/) and COM build/test tools (tools/)
editions/studio/            Reconcilia Studio Python package configuration and scaffold
verification/               Contract validators, legacy regression checks, Reference Oracle scaffold
packaging/                  Offline release & signing packaging specifications
scripts/                    Repository hygiene & security scanners
.github/workflows/ci.yml    Portable CI verification workflow
```

---

## Quick Verification (Portable, Zero External Dependencies)

```powershell
# 1. VBA house-rules, WCAG contrast, and linter checks
python -B editions/excel/tools/build.py --check

# 2. Legacy VBA lint, source gate, and CRC-32 model unit tests (25 tests)
$env:PYTHONPATH = "$PWD\editions\excel\tools"
python -B -m unittest test_source_checks test_vba_lint test_karma_model -v

# 3. Domain contract schemas, K01-K30 catalog, and SHA-256 canonical vectors
python -B -m unittest verification/contracts/test_contracts_valid.py -v

# 4. Repository hygiene & OPSEC gate
python -B scripts/check_repo_hygiene.py
```

---

## Security & Offline Posture

- **Zero network/cloud dependency:** Operates 100% offline; never uploads workbooks, claim records, or telemetry.
- **Corporate security compliant:** Never instructs users to disable Excel macro security or bypass Mark-of-the-Web (MOTW). See [SECURITY.md](SECURITY.md).
- **Architecture & Governance:** See [docs/architecture/REFORMATION_CHARTER.md](docs/architecture/REFORMATION_CHARTER.md), [LICENSE_NOTICE.md](LICENSE_NOTICE.md), and [NOTICE.md](NOTICE.md).
