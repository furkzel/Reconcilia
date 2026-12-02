# Native Microsoft Excel COM Verification Report — Reconcilia v2.0

## Build & Compilation Hygiene

- `python -B editions/excel/tools/build.py --check` -> **`source checks: ok`**
- `$env:PYTHONPATH="editions/excel/tools"; python -B -m unittest test_source_checks test_vba_lint -v` -> **`Ran 24 tests in 2.084s - OK`**
- `.local\.venv-excel\Scripts\python.exe -B editions/excel/tools/build.py --new .local/build/Reconcilia_Excel_v2.0.xlsm` -> **`compile: ok`, `SifirdanKur: done in 8.1s`** (built workbook contains `['Panel', 'Analiz', 'Denetim', 'Rapor', 'Gecmis', 'Profiller', 'Setler', 'Ayarlar', 'Kılavuz', 'Bellek']`; `Gelistirici` sheet absent).

## Native Excel COM Enterprise Regressions (`test_enterprise.py`)

Command:
```powershell
.local\.venv-excel\Scripts\python.exe -B -u editions/excel/tools/test_enterprise.py --panel .local/build/Reconcilia_Excel_v2.0.xlsm
```
Result: **`Enterprise Excel regressions passed`**
- Verifies strict decimal/date rejection (`"1.234"`, `"1.200 TL"`, serial `60`), `R2-CELL-v1` and `CJSON-R2` SHA-256 vectors from `contracts/vectors/canonical_hash_vectors.json`, `K21` NBSP/tab/external-link triggers vs valid `=RC[-3]*2` offset formulas, `Bellek`/`Listeler1` very-hidden enforcement, sheet protection (`NEW-03`), `<= 8` visible ribbon buttons, and zero `Gelistirici` sheet leakage.

## Full End-to-End Automated UI & Workflow Suite (`test_e2e.py`)

Command:
```powershell
.local\.venv-excel\Scripts\python.exe -B -u editions/excel/tools/test_e2e.py --panel .local/build/Reconcilia_Excel_v2.0.xlsm
```
Result: **`171 / 171 checks passed`** across active scenarios `[1]`, `[2]`, `[3]`, `[4]`, `[5]`, `[6]`, `[7]`, `[7c]`, `[7d]`, `[7e]`, and `[10]`.
- **Skipped Scenarios:** `[9]` (`v34 -> v1.0`) and `[11]` (`v1.0 -> v1.1`) were explicitly skipped by the harness because historical legacy commits (`7924d1f`, `c5ff829`) are not present in this independent repository's history.
