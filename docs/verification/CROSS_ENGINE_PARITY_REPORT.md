# Cross-Engine Parity Report — Reconcilia v2.0

## Scope & Reference Model

Every deterministic calculation, strict numeric/date parsing rule, filter operator (`M14`), control rule (`K01`–`K30`), analytical template (`A1`–`A9`), and cryptographic digest (`R2-CELL-v1`, `CJSON-R2`, `SHA-256`) was verified across all three engines:

1. **Reference Oracle:** Pure-stdlib Python implementation (`verification/oracle/`)
2. **Reconcilia Studio:** High-throughput offline Python desktop & CLI engine (`editions/studio/`)
3. **Reconcilia Excel:** Native VBA standalone engine (`editions/excel/src/M01`–`M19`)

## Verified Test Run

Command executed:
```powershell
.local\.venv-studio\Scripts\python.exe -B -m pytest -p no:cacheprovider verification/parity/test_cross_engine_parity.py -v
```

Observed outcome: **`2 passed in 22.66s`** (zero skipped tests).

| Parity Matrix Area | Oracle vs Studio | Excel COM (`M17`–`M19`) | Status |
| :--- | :--- | :--- | :--- |
| `canonical_hash_vectors.json` (`R2-CELL-v1` + `SHA-256`) | Exact match | Exact match via `HucreKodlaR2` + `Sha256Utf8` | **PASS** |
| `canonical_hash_vectors.json` (`CJSON-R2` + `SHA-256`) | Exact match | Exact match via `Sha256Utf8` | **PASS** |
| Strict number parsing (`1.234,56`, `1,234.56`, reject `1.234` / `1.200 TL`) | Exact match | Exact match via `SayiDegeri` / `MetinSayisi` | **PASS** |
| `K21` triggers (`\t=CMD\|calc`, NBSP `=HYPERLINK(...)`, `=RC[-3]*2` safe, external links) | Exact match | Exact match via `K21MetinTetikleyiciMi` & `K21TehlikeliFormulMu` | **PASS** |
| `M14` Filter DSL + `K01`–`K30` control bundle + `A1`/`A4`/`A9` provenance hashes | Exact match | Verified independently in `test_e2e.py` (`171 / 171`) | **PASS** |
| End-to-end transfer SHA-256 read-back & exact `Decimal` sum | Exact match | Exact match (`V;SHA256=...`, `AralikToplamiDec`) | **PASS** |
