# Legacy Migration & Feature Preservation Report — Reconcilia v2.0

Reconcilia v2.0 preserves 100% of the legacy pnL / Aktarim Paneli v1.1 actuarial and operational workflow across both engines while closing all 38 baseline findings tracked in [`ACCEPTANCE_MATRIX.md`](../architecture/ACCEPTANCE_MATRIX.md).

## Preserved Capability Checklist

| Capability Domain | Legacy Module(s) | Reconcilia Excel v2.0 | Reconcilia Studio v2.0 | Verified By |
| :--- | :--- | :--- | :--- | :--- |
| Source Discovery & Multi-Panel Setup | `M03_Panel`, `M04_Yenile` | Preserved (`Yenile`, `YeniPanelEkle`, `PanelKaldir`) + `SayfaAc`/`SayfaKilitle` | `SourcesView` + `core/readers.py` (`fastexcel`, Polars) | `test_e2e.py [1],[7d]`, `test_ui_smoke.py` |
| Fuzzy/Exact Mapping, Profiles & Sets | `M05_Eslestirme`, `Sozluk` | Preserved (`OtomatikEslestir`, `Profil*`, `Set*`) | `MappingView` + SQLite `ProfileStore` (`suggest_column_mappings`) | `test_e2e.py [1],[7d]`, `test_ui_smoke.py` |
| `M14` Filter DSL | `M14_Filtre` | Preserved + strict `MetinTarihMi`/`TarihSayisi` (no `CDate` locale inversion) | `FiltersView` + `core/filters.py` (Oracle parity) | `test_e2e.py [3]`, `test_filters_and_controls.py` |
| Preflight (`K1`–`K14`) & Hardening (`K15`–`K30`) | `M06_Aktarim` | Extended via `M17`–`M19`: fail-closed `K04`, `K15` lockstep, `K16` manifest, `K21` safety, `K24`/`K26`–`K30` | `PreflightView` + `core/controls.py` full `K01`–`K30` bundle | `test_e2e.py [2],[4],[6],[10]`, `test_transactions.py` |
| Transfer, Patching & Gap Fill | `M06_Aktarim`, `M07_Kayit` | Preserved + `Decimal` sums (`AralikToplamiDec`) & atomic rollback on error | `TransferView` + WAL state machine (`Generate` & `K17` `Preserve & Update`) | `test_e2e.py [4],[7],[7c],[7e]`, `test_transactions.py` |
| Reconciliation & Undo (`K29`) | `M07_Kayit` | Preserved + `V;SHA256=` `R2-CELL-v1` fingerprint + K29 hard block | `RecoveryView` + `tx/engine.py` K29 fingerprint gate + verified backup restore | `test_e2e.py [5],[6]`, `test_transactions.py` |
| Audit Dashboard & Ledger | `M10_Denetim`, `M07_Kayit` | Preserved `Denetim` KPIs + `AUDIT_HEAD` hash chain | `AuditView` + SQLite `AuditEvent` SHA-256 chain + tamper verifier | `test_e2e.py [4],[10]`, `test_transactions.py` |
| Actuarial Analytics (`A1`–`A9`) | `M11_Analiz` | Preserved + fixed `A1` per-column sum accumulator, `A4` zero-denom guard, `HucreMetni` escaping | `AnalyticsView` + `core/analytics.py` (100% Oracle parity) | `test_e2e.py [10]`, `test_analytics.py` |
| Corporate Installation & Setup | `M08_Kurulum`, `M09_Kilavuz` | Preserved `SifirdanKur` / `Yukseltme`; removed `Gelistirici` sheet (`0` leaks) | Offline `--no-index` wheelhouse + PowerShell installers | `build.py --new`, `Test-OfflineInstall.ps1` |
