# Legacy Traceability Matrix (`pnL / Aktarim Paneli v1.1` → `Reconcilia v2.0`)

**Upstream Baseline Snapshot:** `162f314e978c16a57baeed29b4915dbda9625c18`  
**Total Legacy VBA Codebase:** 19 files (`M01`–`M16`, `Panel.cls`, `Sozluk.cls`, `ThisWorkbook.cls`), 508 procedures, **954,845 bytes** (verified 1:1 SHA-256 match between `.local/legacy-baseline-162f314e/src/` and `editions/excel/src/`).

---

## 1. VBA Modules & Classes Traceability Matrix

| Legacy Module | Lines | Largest Proc (Lines) | Public Entry Points | Key Internal Dependencies | User-Facing Functionality | Disposition | Migration Destination | Compatibility Risks |
|---|---|---|---|---|---|---|---|---|
| `M01_Ayarlar.bas` | 627 | `Palet` (59) | 1 (`Palet`) + constants/enums/globals | `Sozluk` | UI palette, layout geometry, `SURUM`, default thresholds, enums | **REFACTOR** | `editions/excel/src/M01_Ayarlar.bas` + `contracts/schemas/*` | Coordinate constants must stay backward-compatible during sheet layout upgrades; `Double` thresholds need exact decimal alignment; `EN_FAZLA_SUTUN=300` cap must be lifted. |
| `M02_Yardimci.bas` | 1,505 | `MetinSayisi` (62) | 64 | `M01_Ayarlar`, `Sozluk` | Turkish ASCII/case folding (`BH`, `Normalize`, `TR`), `EkranKilitle`/`EkranAc`, `DosyaBul`/`DosyaAc`, `SutunOku`, `TabakaliOrnek`, `SayiDegeri`/`MetinSayisi`, `HucreMetni`, `MenuKur` | **REFACTOR** | `editions/excel/src/M02_Yardimci.bas` | Fix `DosyaBul` stem collision & read-write open, `SayiDegeri` `vbDate` coercion, `MetinSayisi` 3-decimal rejection, `HucreMetni` tab/NBSP bypass, `YesilMi` fallback. |
| `M03_Panel.bas` | 1,232 | `BlokCiz` (112) | 42 | `M01`, `M02`, `M04`, `M07`, `M10`, `M15`, `M16` | Panel block geometry, sticky top ribbon, `+ Panel` / `- Panel`, `DigerMenu`, `AyarlarAc` | **REFACTOR** | `editions/excel/src/M03_Panel.bas` | Fix `ButonlariEkranaTasi` `ScreenUpdating` leak, `PanelKaldir` `CLng` overflow, `YeniPanelEkle` missing v1.1 rows (`SATIR_ANAHTAR/KIRILIM/DONEM`). |
| `M04_Yenile.bas` | 1,771 | `BlokYenile` (171) | 36 | `M01`–`M03`, `M05`, `M07`, `M10`, `M15`, `M16`, `Sozluk` | `1 YENILE`, `KaynakTara`, `KontrolSutunlariniBul`, live `HedefDegisti` & `PanelCiftTik`, `SABIT DEGERLER`, `HEDEF HARITASI` | **REFACTOR** | `editions/excel/src/M04_Yenile.bas` | Fix `PanelCiftTik` lock leak, `TipAnalizDizi` 300-row sample truncation, `HaritayiYaz` border wipe, `SabitAlaniniDuzenle` formula injection, stale `g_SabitOnbellek` & `Listeler` caches. |
| `M05_Eslestirme.bas` | 1,579 | `ProfilUygula` (294) | 19 | `M01`–`M04`, `M07`, `M16`, `Sozluk` | `2 Otomatik Eslestir` (Levenshtein >= 70%), suggestion approval, `Profiller` & `Setler` CRUD | **REFACTOR** | `editions/excel/src/M05_Eslestirme.bas` + `company_profile.schema.json` | Fix `ProfilSil`/`SetSil` false `BS_OK` on error, `SiraDegeri` overflow, duplicate target blind spot in `ProfilFarklari`, unescaped `SetKaydet`/`SetYukle` writes. |
| `M06_Aktarim.bas` | 3,392 | `Yaz` (279) | 8 (`Aktar`, `AktarSecili`, `OnKontrol`, `KontrolTemizle`, `Aralik*`, `TutarHataSayisi`, `KolonToplami`) | 12 modules + `Sozluk` + `ThisWorkbook` (circular w/ `M07`) | Core transfer, patch, dry-run preflight, K1–K14 evaluation, quality score, reconciliation | **REFACTOR (SPLIT)** | Split into `M06_Plan`, `M06_Aktarim`, `M17_KontrolMotoru`, `M18_Mutabakat` + Studio parity engine | Highest-risk module (RT-01, RT-02, RT-07..RT-12, RT-14, RT-16, RT-17, RT-20, RT-30). Deprecate `ymSutunSonu`; enforce `ApprovalManifest` & transaction journal. |
| `M07_Kayit.bas` | 1,450 | `GeriAl` (264) | 22 | `M01`–`M04`, `M06`, `M10`, `M12`, `M15`, `M16`, `Sozluk` | `Geri Al`, `AralikImzasi` (`C2`/`CRC32`/`n`), `Yedek`, `Gecmis`, `Rapor`, `TutarMutabakatiSon` | **REFACTOR** | `editions/excel/src/M07_Kayit.bas` + `recovery_metadata` / `audit_event` | Preserve read-only decoding of legacy `Gecmis` `C2=`/`CRC32=`/`n=` signatures while upgrading new commits to SHA-256 + hash-chained `AuditEvent` & fail-closed undo/lock. |
| `M08_Kurulum.bas` | 841 | `SifirdanKur` (111) | 9 | 12 modules + `ThisWorkbook` | `SifirdanKur`, `PaneliYenidenKur`, `PanelKur`, `Tani`, `KisayollariKur` (`Ctrl+Shift+1..4`) | **REFACTOR** | `editions/excel/src/M08_Kurulum.bas` | Apply `KorumalariUygula` in `PanelKur` & `PaneliYenidenKur`; remove `GelistiriciGuncelle` call; keep v1.0/v1.1 sheet migration path clean. |
| `M09_Kilavuz.bas` | 1,136 | `GelistiriciGuncelle` (68) | 7 | `M01`–`M03`, `M16`, `ThisWorkbook` | Interactive `Kılavuz` sheet + `VeryHidden` `Gelistirici` sheet | **REPLACE / REDUCE** | External `docs/` manuals + minimal in-workbook quick-help (`M09_Kilavuz`) | Remove `Gelistirici` plaintext source dump & AI prompt (`GP01–GP03`); eliminate manual prose contradicting code (`RT-23`). |
| `M10_Denetim.bas` | 958 | `DenetimYaz` (281) | 15 | `M01`–`M03`, `M07`, `M15`, `M16`, `Sozluk` | Panel scorecard (`KONTROL NOKTALARI`), `HAZIRLIK` badge, `Denetim` executive sheet & 12-month chart | **REFACTOR** | `editions/excel/src/M10_Denetim.bas` + `control_result.schema.json` | Separate measured quality score vs weighted coverage; avoid `100/100` when controls are `YOK`/`NOT_RUN`; support K01–K30 statuses. |
| `M11_Analiz.bas` | 2,024 | `TabloYaz` (159) | 8 | `M01`–`M03`, `M07`, `M10`, `M14`–`M16`, `Sozluk` | `Analiz` sheet (`ISTEK KARTI`), saved user templates, `A1`–`A9` actuarial templates & charts | **REFACTOR** | `editions/excel/src/M11_Analiz.bas` + Studio Analytics (`A1`–`A9`) | Fix `A1Profil` sum double-count, `TabloYaz` >12 col Error 9 crash, `A4Ucgen` horizon/missingness/chart defects, `A9` row-vs-claim/exposure conflation, `TabloYaz` formula injection. |
| `M12_Butunluk.bas` | 207 | `KarmaDeger` (47) | 5 | None (standalone) | CRC-32/IEEE (`&HEDB88320`) fast 16-bit table & `DiziKarmasi` | **KEEP (LEGACY) + EXTEND** | `editions/excel/src/M12_Butunluk.bas` + new `M19_Kripto.bas` (SHA-256) | Keep CRC-32 for backward compatibility with existing `Gecmis` rows; add pure-VBA `SHA-256` (`R2-CELL-v1` + `CJSON-R2`) for all new manifests, K02/K14/K24/K29/K30. |
| `M13_Koruma.bas` | 114 | `KorumalariUygula` (59) | 2 | `M01`–`M03`, `M08` | `UserInterfaceOnly:=True` sheet protection, AutoFilter, FreezePanes, A4 print setup | **REFACTOR** | `editions/excel/src/M13_Koruma.bas` | Re-apply reliably; lock `Ayarlar` via `K28` change-detection; do not rely on Excel sheet protection as a security boundary (`RT-24`). |
| `M14_Filtre.bas` | 236 | `FiltreOgesi` (46) | 3 funcs + consts/UDTs | `M02_Yardimci` | Shared filter DSL (exact, `,`/`;` OR, `*`/`?`, `<>/=/</>/>=/<=`, `BOS`/`DOLU`) | **KEEP & HARDEN** | `editions/excel/src/M14_Filtre.bas` + Studio shared filter parser | Eliminate locale-dependent `IsDate`/`CDate` ambiguity; serialize parsed AST into `mapping_plan.schema.json`. |
| `M15_Esik.bas` | 314 | `AyarlarSayfasiHazirla` (107) | 7 | `M01`, `M02`, `Sozluk` | 20 policy thresholds + `ZORUNLU SUTUNLAR` table on `Ayarlar` | **REFACTOR** | `editions/excel/src/M15_Esik.bas` + `K28` policy guard | Enforce hard domain bounds on every threshold (`K28`), escape preserved cells (`HucreMetni`), log `POLICY_CHANGE` audit events, lift 100-row cap. |
| `M16_Bellek.bas` | 351 | `BildirimListesi` (58) | 11 | `M01`–`M03`, `M15` | `Bellek` KV store, notification ribbon, `.aplock` sidecar locking | **REPLACE / HARDEN** | `editions/excel/src/M16_Bellek.bas` + Studio `LockManager` | Fix `.aplock` TOCTOU, cloud URL fail-open, and prefix username bug (`L304`); replace `"OKIZ\|k"` panel-index keys with manifest hashes. |
| `Panel.cls` | 44 | `Worksheet_Activate` (6) | 0 (4 event handlers) | `M01`, `M03`, `M04` | Event router for `Panel` sheet | **REFACTOR** | `editions/excel/src/Panel.cls` | Remove blanket `On Error Resume Next` masking lock leaks in `PanelCiftTik`. |
| `Sozluk.cls` | 195 | `YeniSlot` (19) | 11 | None (standalone) | Citrix/Mac-safe ordered dictionary (`Collection` + parallel arrays) | **KEEP & HARDEN** | `editions/excel/src/Sozluk.cls` | Document/normalize Turkish case-insensitive `Collection` key behavior via explicit `BH()`/`Normalize()` wrappers; fix `Slot` type ambiguity (`1` vs `"1"`). |
| `ThisWorkbook.cls` | 45 | `Workbook_Open` (9) | 0 (5 event handlers) | `M01`, `M08`, `M11`, `M13` | Open repair/protection, `Ctrl+Shift+1..4` shortcuts, `Analiz` reactivity | **REFACTOR** | `editions/excel/src/ThisWorkbook.cls` | Replace silent `On Error Resume Next` in 4 handlers; call startup `K29`/`K30` divergence/recovery check on open. |

---

## 2. Legacy `K1–K14` Controls → `Reconcilia v2.0` (`K01–K30`) Mapping

| Legacy ID | Legacy Semantics (`M06` / `M10`) | Disposition | Target ID(s) | Key Upgrade in v2.0 |
|---|---|---|---|---|
| **K1** | File/header/target/lock/range; staggered `ymSutunSonu` was only `DIKKAT` | **REFACTOR** | `K01`, `K15`, `K26` | Unambiguous `WorkbookIdentity` (`workbook_guid` + `canonical_path`), strict lockstep (`K15`), atomic exclusive locking (`K26`). |
| **K2** | Filename `OncekiAktarimlar` + 1-col CRC32/locale-formatted sum `IcerikIziHesapla` (`DIKKAT`) | **UPGRADE** | `K02`, `K24` | Canonical `R2-CELL-v1` SHA-256 across all mapped columns; locale-invariant; `aktar_secili` aware. |
| **K3** | Tail/total-row separator (`SonSatirBelirle`), blocks if 0 transferable rows | **KEEP & REFINE** | `K03` | Deterministic tail classification + explicit `excluded_tail_rows` evidence. |
| **K4** | Mandatory green columns (`DIKKAT` only; `YesilBosHucreler` ignored `ZorunluMeta`!) | **UPGRADE** | `K04` | Fail closed (`BLOCK`), unified `policy_metadata` + legacy green fallback, lifts 300-col cap. |
| **K5** | Source/target type & constant type check (`DIKKAT`; `VeriTipiSay` vs `MetinSayisi` mismatch) | **UPGRADE** | `K05` | Unified deterministic parser (`MetinSayisi` 3dp fixed, `MetinTarihMi` calendar-valid), full sample coverage. |
| **K6** | Leading-zero / 16+ digit / `=+-@` formula guard / `#####` overflow | **UPGRADE** | `K06`, `K21` | Splits display/precision preservation (`K06`) from fail-closed formula/DDE/external-link security (`K21`). |
| **K7** | 4-way amount & count reconciliation (`AralikSayisal` converted to `Double`; `Yaz` returned `asTamam` on fail) | **UPGRADE** | `K07`, `K19`, `K30` | Exact `Decimal` arithmetic (`K19`), fail-closed rollback on mismatch (`K07`), post-save read-back (`K30`). |
| **K8** | Report date >= loss date & date parse check (`DIKKAT`) | **REFACTOR** | `K08`, `K23` | Extends into `K23` (`settlement_date`, `policy_start`/`end`, `valuation_date` invariants). |
| **K9** | Key uniqueness + 200-row sample / 250k window (`KTamam p, 9` never called!) | **UPGRADE** | `K09` | Fixes missing `PASS` update; Studio executes full target uniqueness scan; Excel discloses bounded window. |
| **K10** | Dates within `1990 .. period_end + 12m` | **KEEP & EXTEND** | `K10`, `K25` | Links period bounds to `PeriodSemantics` (`valuation_date`, `observation_horizon_end`). |
| **K11** | Trailing 12m z-score, large claims, Benford 1st-digit MAD | **REFACTOR** | `K11` | Exact Decimal sums for z-score/large claims; separate coverage status when `< K11_Z_MIN_AY` or `< K11_BENFORD_MIN_N`. |
| **K12** | Profile/last-transfer schema drift + breakdown category drift (`Bellek` `"SEMA\|k"`) | **REFACTOR** | `K12` | Key schema snapshots by `target_identity` + dataset role instead of mutable panel index `k`. |
| **K13** | Breakdown stratified reconciliation (`K13Dogrula` returned `True` when skipped!) | **UPGRADE** | `K13` | Fails closed (`BLOCK`/`ERROR`) if unable to execute; zero premature `PASS` in preflight. |
| **K14** | Preflight-to-transfer fingerprint (bypassable via missing `OnKontrol` or simultaneous plan edit; omitted mapped cols) | **UPGRADE** | `K14`, `K16`, `K28` | Requires non-expired `ApprovalManifest` covering full `MappingPlan` + all mapped source cols + `policy_snapshot_hash`. |

---

## 3. Legacy `A1–A9` Analytical Templates Traceability Matrix

| Template | Legacy Implementation (`M11_Analiz`) | Disposition | Migration Destination | Key Defects / Compatibility Fixes Required |
|---|---|---|---|---|
| **A1** (Veri profili) | `A1Profil` (L1336–1458) | **REFACTOR** | Excel `M11` + Studio Analytics | Fix `d = 0` missing before loop (double-counted last value); remove silent 250k truncation without `coverage_warnings`. |
| **A2** (Ay-ay z-skor) | `GenelAnaliz(2)` + `GenelYorum` | **REFACTOR** | Excel `M11` + Studio Analytics | Exclude `"(bos)"` and `>50` `"Diger (N)"` bucket from z-score baseline; use exact Decimal sums. |
| **A3** (Kirilim × sirket) | `GenelAnaliz(3)` + `TabloYaz` | **REFACTOR** | Excel `M11` + Studio Analytics | Fix Error 9 crash when >12 distinct columns; sort columns by selected measure instead of row count `gN`. |
| **A4** (Zincir merdiven) | `A4Ucgen` (L1464–1584) | **REPLACE ENGINE** | Excel `M11` + Studio Analytics | Model `observation_horizon_end` & `valuation_date` (`PeriodSemantics`); represent unobserved cells as `null` (not `0`); never coerce missing LDF to `1.000`; support >20 accident years; fix A4 chart (`Rows.Count >= 2`). |
| **A5** (Ihbar gecikmesi) | `A5Gecikme` (L1590–1671) | **REFACTOR** | Excel `M11` + Studio Analytics | Support explicit `claim` vs `row` granularity (`key_cols` deduplication); preserve negative lags as flagged anomalies. |
| **A6** (Buyuk hasar Top-20) | `A6BuyukHasar` (L1677–1747) | **REFACTOR** | Excel `M11` + Studio Analytics | Aggregate total incurred/paid per `claim_id` (`key_cols`) in claim-granularity mode instead of ranking single transaction rows only. |
| **A7** (Aktarim etkisi) | `A7AktarimEtkisi` (L1753–1822) | **REFACTOR** | Excel `M11` + Studio Analytics | Filter rows by `aktifler.Exists` (`L1792` partial-undo leak fix); read from unified `AuditEvent` store in Studio. |
| **A8** (Kontrol trendi 12 ay) | `A8KontrolTrendi` (L1828–1881) | **REFACTOR** | Excel `M11` + Studio Analytics | Count only verified `WARN`/`BLOCK` findings (`parcalar(1)` filter), not all non-empty `R_KONTROL` strings; support `K01`–`K30`. |
| **A9** (Frekans / siddet) | `GenelAnaliz(9)` + `A9Ayrisim` | **REFACTOR** | Excel `M11` + Studio Analytics | Separate raw `row_count`, distinct `claim_count`, and `exposure`-based `claim_frequency` (`RT-18`); exclude `"Diger"` bucket; use `gSayisal` / claim denominator. |

---

## 4. Tooling, Tests, CI & Deployment Traceability Matrix

| Legacy Asset | Disposition | Destination | Notes & Risks |
|---|---|---|---|
| `tools/xlauto.py`, `build.py`, `export.py` | **KEEP & HARDEN** | `editions/excel/tools/` | Authoritative Windows Excel COM automation; sanitized private local fixture path ref; fix `scrub_personal_info` error swallowing in MP-II. |
| `tools/source_checks.py`, `vba_lint.py`, `vba_builtins.txt` | **REFACTOR** | `editions/excel/tools/` | Portable gates; harden regex/parser false negatives (`RT-29`) and add `<200 lines/proc` & SHA-256 module checks in MP-II. |
| `tools/test_source_checks.py`, `test_vba_lint.py` | **KEEP & EXPAND** | `editions/excel/tools/` | 23 portable unit tests passing; expand with new linter/gate tests. |
| `tools/test_karma_model.py` | **KEEP** | `editions/excel/tools/` + `verification/legacy_regression/` | Preserves CRC-32 `C2` legacy compatibility regression check (2 tests passing). |
| `tools/test_enterprise.py`, `test_e2e.py`, `perf.py` | **REFACTOR** | `editions/excel/tools/` | Fix `test_enterprise.py:86` (`NumberFormat='@'`), `test_e2e.py:743` (`ChartObjects().Count`), `perf.py` sheet-protection handling, and add `SURE (ms)` reading + memory telemetry. |
| `tools/lo_compile.py` | **DEPRECATE** | `editions/excel/tools/` (retained for reference only, removed from CI) | Confirmed false-green defect (`RT-06`). Never use as a release gate. |
| `tools/release.py` | **REFACTOR** | `editions/excel/tools/` + `packaging/` | Sanitized personal identifiers (`TRACES`) and MOTW/filter bypass text; unify `macros_zip()` timestamps & add Authenticode signing workflow in MP-III. |
| `tools/screenshot.py` | **INVESTIGATE / REPLACE** | `editions/excel/tools/` | Requires `pdftoppm`; replace v1.0 screenshots once v2.0 UI is built. |
| `.github/workflows/source-checks.yml` | **REPLACE** | `.github/workflows/ci.yml` | Replaced with portable CI covering `build.py --check`, unit tests, contract/vector tests, and `check_repo_hygiene.py`. |
| `plan/*`, `docs/v1.1/*`, `docs/*.png`, `docs/index.html` | **REMOVE FROM TRACKED REPO** | Preserved ReadOnly in `.local/legacy-baseline-162f314e/` | Eliminates leaked prompts, stale v1.0 screenshots, and generated ZIP binaries from Git. |
