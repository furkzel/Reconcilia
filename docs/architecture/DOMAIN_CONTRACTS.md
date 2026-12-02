# Reconcilia v2.0 — Shared Domain Contracts Specification

**Contract Version:** `2.0.0`  
**Schema Standard:** JSON Schema Draft 2020-12 (`contracts/schemas/*.schema.json`)  
**Canonical Encodings:** `R2-CELL-v1` (cell serialization), `CJSON-R2` (canonical JSON), `SHA-256` (lowercase 64-hex)  
**Test Vectors:** `contracts/vectors/canonical_hash_vectors.json` (verified by `verification/contracts/test_contracts_valid.py`)

---

## 1. Contract Inventory

All 14 schemas live under `contracts/schemas/` and share strict `"additionalProperties": false` validation and `"contract_version": "2.0.0"`:

| # | Schema File | Purpose |
|---|---|---|
| 1 | `workbook_identity.schema.json` | Unambiguous workbook, sheet, header row, storage class, and SHA-256 identity |
| 2 | `dataset_schema.schema.json` | Extracted columns, inferred/declared types, mandatory source, counts, sampling strategy |
| 3 | `mapping_plan.schema.json` | Lockstep write mode, column mappings, constant assignments, filter AST, control roles, `plan_hash` |
| 4 | `company_profile.schema.json` | Reusable company schema profile, aliases, mandatory columns, locale, currency |
| 5 | `period_semantics.schema.json` | Accounting period (`YYYY-MM`), `valuation_date`, `observation_horizon_end`, `dataset_kind`, `load_semantics` |
| 6 | `financial_precision.schema.json` | Exact decimal mode (`>=28` digits), scale (`0..8`), rounding mode, bounded tolerance (`<=0.01`), strict numeric rejects |
| 7 | `currency_policy.schema.json` | ISO-4217 currency, minor unit scale map, mixed-currency blocking/grouping, `allow_implicit_fx=false` |
| 8 | `transaction_state.schema.json` | 16-state recoverable transaction lifecycle state record |
| 9 | `approval_manifest.schema.json` | Immutable preflight-to-commit binding (`plan_hash`, `source_content_hash`, `target_pre_state_hash`, `policy_snapshot_hash`, overrides) |
| 10 | `control_definition.schema.json` | Machine-readable definition of controls `K01`–`K30` (`contracts/catalog/controls_k01_k30.json`) |
| 11 | `control_result.schema.json` | Evaluation bundle separating `quality_score_measured`, `weighted_coverage_pct`, `critical_controls_status`, `release_eligibility` |
| 12 | `audit_event.schema.json` | Hash-chained (`prev_event_hash` → `event_hash`) append-only audit event |
| 13 | `recovery_metadata.schema.json` | Durable pre-write journal, verified backup SHA-256, staging SHA-256, lock token, written range, recovery log |
| 14 | `analytical_output.schema.json` | `A1`–`A9`/`CUSTOM` output table with explicit `granularity`, `valuation_date`, `missing_cell_policy="explicit_null_not_zero"`, `coverage_warnings` |

---

## 2. Canonical Serialization & Hashing Rules (VBA & Python Parity)

### 2.1 `R2-CELL-v1` Canonical Cell Encoding

Every cell value hashed for `K02` (duplicate detection), `K14` (source integrity), `K24` (record-level reconciliation), or `K29`/`K30` (target range state) MUST be encoded as a UTF-8 byte sequence using exact type prefixes so distinct Excel types can never collide:

| Cell Type | Prefix | Canonical Payload | Notes |
|---|---|---|---|
| Empty / Null | `E:` | *(empty)* | Blank string `""` in Excel is `T:0:`, distinct from `Empty` (`E:`). |
| Boolean | `B:` | `1` (True) or `0` (False) | Never serialized as `-1` or `1` numeric (`N:`). |
| Excel Error | `X:` | Uppercase trimmed error token (`#N/A`, `#DIV/0!`, `#VALUE!`, `#REF!`, `#NAME?`, `#NUM!`, `#NULL!`) | Preserves exact error category. |
| Date / DateTime | `D:` | `YYYY-MM-DD` (midnight) or `YYYY-MM-DDTHH:MM:SS` (with time) | Distinct from `N:` so Excel serial numbers (e.g., `46282`) cannot collide with dates (`2026-09-17`). |
| Number / Decimal | `N:` | Base-10 canonical string, `.` decimal dot, no grouping separators, `-0` normalized to `0`, no trailing fractional zeros (and no `.` if integer) | Computed via exact `Decimal` in Python and `CDec`/`Currency` formatting in VBA (never IEEE-754 float `Str$` truncation). |
| Text | `T:` | `<utf8_byte_length>:<raw_utf8_text>` | Length prefix prevents delimiter collision; preserves leading zeros (`00123`) and 16+ digit strings (`123456789012345678`) verbatim. |
| Formula | `F:` | `<utf8_byte_length>:<canonical_r1c1_formula>` | Used when `transfer_mode = "formula_restricted"`. |

### 2.2 `CJSON-R2` Canonical JSON

Used to compute deterministic `plan_hash`, `policy_snapshot_hash`, `manifest_hash`, `evidence_hash`, and `event_hash`:

1. Encode as **UTF-8 without BOM**.
2. Sort all object keys lexicographically by Unicode code point (equivalent to UTF-8 byte order for BMP/supplementary characters).
3. Emit zero insignificant whitespace: `,` between items and `:` after keys.
4. Escape only required JSON characters (`\"`, `\\`, `\b`, `\f`, `\n`, `\r`, `\t`, and lowercase `\uXXXX` for `< 0x20`); emit valid non-ASCII UTF-8 characters (including Turkish `İıŞşĞğÜüÖöÇç`) directly (`ensure_ascii=false`).
5. Encode all monetary/decimal quantities as canonical decimal strings (`"448750.5"`, `"0.005"`), never JSON floating-point literals. Normalize `-0` to `0`.
6. Hash the exact UTF-8 byte sequence using **SHA-256**, represented as **64 lowercase hex digits**.

*(Legacy CRC-32/IEEE `C2=`, `CRC32=`, and `n=` formats remain supported strictly read-only for backward verification of pre-v2.0 `Gecmis` entries.)*

---

## 3. Explicit Data Semantics & Edge-Case Rules

| Domain Concept | Binding Rule in Reconcilia v2.0 |
|---|---|
| **Nulls vs. Blanks** | In `R2-CELL-v1`, `Empty`/missing cell = `E:`, zero-length string `""` = `T:0:`. In `K04` completeness checks, both `Empty` and whitespace-only strings (`Trim$(s) = ""`, including `ChrW(160)` NBSP) count as blank. In `A4` development triangles, unobserved/missing cells MUST remain explicit `null`, **never** coerced to `0`. |
| **Excel Errors** | `#N/A`, `#DIV/0!`, `#VALUE!`, `#REF!`, `#NAME?`, `#NUM!`, `#NULL!` are typed `ERROR` (`X:`). They MUST be rejected (`BLOCK`) by `K19` in numeric/amount/date/key columns during preflight—never silently ignored or crashed upon mid-write. |
| **Dates & DateTimes** | Must validate calendar validity (rejecting `"99.99.9999"` or Feb 30). Excel `1900` leap-year serial anomaly (serial `60` = invalid 1900-02-29) is flagged as invalid date. `vbDate` values in numeric/amount columns are **rejected** (`K19`), never silently converted to ~46000 serial numbers. |
| **Booleans** | `True`/`False` are typed `BOOLEAN` (`B:1`/`B:0`). Rejected (`K19`) in numeric/amount columns (preventing VBA `IsNumeric(True)` -> `-1` corruption). |
| **Leading Zeros & 16+ Digit IDs** | Any column matching identifier roles (`key_cols`, policy/claim IDs) or containing leading-zero digits (`^0[0-9]+`) or `>=16` consecutive digits MUST be typed `TEXT` (`preserve_text_code = true`), stored with `NumberFormat = "@"` in Excel and `Utf8`/`String` in Polars/XlsxWriter (never `Int64`/`Float64`). |
| **Formula Caches** | Inspect/Studio read via `fastexcel`/Calamine reads Excel's cached value when present; if a formula cell has no cached value (dirty cache), Studio MUST report `ERROR`/untrusted cache rather than assuming `0`. In `value_only` mapping mode, cached values are validated against `K19`/`K05` and written as values; in `formula_restricted` mode, `K21` blocks external workbook links (`[...]`), DDE, `WEBSERVICE`, and `HYPERLINK`. |
| **Duplicate Headers** | Normalized headers (`Turkish-aware folding + whitespace collapse`) appearing multiple times on the header row are disambiguated by left-to-right `duplicate_ordinal` (`1, 2, ...`) in both `dataset_schema` and `mapping_plan`. Blank headers are rejected in mapped positions. |
| **Row Ordering** | Source rows retain their exact 1-based physical row order after filtering; `mapping_plan.row_alignment_policy` is fixed to `"strict_lockstep"`. Multi-column record integrity (`K24`) hashes records in physical row order. |
| **Signed Values** | Negative amounts (e.g., salvage/subrogation recoveries or reserve releases) are valid signed `Decimal` values (`-1234.56`), preserved cleanly by `K07`/`K13` and explicitly distinguished from `-0` (`0`). |
| **Currencies** | Configured via `CurrencyPolicy` (`ISO-4217` 3-letter uppercase, minor-unit scale e.g., `TRY:2`, `USD:2`, `EUR:2`, `JPY:0`). `allow_implicit_fx` is fixed to `false`. Mixed currencies without `group_by_currency` are hard-blocked (`K18`). |
| **Decimal Precision & Overflow** | Studio executes all financial math in Python `decimal.Decimal` (`prec >= 28`). Excel executes monetary summation in `Decimal` (`Variant`/`CDec`) or scaled integer/`Currency` (`<= 4` dp, `|x| < 900,000,000,000,000` guarded before `CCur`). `Double` arithmetic is **prohibited** for financial totals, differences, and reconciliation tolerances. |
| **Rounding Policy** | Default `HALF_UP` (commercial/actuarial currency standard) at currency `minor_unit_scale` when explicit rounding is configured, or `EXACT_NO_ROUNDING` for read-back reconciliation (`K07`/`K13`) against `reconciliation_tolerance` (`0.00 <= tol <= 0.01`). Banker's rounding (`HALF_EVEN`) is supported only when explicitly selected in `FinancialPrecisionPolicy`. |
| **Measured vs. Unavailable** | `ControlEvaluationBundle` strictly separates `PASS`/`WARN`/`BLOCK` (measured) from `NOT_RUN`, `NOT_APPLICABLE` (requires non-null `na_justification`), and `ERROR`. `NOT_RUN` and `ERROR` NEVER contribute to `PASS` or `quality_score_measured`; `quality_score_measured` is `null` if zero weighted controls executed. |
