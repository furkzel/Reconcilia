# Reconcilia v2.0 Shared Domain Contracts

This directory contains the versioned (`2.0.0`), machine-readable contracts shared by **Reconcilia Excel** (VBA) and **Reconcilia Studio** (Python).

## Layout

- `schemas/*.schema.json`: 14 JSON Schema Draft 2020-12 definitions governing identity, schema, mapping plans, profiles, period semantics, financial precision, currency handling, transaction states, approval manifests, controls, audit events, recovery metadata, and analytical outputs.
- `catalog/controls_k01_k30.json`: Canonical catalog of all 30 controls (`K01`–`K30`) conforming to `control_definition.schema.json`.
- `vectors/canonical_hash_vectors.json`: Deterministic cross-engine test vectors for `R2-CELL-v1` cell serialization and `CJSON-R2` canonical JSON + SHA-256 hashing.

## Canonical Serialization Summary

- **`R2-CELL-v1`**: Type-prefixed canonical cell encoding distinguishing `E:` (empty), `B:` (boolean), `X:` (Excel error), `D:` (ISO-8601 date/datetime), `N:` (base-10 decimal string, `-0` normalized to `0`), `T:<utf8_byte_len>:<text>`, and `F:<utf8_byte_len>:<r1c1_formula>`.
- **`CJSON-R2`**: UTF-8 (no BOM), lexicographically sorted keys, minimal separators `("," , ":")`, `ensure_ascii=false`, decimal quantities encoded as canonical strings.

## Validation

Run the portable contract validation suite from the repository root:

```powershell
python -B -m unittest verification/contracts/test_contracts_valid.py -v
```
