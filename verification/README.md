# Reconcilia Verification Suite (`verification/`)

- `contracts/`: Portable stdlib-only schema, `K01`–`K30` catalog, and canonical SHA-256 vector tests (`test_contracts_valid.py`).
- `legacy_regression/`: Preserved legacy CRC-32 model checks (`test_karma_model.py`).
- `oracle/`: Scaffold for the independent pure-stdlib Reference Oracle (`WP-01`) and three-way parity checks (`Oracle == Studio == Excel`, `WP-09`).
