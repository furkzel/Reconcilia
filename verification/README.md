# Reconcilia Verification Suite (`verification/`)

- `contracts/`: Portable stdlib-only schema, `K01`–`K30` catalog, and canonical SHA-256 vector tests (`test_contracts_valid.py`).
- `legacy_regression/`: Preserved legacy CRC-32 model checks (`test_karma_model.py`).
- `oracle/`: Scaffold for the independent pure-stdlib Reference Oracle (`WP-01`) and three-way parity checks (`Oracle == Studio == Excel`, `WP-09`).

## Native candidate selection on Windows

Run the native suites in an authorized Excel session, using a newly built workbook from the commit under review. Bind both the workbook and interpreter to the parity process. A missing explicitly selected file fails the run.

```powershell
$env:RECONCILIA_XLSM = (Resolve-Path '<candidate.xlsm>').Path
$env:RECONCILIA_EXCEL_PYTHON = (Resolve-Path '<pywin32-enabled python.exe>').Path
$studioPython = '<Studio test environment python.exe>'
& $studioPython -B -m pytest -p no:cacheprovider verification/parity -v -rs
```

The contention checks use disposable synthetic targets and independent native processes. The portable Studio check verifies that replacing target bytes does not release the sidecar lock. The Windows parity check verifies that Excel and Studio exclude each other through the same sidecar. These checks cover local storage. Shared writes require separate multi-host SMB and network interruption evidence.
