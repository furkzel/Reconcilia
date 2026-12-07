# Agent & Contributor Operating Rules — Reconcilia

1. **Windows & PowerShell Native:** All scripts and tests must work natively on Windows PowerShell 7 without WSL, Docker, or admin rights. Always run Python with `python -B` (no `__pycache__` clutter) and do not alter global Python or `PATH`.
2. **Isolated Environments Only:** Install third-party packages only inside `.local/` or project `.venv` directories (ignored by `.gitignore`). Never commit wheels, `.xlsm`, `.xlsx`, `.zip`, or `.png` build artifacts, except the 6 explicitly allowlisted, metadata-stripped synthetic PNG screenshots under `portal/assets/screens/` validated by `scripts/check_repo_hygiene.py`.
3. **Offline & OPSEC Discipline:** Never upload data, add telemetry, hardcode local machine user paths (`<USERPROFILE>\...`), personal usernames, real insurer/customer records, or internal prompts into tracked files.
4. **Contract-First Cross-Engine Parity:** Any data-handling, control (`K01`–`K30`), precision, or analytical (`A1`–`A9`) change must align with `contracts/schemas/*.schema.json` and pass three-way parity (`Reference Oracle == Studio == Excel`).
5. **Honest Verification Only:** Only report tests as passing if executed after the final edit with observed outputs. Never re-enable false-green gates like `lo_compile.py`.
6. **Required Portable Checks Before Any Commit:**
   - `python -B editions/excel/tools/build.py --check`
   - `unittest` (`test_source_checks`, `test_vba_lint`, `test_karma_model`)
   - `python -B -m unittest verification/contracts/test_contracts_valid.py -v`
   - `python -B scripts/check_repo_hygiene.py`
