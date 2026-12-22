# Install Reconcilia 3.0.1

For internal evaluation on Windows x64. Follow local policy for every source, wheel and macro. Never disable security controls. The TXT kits contain readable source. Only wheels.zip contains binary dependencies.

## Studio online

Use a dedicated environment with approved 64-bit CPython 3.12, 3.13 or 3.15. Skip 3.14. Until 3.0.1 appears on [PyPI](https://pypi.org/project/reconcilia-studio/), use the [offline release](../../../../releases/tag/v3.0.1).

```powershell
python -B -m venv .venv
.\.venv\Scripts\python.exe -B -m pip install --upgrade reconcilia-studio==3.0.1
.\.venv\Scripts\reconcilia-studio-gui.exe
```

## Studio offline

Compare SHA-256 for Reconcilia-Studio-3.0.1-TXT.zip and wheels.zip with SHA256SUMS.txt from the same official release. Use Get-FileHash or your approved verification tool. Extract the Studio kit to a fresh local folder. Extract the approved wheel archive into a folder named wheels beside the extracted Studio folder (kit/Reconcilia.txt and wheels/*.whl). Keep all license files. From the kit directory run the following commands with the approved interpreter including venv and pip.

```text
python -B Reconcilia.txt --check
python -B Reconcilia.txt
```

Repeat the second command to launch. Use --lang en, tr or fr. If wheels are elsewhere pass --wheelhouse with the extracted directory. Use --install-only for setup and --version for kit version. Setup checks hashes and installs offline. No compiler, Git or administrator access is required.

## State and recovery

The offline runtime uses %LOCALAPPDATA%\Reconcilia\Studio-v3. Offline Studio keeps its history, sets, settings and recovery in Studio-v3\workspace. PyPI Studio uses %LOCALAPPDATA%\Reconcilia\Workspace-v3. Choose one channel per workflow. Histories are independent. A custom offline --install-dir uses its own workspace subdirectory. Use an explicit --workspace for development. Never point either path at legacy Studio or a shared drive. Keep v2.0.1 installed separately. No automatic migration. Review compatible sets individually before import and rerun preflight. Never edit the same target concurrently.

Close both applications before backing up the entire workspace, including SQLite sidecars, journals and backups. Back up workbooks separately. Resolve interrupted transactions in History before changes. Keep the prior kit. Use --repair with the approved wheelhouse for the same v3 kit after backup. Never delete runtime generations or replace a live database to clear an error. Restore only to an isolated location with authorized assistance and verify target hashes first.

## Excel source edition

Verify Reconcilia-Excel-3.0.1-TXT.zip. Only an authorized preparer should work on a fresh local evaluation workbook. Restore the original filenames inside vba by removing the final .txt suffix. In desktop Excel for Windows create an XLSM with a Panel sheet. In the VBA editor import Sozluk.cls and every standard .bas module. Put only the code bodies of Panel.cls and ThisWorkbook.cls in the corresponding sheet and workbook code panes, excluding export headers and Attribute lines. Compile VBAProject, run SifirdanKur and save. Reopen and test with synthetic files. Preserve source copies. Managed use requires RT-25 signing and organizational approval. There is no signed workbook in this release.

## First transfer

Select source and target sheets, map identifiers as text and choose the amount and currency roles. Review filters, period, checks and corrections. Confirm only the intended write. Compare read, excluded, eligible, written and verified rows and the per-measure reconciliation. Export the receipt before sharing any review evidence.

Studio A7 shows a verified receipt. A8 uses audit events. Other templates read the selected source, including rows outside a transfer. For a current target snapshot open the closed target separately as a source for analysis only. Rerun after changes. Historical row profiles are unavailable. For A3 use key and pivot column. For A4 use incremental data and enter the observation cutoff explicitly. Estimates are model outputs. For A9 select a claim identifier only for claims. Leave it blank for row counts. The GUI has no exposure denominator. Use CLI --exposure-col only with validated exposure at the supported grain, counted once per key per month. Keep currencies and measures separate. CSV has no cell types. Import codes as text or use the XLSX receipt for exact values.

## Network Drive Compatibility

Keep Studio, its workspace and the Excel control workbook on a fixed local disk. Use only authorized, tested Windows SMB shares through a mapped drive or UNC path with one writer per target. Both editions use the current Windows session and the same exclusive sidecar. The share must expose Win32 file identity and SMB protocol information, enforce sharing modes and allow same-directory staging and replacement for Studio. Avoid cloud sync, WebDAV, redirected links and coauthoring. A sidecar cannot exclude unrelated writers or guarantee server atomicity. After a disconnect preserve journals and backups, check the persisted workbook and resolve any uncertain transaction before retrying. Never delete a lock to force access.

After publication in the existing PyPI project, run `python -B -m pip install --upgrade reconcilia-studio==3.0.1` in the dedicated environment. Close Studio and back up the full v3 workspace before updating. For rollback use a separate environment pinned to `reconcilia-studio==3.0.0` with an isolated copy of the corresponding backup. Offline installations use only the verified kit and wheelhouse. Keep v2.0.1 separate.
