# Reconcilia Studio 3.0.1

Transfer actuarial workbooks on Windows with a reviewable record of what changed. Map fields, preserve text identifiers, check warnings and reconcile written values against an independent read-back. Save recurring configurations and inspect receipts or recovery history locally.



For internal evaluation on Windows x64. Follow local policy for every source, wheel and macro. Never disable security controls. The TXT kits contain readable source. Only wheels.zip contains binary dependencies.

## Install

Use a dedicated environment with approved 64-bit CPython 3.12, 3.13 or 3.15. Skip 3.14. If [PyPI](https://pypi.org/project/reconcilia-studio/) has no listing yet, use the offline release.

```powershell
python -B -m venv .venv
.\.venv\Scripts\python.exe -B -m pip install --upgrade reconcilia-studio==3.0.1
.\.venv\Scripts\reconcilia-studio-gui.exe
```

Use `reconcilia-studio --help` for automation. The desktop application uses the local Reconcilia/Workspace-v3 directory under Local App Data. A7 displays receipt evidence. Other workbook templates analyze the selected source. The independent Excel VBA source and separate offline kits are distributed through the official Reconcilia GitHub releases.

Proprietary. All rights reserved. Internal evaluation only. See the bundled license and third-party notices.

## Network Drive Compatibility

Keep Studio, its workspace and the Excel control workbook on a fixed local disk. Use only authorized, tested Windows SMB shares through a mapped drive or UNC path with one writer per target. Both editions use the current Windows session and the same exclusive sidecar. The share must expose Win32 file identity and SMB protocol information, enforce sharing modes and allow same-directory staging and replacement for Studio. Avoid cloud sync, WebDAV, redirected links and coauthoring. A sidecar cannot exclude unrelated writers or guarantee server atomicity. After a disconnect preserve journals and backups, check the persisted workbook and resolve any uncertain transaction before retrying. Never delete a lock to force access.

After publication in the existing PyPI project, run `python -B -m pip install --upgrade reconcilia-studio==3.0.1` in the dedicated environment. Close Studio and back up the full v3 workspace before updating. For rollback use a separate environment pinned to `reconcilia-studio==3.0.0` with an isolated copy of the corresponding backup. Offline installations use only the verified kit and wheelhouse. Keep v2.0.1 separate.
