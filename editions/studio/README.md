# Reconcilia Studio 3.0.0

Transfer actuarial workbooks on Windows with a reviewable record of what changed. Map fields, preserve text identifiers, check warnings and reconcile written values against an independent read-back. Save recurring configurations and inspect receipts or recovery history locally.



For internal evaluation on Windows x64. Follow local policy for every source, wheel and macro. Never disable security controls. The TXT kits contain readable source. Only wheels.zip contains binary dependencies.

## Install

Use a dedicated environment with approved 64-bit CPython 3.12, 3.13 or 3.15. Skip 3.14. If [PyPI](https://pypi.org/project/reconcilia-studio/) has no listing yet, use the offline release.

```powershell
python -B -m venv .venv
.\.venv\Scripts\python.exe -B -m pip install reconcilia-studio==3.0.0
.\.venv\Scripts\reconcilia-studio-gui.exe
```

Use `reconcilia-studio --help` for automation. The desktop application uses the local Reconcilia/Workspace-v3 directory under Local App Data. A7 displays receipt evidence. Other workbook templates analyze the selected source. The independent Excel VBA source and separate offline kits are distributed through the official Reconcilia GitHub releases.

Proprietary. All rights reserved. Internal evaluation only. See the bundled license and third-party notices.
