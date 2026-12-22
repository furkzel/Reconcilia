# Reconcilia 3.0.1

**Reconcile actuarial spreadsheets from mapping to verified delivery.** Keep identifiers intact, review warnings before writing and see exactly how many rows reached the destination.

[Release files](../../releases/tag/v3.0.1) · [Install and maintain](docs/operations/INSTALLATION_USER.md) · [PyPI](https://pypi.org/project/reconcilia-studio/) · [License](LICENSE_NOTICE.md)

![Studio showing a verified synthetic transfer of 100 records](portal/assets/screens/studio-preflight.png)

| Choose | When you need | Distribution |
|---|---|---|
| Studio | A native desktop workflow, saved sets, independent read-back, local audit and recovery | Windows x64 Python package or TXT kit and approved wheels |
| Excel | A workbook-native workflow with VBA controls, history and analysis | Independent TXT source kit for authorized preparation in Windows Excel |

Real SMB/UNC acceptance is **NOT_RUN — OWNER DEFERRED**. Validate the intended share with disposable files before operational use. Use the offline kit until the owner publishes 3.0.1 on PyPI.

## Start with a copy

Use 64-bit Windows CPython 3.12, 3.13 or 3.15 in an isolated environment. Version 3.14 is excluded.

```text
python -B -m pip install --upgrade reconcilia-studio==3.0.1
reconcilia-studio-gui
```

If the project is not listed yet, verify the Studio TXT archive and wheels.zip against the release checksums. Extract wheels into a folder named wheels beside the extracted Studio folder and run `python -B Reconcilia.txt`. Excel users follow the [source preparation instructions](docs/operations/INSTALLATION_USER.md#excel-source-edition). Managed Excel deployments require RT-25 signing and approval.

## Follow the evidence

1. Choose a saved set or map source and target fields. Review the period, currency, amount and text identifiers.
2. Run preflight. Resolve blockers and justify accepted warnings. Confirm the target before writing.
3. Inspect the verified receipt and compare eligible, written and verified rows. Use History for recovery.

![Studio overview after a synthetic transfer](portal/assets/screens/studio-overview.png)

A7 shows receipt evidence. A8 reads audit history. Other Studio templates describe the selected source, not a historical reconstruction. Open a closed target as a separate source for a current snapshot. Interpret triangles and exposure only with compatible inputs.

[Quick start · TR / EN / FR](docs/operations/TEAM_QUICK_START.md) · [Team operations](docs/operations/TEAM_OPERATIONS.md) · [Third-party terms](NOTICE.md) · [Changes](CHANGELOG.md)

Proprietary, all rights reserved. Internal evaluation only. [Keep using v2.0.1](../../releases/tag/v2.0.1) with its [original instructions](docs/operations/INSTALLATION_2.0.1.md). Version 3 uses separate state and does not migrate legacy records.

## Network Drive Compatibility

Keep Studio, its workspace and the Excel control workbook on a fixed local disk. Use only authorized, tested Windows SMB shares through a mapped drive or UNC path with one writer per target. Both editions use the current Windows session and the same exclusive sidecar. The share must expose Win32 file identity and SMB protocol information, enforce sharing modes and allow same-directory staging and replacement for Studio. Avoid cloud sync, WebDAV, redirected links and coauthoring. A sidecar cannot exclude unrelated writers or guarantee server atomicity. After a disconnect preserve journals and backups, check the persisted workbook and resolve any uncertain transaction before retrying. Never delete a lock to force access.

After publication in the existing PyPI project, run `python -B -m pip install --upgrade reconcilia-studio==3.0.1` in the dedicated environment. Close Studio and back up the full v3 workspace before updating. For rollback use a separate environment pinned to `reconcilia-studio==3.0.0` with an isolated copy of the corresponding backup. Offline installations use only the verified kit and wheelhouse. Keep v2.0.1 separate.
