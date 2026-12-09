# Offline Package & Air-Gapped Installation Verification — Reconcilia v2.0.1

## v2.0.1 Release Package Verification

Release assets (URL pattern `https://github.com/<owner>/Reconcilia/releases/download/v2.0.1/<file>`):

Assets: `Reconcilia-Excel-2.0.1-TXT.zip`, `Reconcilia-Studio-2.0.1-TXT.zip`, `wheels.zip`, `SHA256SUMS.txt`, `CHANGELOG.txt`. Sizes and SHA-256 values are not repeated here because this document ships inside the archives it would describe.

The authoritative sizes and hashes are the values in the published `SHA256SUMS.txt`. Verify an air-gapped installation as follows, using only the two Studio archives, on Windows x64 CPython 3.12, 3.13 or 3.15 (3.14 is rejected):

```powershell
$root = "$HOME\Work"
Get-FileHash "$root\Reconcilia-Studio-2.0.1-TXT.zip", "$root\wheels.zip" -Algorithm SHA256
Get-Content "$root\SHA256SUMS.txt"
Expand-Archive -LiteralPath "$root\Reconcilia-Studio-2.0.1-TXT.zip" -DestinationPath "$root\Reconcilia"
Expand-Archive -LiteralPath "$root\wheels.zip" -DestinationPath "$root\wheels"
python -B "$root\Reconcilia\Reconcilia.txt" --check --wheelhouse "$root\wheels" --lang en
python -B "$root\Reconcilia\Reconcilia.txt" --wheelhouse "$root\wheels" --lang en
```

Upgrade from 2.0.0: extract the 2.0.1 archives into new folders and run `python -B "<new folder>\Reconcilia.txt" --repair --wheelhouse "<new wheels folder>" --lang en`. The workspace and history are preserved, and 2.0.0 ledgers were verified to remain readable and undoable. Recorded results of the 2.0.1 offline installation run (candidate built from the release commit, isolated `--install-dir`, extracted wheelhouse, no network): `--install-only` and `--check` succeeded on Windows x64 CPython 3.12.12, 3.13 and 3.15.2; a 2.0.0 installation was upgraded with `--repair`, the 2.0.0 ledger and report stayed readable, the audit chain verified and a 2.0.0 transfer was undone with verification.

The sections below are the historical record of the original `2.0.0rc1` packaging run and are kept unchanged as evidence of that run; they do not describe the 2.0.1 assets.

---

## Packaging & SBOM Artifacts

- **Pinned Dependencies:** `packaging/requirements-lock.txt` (`et-xmlfile==2.0.0`, `fastexcel==0.21.0`, `openpyxl==3.1.5`, `polars==2.2.0`, `polars-runtime-32==2.2.0`, `pyside6-essentials==6.12.1`, `shiboken6==6.12.1`, `xlsxwriter==3.3.5`)
- **CycloneDX SBOM:** `packaging/sbom.cdx.json`
- **License Inventory:** `packaging/THIRD_PARTY_LICENSES.md`
- **Wheelhouse & Release Bundle Scripts:** `packaging/Build-Wheelhouse.ps1`, `packaging/Build-ReleaseBundle.ps1`, `packaging/Install-ReconciliaStudio.ps1`, `packaging/Install-ReconciliaExcel.ps1`, `packaging/Test-OfflineInstall.ps1`

## Verified Offline Installation (`--no-index`)

Commands executed:
1. `& packaging/Build-Wheelhouse.ps1` -> built `.local/dist/wheelhouse/reconcilia_studio-2.0.0rc1-py3-none-any.whl` and downloaded 8 pinned runtime wheels (`exit 0`).
2. `& packaging/Build-ReleaseBundle.ps1` -> assembled `.local/dist/release/` with 15 SHA-256 checksummed files (`SHA256SUMS.txt` + `release_manifest.json`, `Reconcilia_Excel_v2.0.xlsm` SHA-256 `9d439ff06885ec1f617105a9c8d2ceaafab3e1ab7fb741256fbbb49a537b5c85`, `exit 0`).
3. `& packaging/Test-OfflineInstall.ps1` -> created isolated `.local/test-offline-venv`, installed `reconcilia-studio` strictly offline using `pip install --no-index --find-links .local/dist/release/wheelhouse`, verified `reconcilia-studio.exe` (`--help`, `inspect`, `preflight`, `transfer`, `audit-verify`), and cleaned up temporary artifacts:

```text
Successfully installed PySide6-Essentials-6.12.1 XlsxWriter-3.3.5 et-xmlfile-2.0.0 fastexcel-0.21.0 openpyxl-3.1.5 polars-2.2.0 polars-runtime-32-2.2.0 reconcilia-studio-2.0.0rc1 shiboken6-6.12.1
Reconcilia Studio installed cleanly offline into C:\Dev\Reconcilia\.local\test-offline-venv
OFFLINE INSTALL & CLI VERIFICATION PASSED
```
