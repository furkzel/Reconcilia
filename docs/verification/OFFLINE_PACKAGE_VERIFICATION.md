# Offline Package & Air-Gapped Installation Verification — Reconcilia v2.0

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
