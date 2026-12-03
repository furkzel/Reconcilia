# Corporate Signing & Release Verification Workflow (`RT-25`)

Reconcilia keeps **external publication blocked (`publication_authorized = false`)** whenever VBA macro projects or release PowerShell installers lack valid trusted signatures from the organization's Code Signing Authority.

---

## 1. Threat & Gate Principle

- **Never rely solely on OOXML structure presence:** Checking only whether `xl/vbaProjectSignature.bin` exists inside an `.xlsm` ZIP archive is insecure (a self-signed, expired, revoked, untrusted, or tampered binary stream would pass).
- **Mandatory Dual Verification (`tools/Verify-ReleaseSignatures.ps1`):**
  1. **PowerShell Installers (`*.ps1`):** Validates `Get-AuthenticodeSignature` `Status == "Valid"`, non-expired `SignerCertificate`, and optional `-ExpectedPublisherSubject` / `-ExpectedThumbprint`.
  2. **Excel Macro Workbook (`*.xlsm`):** Checks both `xl/vbaProjectSignature.bin` stream presence AND Windows Office SIP `Get-AuthenticodeSignature` status AND live Excel COM `Workbook.VBASigned == True` before trusting the signature.

---

## 2. Organizational Signing Procedure (To Execute on Dedicated Signing Host)

1. Build exact-commit artifacts on the release build host:
   - `Reconcilia_Excel_v2.0_RC3.xlsm` via `editions/excel/tools/build.py --new`
   - Offline wheelhouse + bundle via `packaging/Build-Wheelhouse.ps1` and `packaging/Build-ReleaseBundle.ps1`
2. Sign PowerShell scripts (`Install-ReconciliaStudio.ps1`, `Install-ReconciliaExcel.ps1`, `Verify-ReleaseSignatures.ps1`, `Check-ReconciliaEnvironment.ps1`) with an RFC 3161 timestamp server using `Set-AuthenticodeSignature`:
   ```powershell
   $cert = Get-ChildItem Cert:\CurrentUser\My -CodeSigningCert | Select-Object -First 1
   Get-ChildItem .\.local\dist\release-rc3 -Filter *.ps1 -Recurse | ForEach-Object {
       Set-AuthenticodeSignature -FilePath $_.FullName -Certificate $cert -TimestampServer "http://timestamp.digicert.com" -HashAlgorithm SHA256
   }
   ```
3. Sign the VBA Project inside `Reconcilia_Excel_v2.0_RC3.xlsm`:
   - Install Microsoft Office Subject Interface Package (SIP) and sign with `signtool sign /fd SHA256 /tr http://timestamp.digicert.com /td SHA256 /n "<Org Code Signing CN>" Reconcilia_Excel_v2.0_RC3.xlsm`, **or** apply the enterprise code-signing certificate inside Excel VBE (`Tools -> Digital Signature`) on the protected signing workstation (with Azure/Enterprise Root CA trusted across corporate endpoints).
4. Recompute `SHA256SUMS.txt` and `release_manifest.json` (`xlsm_vba_signed = true`), update `EXTERNAL_ACCEPTANCE_MANIFEST.json`, and run the fail-closed verifier:
   ```powershell
   .\tools\Verify-ReleaseSignatures.ps1 -BundleDir .\.local\dist\release-rc3 -ExpectedPublisherSubject "CN=<Org>"
   .\tools\Publish-ApprovedRelease.ps1 -BundleDir .\.local\dist\release-rc3 -AcceptanceManifestPath .\path\to\EXTERNAL_ACCEPTANCE_MANIFEST.json -ConfirmPublish -ApprovalToken "<CHANGE_TICKET>"
   ```

---

## 3. Current Status (`RT-25`)

No corporate Authenticode or VBA code-signing certificate is provisioned on the local build workstation. Accordingly, `RT-25` remains **OPEN (External Organizational Blocker)**, no fake/self-signed corporate certificates are generated, and `Publish-ApprovedRelease.ps1` fails closed unless `-AllowUnsignedInternalDryRun` (incompatible with `-ConfirmPublish`) is explicitly passed for internal dry-runs.
