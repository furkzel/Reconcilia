[CmdletBinding()]
param(
    [string]$BundleDir = ".local/dist/release",
    [string]$WheelhouseDir = ".local/dist/wheelhouse",
    [string]$XlsmPath = ".local/build/Reconcilia_Excel_v2.0.xlsm",
    [string]$MacroFreeXlsxPath = "",
    [string]$MacrosZipPath = "",
    [string]$Version = "2.0.0rc4",
    [switch]$AllowDirty
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$RepoRoot = (Resolve-Path (Join-Path $PSScriptRoot "..")).Path
$BundleAbs = if ([IO.Path]::IsPathRooted($BundleDir)) { $BundleDir } else { Join-Path $RepoRoot $BundleDir }
$WheelAbs = if ([IO.Path]::IsPathRooted($WheelhouseDir)) { $WheelhouseDir } else { Join-Path $RepoRoot $WheelhouseDir }
$XlsmAbs = if ([IO.Path]::IsPathRooted($XlsmPath)) { $XlsmPath } else { Join-Path $RepoRoot $XlsmPath }

if (-not $AllowDirty) {
    $Dirty = (& git -C $RepoRoot status --porcelain)
    if ($Dirty) {
        throw "Refusing Build-ReleaseBundle on dirty git tree (pass -AllowDirty only for scratch tests)."
    }
}

if (-not (Test-Path $WheelAbs)) { throw "Wheelhouse missing: $WheelAbs" }
if (-not (Test-Path $XlsmAbs)) { throw "Built .xlsm missing: $XlsmAbs" }

if (Test-Path -LiteralPath $BundleAbs) {
    throw "Bundle destination already exists. Choose a new directory: $BundleAbs"
}
New-Item -ItemType Directory -Force -Path (Join-Path $BundleAbs "wheelhouse") | Out-Null
New-Item -ItemType Directory -Force -Path (Join-Path $BundleAbs "portal") | Out-Null

Copy-Item -Force (Join-Path $WheelAbs "*.whl") (Join-Path $BundleAbs "wheelhouse")
Copy-Item -Force $XlsmAbs (Join-Path $BundleAbs "Reconcilia_Excel_v2.0.xlsm")
if (-not [string]::IsNullOrWhiteSpace($MacroFreeXlsxPath) -and (Test-Path $MacroFreeXlsxPath)) {
    Copy-Item -Force $MacroFreeXlsxPath (Join-Path $BundleAbs "Reconcilia_Excel_v2.0_makrosuz.xlsx")
}
if (-not [string]::IsNullOrWhiteSpace($MacrosZipPath) -and (Test-Path $MacrosZipPath)) {
    Copy-Item -Force $MacrosZipPath (Join-Path $BundleAbs "Reconcilia_Excel_v2.0_makrolar.zip")
}
Copy-Item -Force (Join-Path $PSScriptRoot "Install-ReconciliaStudio.ps1") $BundleAbs
Copy-Item -Force (Join-Path $PSScriptRoot "Install-ReconciliaExcel.ps1") $BundleAbs
if (Test-Path (Join-Path $PSScriptRoot "Run-ReconciliaStudio.cmd")) {
    Copy-Item -Force (Join-Path $PSScriptRoot "Run-ReconciliaStudio.cmd") $BundleAbs
}
if (Test-Path (Join-Path $PSScriptRoot "Check-ReconciliaEnvironment.ps1")) {
    Copy-Item -Force (Join-Path $PSScriptRoot "Check-ReconciliaEnvironment.ps1") $BundleAbs
}
$SigVerify = Join-Path $RepoRoot "tools/Verify-ReleaseSignatures.ps1"
if (Test-Path $SigVerify) {
    Copy-Item -Force $SigVerify $BundleAbs
}
Copy-Item -Force (Join-Path $PSScriptRoot "requirements-lock.txt") $BundleAbs
Copy-Item -Force (Join-Path $PSScriptRoot "sbom.cdx.json") $BundleAbs
Copy-Item -Force (Join-Path $PSScriptRoot "THIRD_PARTY_LICENSES.md") $BundleAbs

foreach ($pf in @("index.html", "app.js", "styles.css", "manifest.json")) {
    $srcPf = Join-Path $RepoRoot (Join-Path "portal" $pf)
    if (Test-Path $srcPf) { Copy-Item -Force $srcPf (Join-Path $BundleAbs "portal") }
}

$Files = Get-ChildItem -Recurse -File $BundleAbs | Where-Object { $_.Name -notin @("SHA256SUMS.txt", "release_manifest.json") } | Sort-Object FullName
$BundleRoot = (Resolve-Path -LiteralPath $BundleAbs).Path.TrimEnd('\')
$Sums = foreach ($f in $Files) {
    $h = (Get-FileHash -Algorithm SHA256 $f.FullName).Hash.ToLowerInvariant()
    $rel = $f.FullName.Substring($BundleRoot.Length + 1).Replace('\', '/')
    "$h  $rel"
}
$SumsPath = Join-Path $BundleAbs "SHA256SUMS.txt"
$Sums | Set-Content -Encoding utf8 $SumsPath
$SumsSha256 = (Get-FileHash -Algorithm SHA256 $SumsPath).Hash.ToLowerInvariant()

$VbaSigned = $false
Add-Type -AssemblyName System.IO.Compression.FileSystem
$zip = [System.IO.Compression.ZipFile]::OpenRead($XlsmAbs)
try {
    $VbaSigned = ($zip.Entries | Where-Object { $_.FullName -eq "xl/vbaProjectSignature.bin" } | Measure-Object).Count -gt 0
} finally {
    $zip.Dispose()
}

$Commit = (& git -C $RepoRoot rev-parse HEAD).Trim()
$TreeHash = (& git -C $RepoRoot rev-parse "HEAD^{tree}").Trim()
$Manifest = [ordered]@{
    product = "Reconcilia"
    version = $Version
    git_commit = $Commit
    git_tree_hash = $TreeHash
    supported_python = @("3.12-win_amd64", "3.13-win_amd64")
    xlsm_vba_signed = $VbaSigned
    sha256sums_sha256 = $SumsSha256
    created_at_utc = (Get-Date).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")
    artifacts = $Files.Count
    publication_authorized = $false
}
$Manifest | ConvertTo-Json -Depth 4 | Set-Content -Encoding utf8 (Join-Path $BundleAbs "release_manifest.json")

Write-Host "Release bundle $Version assembled at $BundleAbs ($($Files.Count) files hashed, commit=$Commit)"
