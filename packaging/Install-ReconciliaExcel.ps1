[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$DestinationDir,
    [string]$SourceXlsm = ".local/build/Reconcilia_Excel_v2.0.xlsm"
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$RepoRoot = (Resolve-Path (Join-Path $PSScriptRoot "..")).Path
$SrcAbs = if ([IO.Path]::IsPathRooted($SourceXlsm)) { $SourceXlsm } else { Join-Path $RepoRoot $SourceXlsm }

if (-not (Test-Path $SrcAbs)) {
    throw "Built Reconcilia Excel workbook not found: $SrcAbs"
}

New-Item -ItemType Directory -Force -Path $DestinationDir | Out-Null
$DestFile = Join-Path $DestinationDir (Split-Path $SrcAbs -Leaf)
Copy-Item -Force $SrcAbs $DestFile

$SrcHash = (Get-FileHash -Algorithm SHA256 $SrcAbs).Hash.ToLowerInvariant()
$DstHash = (Get-FileHash -Algorithm SHA256 $DestFile).Hash.ToLowerInvariant()
if ($SrcHash -ne $DstHash) {
    throw "SHA-256 verification failed copying Reconcilia Excel workbook."
}

Write-Host "Installed Reconcilia Excel to $DestFile (SHA-256: $DstHash)"
