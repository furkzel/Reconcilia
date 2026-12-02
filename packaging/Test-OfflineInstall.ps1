[CmdletBinding()]
param(
    [string]$BundleDir = ".local/dist/release"
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$RepoRoot = (Resolve-Path (Join-Path $PSScriptRoot "..")).Path
$BundleAbs = if ([IO.Path]::IsPathRooted($BundleDir)) { $BundleDir } else { Join-Path $RepoRoot $BundleDir }
$TestVenv = Join-Path $RepoRoot ".local/test-offline-venv"
$TestWork = Join-Path $RepoRoot ".local/test-offline-work"

Remove-Item -Recurse -Force $TestVenv -ErrorAction SilentlyContinue
Remove-Item -Recurse -Force $TestWork -ErrorAction SilentlyContinue
New-Item -ItemType Directory -Force -Path $TestWork | Out-Null

try {
    & (Join-Path $BundleAbs "Install-ReconciliaStudio.ps1") -TargetVenv $TestVenv -WheelhouseDir (Join-Path $BundleAbs "wheelhouse")
    $Cli = Join-Path $TestVenv "Scripts/reconcilia-studio.exe"
    if (-not (Test-Path $Cli)) { throw "CLI entrypoint not created at $Cli" }

    & $Cli --help | Out-Null
    if ($LASTEXITCODE -ne 0) { throw "reconcilia-studio --help failed" }

    $Csv = Join-Path $TestWork "offline_src.csv"
    [IO.File]::WriteAllText($Csv, "POLNO,TUTAR,BRANS,CCY`r`nP100,1250.50,OTO,TRY`r`nP101,750.25,HAYAT,TRY`r`n", [Text.UTF8Encoding]::new($false))
    $OutXlsx = Join-Path $TestWork "offline_out.xlsx"
    $Ws = Join-Path $TestWork ".reconcilia"

    $insOut = & $Cli --workspace $Ws --json inspect $Csv 2>&1
    if ($LASTEXITCODE -ne 0) { throw "CLI inspect failed: $insOut" }

    $preOut = & $Cli --workspace $Ws --json preflight $Csv $OutXlsx 2>&1
    if ($LASTEXITCODE -ne 0) { throw "CLI preflight failed: $preOut" }

    $trOut = & $Cli --workspace $Ws --json transfer $Csv $OutXlsx --ack "OFFLINE_OK" 2>&1
    if ($LASTEXITCODE -ne 0) { throw "CLI transfer failed: $trOut" }

    $audOut = & $Cli --workspace $Ws --json audit-verify 2>&1
    if ($LASTEXITCODE -ne 0) { throw "CLI audit-verify failed: $audOut" }

    Write-Host "OFFLINE INSTALL & CLI VERIFICATION PASSED"
} finally {
    Remove-Item -Recurse -Force $TestVenv -ErrorAction SilentlyContinue
    Remove-Item -Recurse -Force $TestWork -ErrorAction SilentlyContinue
}
