<#
.SYNOPSIS
    PowerShell 5.1+ / 7 compatible offline runtime diagnostic utility for Reconcilia v2.0 RC3.
#>
[CmdletBinding()]
param(
    [string]$TargetVenv = "",
    [string]$WheelhouseDir = ""
)

$ErrorActionPreference = "Stop"

Write-Host "=== Reconcilia Environment Check ==="
Write-Host ("PowerShell Version : " + $PSVersionTable.PSVersion.ToString())
Write-Host ("OS Architecture    : " + $(if ([Environment]::Is64BitOperatingSystem) { "win_amd64 (64-bit)" } else { "32-bit (UNSUPPORTED)" }))

if ($TargetVenv) {
    $py = Join-Path $TargetVenv "Scripts\python.exe"
    if (-not (Test-Path $py)) {
        throw "Python interpreter not found in TargetVenv: $py"
    }
    $pyOut = & $py -B -c "import struct, sys, reconcilia_studio; print(sys.version.split()[0], struct.calcsize('P')*8, reconcilia_studio.__name__)"
    if ($LASTEXITCODE -ne 0) { throw "Studio runtime import failed in $TargetVenv" }
    Write-Host ("Installed Studio   : OK (" + $pyOut + ")")
}

try {
    $xl = New-Object -ComObject Excel.Application
    $ver = $xl.Version
    $xl.Quit()
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
    Write-Host ("Microsoft Excel    : OK (COM v" + $ver + ")")
} catch {
    Write-Host ("Microsoft Excel    : UNAVAILABLE (" + $_.Exception.Message + ")")
}

if ($WheelhouseDir -and (Test-Path $WheelhouseDir)) {
    $whls = (Get-ChildItem $WheelhouseDir -Filter "*.whl" | Measure-Object).Count
    Write-Host ("Offline Wheelhouse : " + $whls + " wheel(s) at " + $WheelhouseDir)
}
