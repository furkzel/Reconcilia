[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$TargetVenv,
    [string]$WheelhouseDir = ".local/dist/wheelhouse",
    [string]$PythonSpec = "3.13"
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$RepoRoot = (Resolve-Path (Join-Path $PSScriptRoot "..")).Path
$WheelAbs = if ([IO.Path]::IsPathRooted($WheelhouseDir)) { $WheelhouseDir } else { Join-Path $RepoRoot $WheelhouseDir }

if (-not (Test-Path $WheelAbs)) {
    throw "Offline wheelhouse not found: $WheelAbs"
}

if (-not (Test-Path (Join-Path $TargetVenv "Scripts/python.exe"))) {
    & uv venv --seed $TargetVenv --python $PythonSpec | Out-Null
}
$Py = Join-Path $TargetVenv "Scripts/python.exe"

& $Py -B -m pip install --no-index --find-links $WheelAbs --force-reinstall reconcilia-studio
if ($LASTEXITCODE -ne 0) { throw "Offline Studio installation failed with exit code $LASTEXITCODE" }

Write-Host "Reconcilia Studio installed cleanly offline into $TargetVenv"
