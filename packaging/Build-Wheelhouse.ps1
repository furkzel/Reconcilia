[CmdletBinding()]
param(
    [string]$OutputDir = ".local/dist/wheelhouse",
    [string]$LockFile = "packaging/requirements-lock.txt"
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$RepoRoot = (Resolve-Path (Join-Path $PSScriptRoot "..")).Path
$OutAbs = if ([IO.Path]::IsPathRooted($OutputDir)) { $OutputDir } else { Join-Path $RepoRoot $OutputDir }
$LockAbs = if ([IO.Path]::IsPathRooted($LockFile)) { $LockFile } else { Join-Path $RepoRoot $LockFile }
$StageDir = Join-Path $RepoRoot ".local/build-wheel"
$DlVenv = Join-Path $RepoRoot ".local/.wheel-builder"

New-Item -ItemType Directory -Force -Path $OutAbs | Out-Null
Remove-Item -Recurse -Force $StageDir -ErrorAction SilentlyContinue
New-Item -ItemType Directory -Force -Path $StageDir | Out-Null

# Stage editions/studio cleanly inside .local/build-wheel so repo tracked dirs stay spotless
Copy-Item -Recurse -Force (Join-Path $RepoRoot "editions/studio/src") $StageDir
Copy-Item -Force (Join-Path $RepoRoot "editions/studio/pyproject.toml") $StageDir
Copy-Item -Force (Join-Path $RepoRoot "editions/studio/README.md") $StageDir

if (-not (Test-Path (Join-Path $DlVenv "Scripts/python.exe"))) {
    uv venv --seed $DlVenv --python 3.13 | Out-Null
}
$Py = Join-Path $DlVenv "Scripts/python.exe"

Write-Host "[1/2] Downloading locked runtime wheels into $OutAbs ..."
& $Py -B -m pip download -r $LockAbs --dest $OutAbs --only-binary=:all:
if ($LASTEXITCODE -ne 0) { throw "pip download failed with exit code $LASTEXITCODE" }

Write-Host "[2/2] Building reconcilia-studio wheel from $StageDir ..."
Push-Location $StageDir
try {
    & uv build --wheel --out-dir $OutAbs .
    if ($LASTEXITCODE -ne 0) { throw "uv build failed with exit code $LASTEXITCODE" }
} finally {
    Pop-Location
}

Write-Host "Wheelhouse ready at $OutAbs"
