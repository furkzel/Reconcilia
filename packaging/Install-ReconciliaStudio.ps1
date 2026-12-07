[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$TargetVenv,
    [string]$WheelhouseDir = ".local/dist/wheelhouse",
    [string]$PythonSpec = "3.13",
    [string]$PythonExe = "",
    [string]$LockFile = "",
    [string]$SumsFile = ""
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$RepoRoot = (Resolve-Path (Join-Path $PSScriptRoot "..")).Path
$WheelAbs = if ([IO.Path]::IsPathRooted($WheelhouseDir)) { $WheelhouseDir } else { Join-Path $RepoRoot $WheelhouseDir }

if (-not (Test-Path $WheelAbs)) {
    throw "Offline wheelhouse not found: $WheelAbs"
}

$LockAbs = if (-not [string]::IsNullOrWhiteSpace($LockFile)) {
    if ([IO.Path]::IsPathRooted($LockFile)) { $LockFile } else { Join-Path $RepoRoot $LockFile }
} elseif (Test-Path (Join-Path (Split-Path $WheelAbs -Parent) "requirements-lock.txt")) {
    Join-Path (Split-Path $WheelAbs -Parent) "requirements-lock.txt"
} else {
    Join-Path $PSScriptRoot "requirements-lock.txt"
}
if (-not (Test-Path $LockAbs)) {
    throw "Requirements lockfile not found: $LockAbs"
}

$Py = Join-Path $TargetVenv "Scripts/python.exe"
if (-not (Test-Path $Py)) {
    $HostPy = if (-not [string]::IsNullOrWhiteSpace($PythonExe)) { $PythonExe } else { "python" }
    $HostCmd = Get-Command $HostPy -ErrorAction SilentlyContinue
    if ($HostCmd) {
        & $HostPy -B -c "import struct, sys; assert sys.platform == 'win32' and struct.calcsize('P') == 8, 'Requires Windows x64'; assert sys.version_info[:2] in ((3, 12), (3, 13)), f'Unsupported Python {sys.version_info.major}.{sys.version_info.minor}: only Python 3.12 and 3.13 win_amd64 are supported offline (Python 3.15 unverified)'"
        if ($LASTEXITCODE -ne 0) { throw "Python compatibility guard rejected $HostPy" }
        & $HostPy -B -m venv $TargetVenv
        if ($LASTEXITCODE -ne 0) { throw "python -m venv failed with exit code $LASTEXITCODE" }
    } else {
        $uvCmd = Get-Command uv -ErrorAction SilentlyContinue
        if ($uvCmd) {
            & uv venv --offline --seed $TargetVenv --python $PythonSpec | Out-Null
            if ($LASTEXITCODE -ne 0) { throw "uv venv --offline failed with exit code $LASTEXITCODE" }
        } else {
            throw "Approved Python interpreter ($HostPy) not found."
        }
    }
}

& $Py -B -c "import struct, sys; assert sys.platform == 'win32' and struct.calcsize('P') == 8, 'Requires Windows x64'; assert sys.version_info[:2] in ((3, 12), (3, 13)), f'Unsupported Python {sys.version_info.major}.{sys.version_info.minor}: only Python 3.12 and 3.13 win_amd64 are supported offline (Python 3.15 unverified)'"
if ($LASTEXITCODE -ne 0) { throw "Target environment failed Python 3.12/3.13 win_amd64 compatibility guard." }

$env:PIP_NO_INDEX = "1"
$env:PIP_DISABLE_PIP_VERSION_CHECK = "1"

# 1) Install all third-party dependencies strictly offline with SHA-256 hash verification
& $Py -B -m pip install --no-index --find-links $WheelAbs --require-hashes -r $LockAbs
if ($LASTEXITCODE -ne 0) { throw "Hash-locked offline dependency install failed with exit code $LASTEXITCODE" }

# 2) Verify and install the reconcilia_studio wheel without touching any index
$AppWhls = @(Get-ChildItem $WheelAbs -Filter "reconcilia_studio-*.whl" -File)
if ($AppWhls.Count -ne 1) {
    throw "Expected exactly 1 reconcilia_studio wheel in $WheelAbs, found $($AppWhls.Count)."
}
$AppWhl = $AppWhls[0]

$BundleSums = if (-not [string]::IsNullOrWhiteSpace($SumsFile)) {
    if ([IO.Path]::IsPathRooted($SumsFile)) { $SumsFile } else { Join-Path $RepoRoot $SumsFile }
} else {
    Join-Path (Split-Path $WheelAbs -Parent) "SHA256SUMS.txt"
}
if (-not (Test-Path -LiteralPath $BundleSums)) {
    throw "Missing trusted SHA256SUMS.txt manifest at $BundleSums; refusing unverified reconcilia_studio wheel installation."
}
$ActualAppHash = (Get-FileHash -Algorithm SHA256 -LiteralPath $AppWhl.FullName).Hash.ToLowerInvariant()
$Matched = Get-Content -LiteralPath $BundleSums | Where-Object {
    $_ -match "^$ActualAppHash\s+(?:.*/)?$([regex]::Escape($AppWhl.Name))$"
}
if (-not $Matched) {
    throw "SHA-256 mismatch for $($AppWhl.Name) against $BundleSums ($ActualAppHash)"
}

& $Py -B -m pip install --no-index --no-deps --force-reinstall $AppWhl.FullName
if ($LASTEXITCODE -ne 0) { throw "Offline reconcilia-studio wheel install failed with exit code $LASTEXITCODE" }

# Preserve any existing .reconcilia user workspace and install launcher helper next to parent dir when present
$CmdLauncher = Join-Path $PSScriptRoot "Run-ReconciliaStudio.cmd"
$EnvCheck = Join-Path $PSScriptRoot "Check-ReconciliaEnvironment.ps1"
$InstallBase = Split-Path $TargetVenv -Parent
if ($InstallBase -and (Test-Path $CmdLauncher)) {
    Copy-Item -Force $CmdLauncher (Join-Path $InstallBase "Run-ReconciliaStudio.cmd")
}
if ($InstallBase -and (Test-Path $EnvCheck)) {
    Copy-Item -Force $EnvCheck (Join-Path $InstallBase "Check-ReconciliaEnvironment.ps1")
}

Write-Host "Reconcilia Studio v2.0 RC4 installed cleanly offline (hash-verified, existing .reconcilia workspace preserved) into $TargetVenv"
