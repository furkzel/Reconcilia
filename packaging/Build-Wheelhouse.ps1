[CmdletBinding()]
param(
    [string]$OutputDir = ".local/dist/wheelhouse",
    [string]$LockFile = "packaging/requirements-lock.txt",
    [string]$ApprovedCacheDir = "",
    [switch]$Offline
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$RepoRoot = (Resolve-Path (Join-Path $PSScriptRoot "..")).Path
$OutAbs = if ([IO.Path]::IsPathRooted($OutputDir)) { $OutputDir } else { Join-Path $RepoRoot $OutputDir }
$LockAbs = if ([IO.Path]::IsPathRooted($LockFile)) { $LockFile } else { Join-Path $RepoRoot $LockFile }
$StageDir = Join-Path $RepoRoot (".local/build-wheel-" + [Guid]::NewGuid().ToString("N"))
$DlVenv = Join-Path $RepoRoot ".local/.wheel-builder"

if (Test-Path -LiteralPath $OutAbs) { throw "Choose a new wheelhouse output directory: $OutAbs" }
New-Item -ItemType Directory -Force -Path $OutAbs | Out-Null
New-Item -ItemType Directory -Force -Path $StageDir | Out-Null

# Stage editions/studio cleanly inside .local/build-wheel so repo tracked dirs stay spotless
Copy-Item -Recurse -Force (Join-Path $RepoRoot "editions/studio/src") $StageDir
Copy-Item -Force (Join-Path $RepoRoot "editions/studio/pyproject.toml") $StageDir
Copy-Item -Force (Join-Path $RepoRoot "editions/studio/README.md") $StageDir

if (-not (Test-Path (Join-Path $DlVenv "Scripts/python.exe"))) {
    uv venv --seed $DlVenv --python 3.13 | Out-Null
}
$Py = Join-Path $DlVenv "Scripts/python.exe"

Write-Host "[1/3] Checking / downloading hash-locked runtime wheels into $OutAbs ..."
$ExpectedHashes = @{}
foreach ($line in Get-Content $LockAbs) {
    if ($line -match '--hash=sha256:([0-9a-f]{64})') {
        $ExpectedHashes[$Matches[1].ToLowerInvariant()] = $true
    }
}
if ($ExpectedHashes.Count -lt 8) { throw "Lockfile missing --hash=sha256 entries: $LockAbs" }
$FoundHashes = @{}
if ($ApprovedCacheDir) {
    foreach ($whl in Get-ChildItem -LiteralPath $ApprovedCacheDir -Filter "*.whl" -File) {
        $h = (Get-FileHash -Algorithm SHA256 $whl.FullName).Hash.ToLowerInvariant()
        if ($ExpectedHashes.ContainsKey($h) -and -not $FoundHashes.ContainsKey($h)) {
            Copy-Item -LiteralPath $whl.FullName -Destination $OutAbs
            $FoundHashes[$h] = $true
        }
    }
}
if ($FoundHashes.Count -lt $ExpectedHashes.Count) {
    if ($Offline) { throw "The approved cache is missing hash-locked runtime wheels." }
    & $Py -B -m pip download -r $LockAbs --dest $OutAbs --only-binary=:all:
    if ($LASTEXITCODE -ne 0) { throw "pip download failed with exit code $LASTEXITCODE" }
} else {
    Write-Host "Using $($FoundHashes.Count) hash-verified third-party wheels from the supplied cache."
}

Write-Host "[2/3] Verifying locked SHA-256 hashes offline..."
foreach ($whl in Get-ChildItem $OutAbs -Filter "*.whl") {
    $h = (Get-FileHash -Algorithm SHA256 $whl.FullName).Hash.ToLowerInvariant()
    if (-not $ExpectedHashes.ContainsKey($h)) {
        throw "Downloaded wheel hash not authorized by lockfile: $($whl.Name) ($h)"
    }
}

Write-Host "[3/3] Building reconcilia-studio wheel from $StageDir ..."
Push-Location $StageDir
try {
    $BuildArgs = @("build", "--wheel", "--out-dir", $OutAbs)
    if ($Offline) { $BuildArgs += "--offline" }
    $BuildArgs += "."
    & uv @BuildArgs
    if ($LASTEXITCODE -ne 0) { throw "uv build failed with exit code $LASTEXITCODE" }
} finally {
    Pop-Location
}
Remove-Item -Force (Join-Path $OutAbs ".gitignore") -ErrorAction SilentlyContinue

Write-Host "Hash-verified wheelhouse ready at $OutAbs"
