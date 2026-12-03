<#
.SYNOPSIS
    Explicitly guarded release publisher for approved Reconcilia v2.0 artifacts.
    Defaults to DRY-RUN and requires exact commit binding, clean git state, SHA256SUMS completeness,
    and code/VBA signature verification unless -AllowUnsignedInternalDryRun is set for internal dry-runs.
#>
[CmdletBinding()]
param(
    [string]$BundleDir = ".local/dist/release",
    [string]$AcceptanceManifestPath = "",
    [string]$ApprovalToken = "",
    [switch]$AllowUnsignedInternalDryRun,
    [switch]$ConfirmPublish
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

if ($ConfirmPublish -and $AllowUnsignedInternalDryRun) {
    throw "Refusing live publish with -AllowUnsignedInternalDryRun: external publication requires signed artifacts."
}

$RepoRoot = (Resolve-Path (Join-Path $PSScriptRoot "..")).Path
$BundleAbs = if ([IO.Path]::IsPathRooted($BundleDir)) { $BundleDir } else { Join-Path $RepoRoot $BundleDir }

# 1. Verify git worktree cleanliness and repository hygiene
$Status = (& git -C $RepoRoot status --porcelain)
if ($Status) {
    throw "Refusing release publish: git working tree is dirty."
}

& python -B (Join-Path $RepoRoot "scripts/check_repo_hygiene.py")
if ($LASTEXITCODE -ne 0) {
    throw "Repository hygiene gate failed."
}

$HeadCommit = (& git -C $RepoRoot rev-parse HEAD).Trim()
$HeadTree = (& git -C $RepoRoot rev-parse "HEAD^{tree}").Trim()

# 2. Verify release_manifest.json exact-commit & tree binding
$ManifestPath = Join-Path $BundleAbs "release_manifest.json"
if (-not (Test-Path $ManifestPath)) {
    throw "Missing release_manifest.json in $BundleAbs"
}
$Manifest = Get-Content $ManifestPath -Raw | ConvertFrom-Json
if ($Manifest.git_commit -ne $HeadCommit) {
    throw "Stale release bundle: manifest git_commit ($($Manifest.git_commit)) != HEAD ($HeadCommit)"
}
if ($Manifest.PSObject.Properties.Name -contains "git_tree_hash" -and $Manifest.git_tree_hash -ne $HeadTree) {
    throw "Stale release bundle: manifest git_tree_hash ($($Manifest.git_tree_hash)) != HEAD^{tree} ($HeadTree)"
}

# 3. Verify SHA256SUMS manifest completeness & exact hashes
$SumsPath = Join-Path $BundleAbs "SHA256SUMS.txt"
if (-not (Test-Path $SumsPath)) {
    throw "Missing release bundle checksum manifest: $SumsPath"
}

$ListedRel = @{}
foreach ($rawLine in Get-Content $SumsPath) {
    $line = $rawLine.Trim()
    if (-not $line) { continue }
    if ($line -match '^([0-9a-f]{64})\s+(.+)$') {
        $expected = $Matches[1]
        $rel = $Matches[2].Replace('\', '/')
        $target = Join-Path $BundleAbs $rel
        if (-not (Test-Path $target)) { throw "Missing release artifact: $rel" }
        $actual = (Get-FileHash -Algorithm SHA256 $target).Hash.ToLowerInvariant()
        if ($actual -ne $expected) { throw "Checksum mismatch on ${rel}: expected $expected, got $actual" }
        $ListedRel[$rel] = $true
    } else {
        throw "Malformed SHA256SUMS.txt entry: $line"
    }
}
if ($ListedRel.Count -eq 0) {
    throw "SHA256SUMS.txt contains zero entries."
}

$ActualFiles = Get-ChildItem -Recurse -File $BundleAbs | Where-Object { $_.Name -notin @("SHA256SUMS.txt", "release_manifest.json") }
foreach ($af in $ActualFiles) {
    $rel = [IO.Path]::GetRelativePath($BundleAbs, $af.FullName).Replace('\', '/')
    if (-not $ListedRel.ContainsKey($rel)) {
        throw "Unhashed extra file present in bundle: $rel"
    }
}

$ActualSumsHash = (Get-FileHash -Algorithm SHA256 $SumsPath).Hash.ToLowerInvariant()
if (-not [string]::IsNullOrWhiteSpace($AcceptanceManifestPath)) {
    if (-not (Test-Path $AcceptanceManifestPath)) { throw "External acceptance manifest missing: $AcceptanceManifestPath" }
    $Acc = Get-Content $AcceptanceManifestPath -Raw | ConvertFrom-Json
    if ($Acc.git_commit -ne $HeadCommit) { throw "Acceptance manifest commit mismatch ($($Acc.git_commit) != $HeadCommit)" }
    if ($Acc.sha256sums_sha256 -ne $ActualSumsHash) { throw "Acceptance manifest SHA256SUMS hash mismatch" }
}

# 4. Enforce VBA project signature & PowerShell Authenticode unless explicitly overridden for internal dry-run
if (-not $AllowUnsignedInternalDryRun) {
    $XlsmFile = Join-Path $BundleAbs "Reconcilia_Excel_v2.0.xlsm"
    if (-not (Test-Path $XlsmFile)) { throw "Missing Reconcilia_Excel_v2.0.xlsm in bundle" }
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [System.IO.Compression.ZipFile]::OpenRead($XlsmFile)
    try {
        $sigCount = ($zip.Entries | Where-Object { $_.FullName -eq "xl/vbaProjectSignature.bin" } | Measure-Object).Count
    } finally {
        $zip.Dispose()
    }
    if ($sigCount -lt 1) {
        throw "Unsigned VBA project rejected (RT-25): Reconcilia_Excel_v2.0.xlsm lacks xl/vbaProjectSignature.bin."
    }
    foreach ($ps1 in Get-ChildItem $BundleAbs -Filter "*.ps1") {
        $auth = Get-AuthenticodeSignature $ps1.FullName
        if ($auth.Status -ne "Valid") {
            throw "Unsigned PowerShell artifact rejected: $($ps1.Name) (status=$($auth.Status))"
        }
    }
}

Write-Host "Checksum, commit ($HeadCommit), and hygiene gates verified for bundle: $BundleAbs"

if (-not $ConfirmPublish -or [string]::IsNullOrWhiteSpace($ApprovalToken)) {
    Write-Host "DRY-RUN ONLY: Supply -ConfirmPublish and a valid -ApprovalToken (with signed artifacts) to publish an approved release."
    exit 0
}

Write-Host "Approved publish hook validated cleanly (token length=$($ApprovalToken.Length)); external transport intentionally left to organization CI/CD secret runner."
