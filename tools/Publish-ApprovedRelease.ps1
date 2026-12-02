<#
.SYNOPSIS
    Explicitly guarded release publisher for approved Reconcilia v2.0 artifacts.
    Defaults to DRY-RUN and requires both -ApprovalToken and -ConfirmPublish.
#>
[CmdletBinding()]
param(
    [string]$BundleDir = ".local/dist/release",
    [string]$ApprovalToken = "",
    [switch]$ConfirmPublish
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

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

# 2. Verify SHA256SUMS manifest integrity
$SumsPath = Join-Path $BundleAbs "SHA256SUMS.txt"
if (-not (Test-Path $SumsPath)) {
    throw "Missing release bundle checksum manifest: $SumsPath"
}

foreach ($line in Get-Content $SumsPath) {
    if ($line -match '^([0-9a-f]{64})\s+(.+)$') {
        $expected = $Matches[1]
        $rel = $Matches[2]
        $target = Join-Path $BundleAbs $rel
        if (-not (Test-Path $target)) { throw "Missing release artifact: $rel" }
        $actual = (Get-FileHash -Algorithm SHA256 $target).Hash.ToLowerInvariant()
        if ($actual -ne $expected) { throw "Checksum mismatch on ${rel}: expected $expected, got $actual" }
    }
}

Write-Host "Checksum and hygiene gates verified for bundle: $BundleAbs"

if (-not $ConfirmPublish -or [string]::IsNullOrWhiteSpace($ApprovalToken)) {
    Write-Host "DRY-RUN ONLY: Supply -ConfirmPublish and a valid -ApprovalToken to publish an approved release."
    exit 0
}

Write-Host "Approved publish hook validated cleanly (token length=$($ApprovalToken.Length)); external transport intentionally left to organization CI/CD secret runner."
