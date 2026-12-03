<#
.SYNOPSIS
    Cryptographic signature verification gate for Reconcilia v2.0 RC3 release bundles.
    Verifies PowerShell Authenticode trust AND native Excel VBA project trust (never
    relying solely on the binary existence of xl/vbaProjectSignature.bin).
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$BundleDir,
    [string]$ExpectedPublisherSubject = "",
    [string]$ExpectedThumbprint = "",
    [switch]$RequireComVbaCheck = $true
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$BundleAbs = (Resolve-Path $BundleDir).Path
$Failures = New-Object System.Collections.Generic.List[string]

function Test-SignerIdentity($sig, [string]$Label) {
    if ($null -eq $sig -or $sig.Status -ne "Valid") {
        $st = if ($sig) { $sig.Status } else { "Null" }
        $Failures.Add("${Label}: Authenticode signature invalid or missing (Status=$st)")
        return
    }
    $cert = $sig.SignerCertificate
    if ($null -eq $cert) {
        $Failures.Add("${Label}: Missing SignerCertificate metadata")
        return
    }
    if (-not [string]::IsNullOrWhiteSpace($ExpectedPublisherSubject) -and $cert.Subject -notlike "*$ExpectedPublisherSubject*") {
        $Failures.Add("${Label}: Untrusted signer subject '$($cert.Subject)' (expected '$ExpectedPublisherSubject')")
    }
    if (-not [string]::IsNullOrWhiteSpace($ExpectedThumbprint) -and $cert.Thumbprint -ne $ExpectedThumbprint) {
        $Failures.Add("${Label}: Signer thumbprint mismatch '$($cert.Thumbprint)' != '$ExpectedThumbprint'")
    }
    if ($cert.NotAfter -lt (Get-Date)) {
        $Failures.Add("${Label}: Signer certificate expired at $($cert.NotAfter)")
    }
}

# 1. PowerShell scripts must carry valid trusted Authenticode signatures
foreach ($ps1 in Get-ChildItem $BundleAbs -Filter "*.ps1" -Recurse) {
    $sig = Get-AuthenticodeSignature -FilePath $ps1.FullName
    Test-SignerIdentity $sig $ps1.Name
}

# 2. Excel workbook must pass both OOXML signature part presence AND Authenticode/COM VBASigned verification
$Xlsm = Get-ChildItem $BundleAbs -Filter "*.xlsm" | Select-Object -First 1
if (-not $Xlsm) {
    $Failures.Add("Missing target .xlsm artifact inside $BundleAbs")
} else {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [System.IO.Compression.ZipFile]::OpenRead($Xlsm.FullName)
    try {
        $hasSigPart = ($zip.Entries | Where-Object { $_.FullName -eq "xl/vbaProjectSignature.bin" } | Measure-Object).Count -gt 0
    } finally {
        $zip.Dispose()
    }
    if (-not $hasSigPart) {
        $Failures.Add("$($Xlsm.Name): Unsigned VBA project (xl/vbaProjectSignature.bin absent) [RT-25]")
    }

    # Authenticode SIP check if Microsoft Office SIP is installed, plus Excel COM VBASigned check
    $xlSig = Get-AuthenticodeSignature -FilePath $Xlsm.FullName
    if ($xlSig.Status -ne "Valid") {
        $Failures.Add("$($Xlsm.Name): Get-AuthenticodeSignature returned Status=$($xlSig.Status) ($($xlSig.StatusMessage))")
    } else {
        Test-SignerIdentity $xlSig $Xlsm.Name
    }

    if ($RequireComVbaCheck -and $hasSigPart) {
        $xl = $null
        try {
            $xl = New-Object -ComObject Excel.Application
            $xl.Visible = $false
            $xl.DisplayAlerts = $false
            $wb = $xl.Workbooks.Open($Xlsm.FullName, $false, $true)
            $vbaSigned = [bool]$wb.VBASigned
            $wb.Close($false)
            if (-not $vbaSigned) {
                $Failures.Add("$($Xlsm.Name): Excel COM reported wb.VBASigned = False (signature untrusted/corrupt despite signature stream)")
            }
        } catch {
            $Failures.Add("$($Xlsm.Name): Failed native Excel COM wb.VBASigned verification: $($_.Exception.Message)")
        } finally {
            if ($xl) {
                $xl.Quit()
                [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
            }
        }
    }
}

if ($Failures.Count -gt 0) {
    $msg = "SIGNATURE VERIFICATION FAILED:`n - " + ($Failures -join "`n - ")
    throw $msg
}

Write-Host "ALL RELEASE SIGNATURES VERIFIED TRUSTED IN $BundleAbs"
