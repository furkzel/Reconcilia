# Reconcilia Studio 3.0.1 · READY FOR OWNER UPLOAD

The [stable GitHub release](../../../../releases/tag/v3.0.1) and [Pages deployment](../../../../actions/runs/50997510333) are live. Source commit `5ea18dc1c68be07b9db214fddb3e0da88a5bd0ce`. The public project listed 3.0.0 only at handover. Real SMB/UNC acceptance is **NOT_RUN — OWNER DEFERRED**. Use only the two files below. Earlier candidate hashes are obsolete.

Only the owner may upload. From the repository root in PowerShell 7, use a project-scoped token for the existing [reconcilia-studio](https://pypi.org/project/reconcilia-studio/) project. Paste the entire value including the pypi- prefix only at the hidden Twine prompt. Keep credentials out of commands, files, chat and logs. Revoke a one-time token after verification.

```powershell
$ErrorActionPreference = 'Stop'
$PSNativeCommandUseErrorActionPreference = $true
$published = gh release view v3.0.1 --json isDraft,isPrerelease,tagName | ConvertFrom-Json
if ($published.isDraft -or $published.isPrerelease -or $published.tagName -ne 'v3.0.1') { throw 'Release unavailable' }
$dist = '.\.local\v3.0.1\pypi\dist'
$py = '.\.local\v3-final\publish\Scripts\python.exe'
$expected = @{
    'reconcilia_studio-3.0.1-py3-none-any.whl' = '6722778770ae90a373228d35bbc8ff6424b628c203cf3c484fcae1cc23b8b6e3'
    'reconcilia_studio-3.0.1.tar.gz' = 'f6356bc76579687bd9b3a1cad9f62f23745732fd102ff7555531e3252f8e2a9e'
}
$paths = foreach ($name in $expected.Keys) {
    $path = Join-Path $dist $name
    if ((Get-FileHash -LiteralPath $path).Hash -ne $expected[$name]) { throw 'SHA-256 mismatch' }
    $path
}
if (@(Get-ChildItem -LiteralPath $dist -Force).Count -ne 2) { throw 'Unexpected files' }
& $py -B -m twine check --strict @paths
if ($LASTEXITCODE) { throw 'Twine check failed' }
$project = Invoke-RestMethod https://pypi.org/pypi/reconcilia-studio/json
if ($project.releases.PSObject.Properties.Name -contains '3.0.1') { throw 'Inspect existing 3.0.1 files' }
& $py -B -m twine upload --disable-progress-bar --repository-url https://upload.pypi.org/legacy/ --username __token__ @paths
if ($LASTEXITCODE) { throw 'Stop and inspect the public listing before any further action' }
$release = Invoke-RestMethod https://pypi.org/pypi/reconcilia-studio/3.0.1/json
if ($release.info.version -ne '3.0.1' -or $release.urls.Count -ne 2) { throw 'Unexpected listing' }
foreach ($name in $expected.Keys) {
    $file = @($release.urls | Where-Object filename -CEQ $name)
    if ($file.Count -ne 1 -or $file[0].digests.sha256 -ne $expected[$name]) { throw "Mismatch $name" }
    Write-Output "Verified $name"
}
```

On rejection or partial upload stop. Check the [public JSON](https://pypi.org/pypi/reconcilia-studio/3.0.1/json) for filenames and SHA-256. If exactly one matches, resolve the failure and use the same verified Twine command with only the original missing path, then run the listing checks. Never replace a filename or remove 3.0.0. If a digest differs, stop.
