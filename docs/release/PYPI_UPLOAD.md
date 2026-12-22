# Reconcilia Studio 3.0.1 · DO NOT UPLOAD

[GitHub CI 50993219500](../../../../actions/runs/50993219500) failed four Studio checks at source commit 3df5684dbe1e1077c73b18dd924d0a75db2d940d. Real SMB/UNC acceptance is **NOT_RUN — OWNER DEFERRED** and does not block publication. The CI failure remains unresolved. The existing project listed only 3.0.0 at review time.

The following commands and verified SHA-256 values apply only to the existing artifacts. Do not run the upload until CI succeeds, the GitHub release and Pages deployment are verified and these exact files are approved. If the source changes, revalidate the distribution and update the hashes first. See the [handover](../handover/MP_NETWORK_3.0.1_HANDOVER.md).

Only the owner may upload. From the repository root in PowerShell 7, use a project-scoped token for the existing [reconcilia-studio](https://pypi.org/project/reconcilia-studio/) project. Paste the entire value including the pypi- prefix only at the hidden Twine prompt. Keep credentials out of commands, files, chat and logs. Revoke a one-time token after verification.

```powershell
$ErrorActionPreference = 'Stop'
$published = gh release view v3.0.1 --json isDraft,isPrerelease,tagName | ConvertFrom-Json
if ($published.isDraft -or $published.isPrerelease -or $published.tagName -ne 'v3.0.1') { throw 'Release unavailable' }
$dist = '.\.local\v3.0.1\pypi\dist'
$py = '.\.local\v3-final\publish\Scripts\python.exe'
$expected = @{
    'reconcilia_studio-3.0.1-py3-none-any.whl' = '0d39761c15e72b8db88e777ae0bdefc309e11879511830224b8e62fe63080fb7'
    'reconcilia_studio-3.0.1.tar.gz' = '7355725e7066e31293aebe3735496d456d24c77ecda81bac97e8b05dde9ee9ca'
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
& $py -B -m twine upload --repository-url https://upload.pypi.org/legacy/ --username __token__ @paths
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
