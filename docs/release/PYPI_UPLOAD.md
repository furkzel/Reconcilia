# Studio 3.0.0 · owner publication

Project [reconcilia-studio](https://pypi.org/project/reconcilia-studio/) · [expected version](https://pypi.org/project/reconcilia-studio/3.0.0/). PyPI JSON returned 404. Ownership and registrability remain unconfirmed. Stop if another party owns the name.

Studio source dd655f740950c67c695a32517f1eb0418d9b83be · Windows x64 CPython 3.13.17. Use the prepared tools from the repository root.

On the verified-email, 2FA-enabled owner account use [API token settings](https://pypi.org/manage/account/token/). Choose account scope for first upload, which creates the listing. Use project scope for an existing owned project. Enter the secret only in Twine’s hidden prompt. Never save it to a file, command, environment log, chat or Git. Revoke the account token after success and use project scope or Trusted Publishing in future.

```powershell
$wheel = '.\.local\v3-final\pypi\dist\reconcilia_studio-3.0.0-py3-none-any.whl'
$source = '.\.local\v3-final\pypi\dist\reconcilia_studio-3.0.0.tar.gz'
if ((Get-FileHash -LiteralPath $wheel -ErrorAction Stop).Hash -ne 'fa3675d04fc2914b1069ad7952b8ce8a65fb05b4139695eba0868b7031a6b26f') { throw 'Wheel mismatch' }
if ((Get-FileHash -LiteralPath $source -ErrorAction Stop).Hash -ne '2e3c96d880352e583835ca8300b65161e72c226f9dbcefd132075d00cec1d111') { throw 'Source mismatch' }
& .\.local\v3-final\publish\Scripts\python.exe -B -m twine upload --repository-url https://upload.pypi.org/legacy/ --username __token__ $wheel $source
if ($LASTEXITCODE) { throw 'Stop and inspect the PyPI error.' }
```

On refusal or partial upload, record the error without secrets. Files are immutable. Never retry blindly. After success check the public version above and install the pinned wheel in the verification environment.

```powershell
$release = Invoke-RestMethod https://pypi.org/pypi/reconcilia-studio/3.0.0/json
if ($release.info.version -ne '3.0.0' -or $release.urls.Count -ne 2) { throw 'Unexpected listing' }
& .\.local\v3-final\verify\Scripts\python.exe -B -m pip install --index-url https://pypi.org/simple --no-cache-dir --force-reinstall --no-deps reconcilia-studio==3.0.0
if ($LASTEXITCODE) { throw 'Installation failed' }
```
