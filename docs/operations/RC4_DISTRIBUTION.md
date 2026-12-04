# RC4 distribution and deployment

The two TXT source archives contain a file map and SHA-256 digests. Obtain the archive digest and approved prerequisites from the same authorized distribution channel. Review copies stay under `.local/`. The signed VBA workbook and Studio wheelhouse use the separate approved native channel. An organization without a binary download channel must arrange preprovisioned binaries or an approved local build before installation.

## Studio

Extract the source archive to a new folder. From that folder run the equivalent of the following with the approved interpreter and wheelhouse paths.

```powershell
& "<approved-python.exe>" -B Reconcilia.txt --wheelhouse "<approved-wheelhouse>"
```

The default root is `%LOCALAPPDATA%\Reconcilia\Studio`. Use `--install-dir` for a separate authorized local root. `--check`, `--version`, `--install-only` and `--repair` are available. First setup and repair need the wheelhouse. Repair selects a new runtime generation and preserves `workspace` and `install-logs`. Keep the extracted TXT folder in an approved local location. For daily use, IT can create a native Windows shortcut whose target is `"<approved-pythonw.exe>" -I -B "<extracted-folder>\Reconcilia.txt"` and whose Start in directory is the extracted folder. Add the same `--install-dir` if setup used an alternate root. This requires the application execution policy to allow that interpreter invocation.

## Rebuild an internal candidate

Use a clean commit. Build and verify the native workbook on the authorized Windows Excel host using `editions/excel/tools/build.py --new`. Build the Studio wheel and verify the approved dependency wheels using `packaging/Build-Wheelhouse.ps1`. Use a new path for the native bundle so previous outputs are retained, then pass that path to the text release builder.

```powershell
& "<developer-python.exe>" -B packaging/build_text_release.py --out .local/dist/productization-rc4 --native-bundle .local/dist/native-rc4
```

Omit `--native-bundle` to generate just the source packages and local portal preview. The preview includes proprietary source and is for authorized local review. Run `python -B -m http.server --bind 127.0.0.1 --directory .local/dist/productization-rc4/portal 8090` and open `http://127.0.0.1:8090/?preview=1`. The package builder uses committed bytes and fixed ZIP timestamps. Record the release manifest and package hashes alongside verification evidence.

## Stage 4 hosting recipe

Repository ownership, account plan, Pages visibility and download access were unverified during stage 1. Confirm them in the owner’s GitHub account and repository settings before enabling Pages. GitHub Pro, Team and Enterprise support Pages from private repositories. Private Pages access on GitHub Enterprise Cloud requires an eligible organization-owned project repository. Review the published site’s access as an authorized user and from an unauthorized session. [GitHub Pages visibility](https://docs.github.com/en/enterprise-cloud%40latest/pages/getting-started-with-github-pages/about-privately-published-github-pages-sites)

GitHub Pages limits the published site to 1 GB and has a soft monthly bandwidth limit of 100 GB. A GitHub Release asset must be under 2 GiB. Confirm the exact candidate sizes and hosting policy separately. [GitHub Pages limits](https://docs.github.com/en/pages/getting-started-with-github-pages/github-pages-limits) [GitHub release limits](https://docs.github.com/en/repositories/releasing-projects-on-github/about-releases)

Once authorized, copy the sanitized static portal files and an approved manifest to the chosen Pages source. Leave private source archives and native binaries in the authenticated artifact channel. Populate the manifest’s `approved_url` fields only with authorized HTTPS URLs that require access at the destination, then verify those links from both account states. Keep capability tokens, source ZIPs and private acceptance evidence out of the published site. Existing organizational signing and release gates still apply. [Configuring a Pages publishing source](https://docs.github.com/en/pages/getting-started-with-github-pages/configuring-a-publishing-source-for-your-github-pages-site)
