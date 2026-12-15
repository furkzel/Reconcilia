# Reconcilia 3.0.0 · release handover

**Accepted for internal evaluation.** [GitHub Release](../../../../releases/tag/v3.0.0) and [Pages deployment](../../../../actions/runs/49527932256) are live. The repository homepage links to the trilingual site. **PyPI is READY FOR OWNER UPLOAD**. Corporate deployment remains unapproved.

| Area | Delivery and evidence |
|---|---|
| Source | Local feat/v3-final published as default v3-final. Tag v3.0.0 and release 483104760 point to `e9f6abdbddc424d362e752a2338426a1ed2e6b1c`. GitHub CI 49527484175 succeeded. |
| Studio | Verified receipt after transfer, row chart, exact amounts and differences. A7 uses the latest active verified receipt, A8 audit history. Other templates read the source. Open a closed target as a source for a current snapshot. No historical row reconstruction. A4 requires an explicit cutoff. GUI A9 omits exposure frequency. |
| Financial checks | Native synthetic transfer verified 100 × 10.25 TRY after K11 review. Native UI journey verified 3,000.75 EUR with zero difference. Installed wheel preserved source bytes and identifier 000201, verified 10.10 + 0.20 = 10.30 TRY with zero difference. XLSX had filters, frozen header and no formulas or hyperlinks. CSV formula trigger escaped. |
| Acceptance | Excel source check, 26 tool tests, 3 contracts, hygiene, 12 packaging/site tests and 22 focused Studio tests passed. One offscreen worker timeout. Both native UI tests passed unchanged on Windows. No new three-engine parity or performance claims. |
| Excel | Independent VBA TXT kit. Native Excel execution, RT-25 signing and managed workstation acceptance were not performed for this release. |
| Installation | Clean Windows x64 CPython 3.13.17 wheel install, dependency check, CLI and native GUI passed. Final offline TXT bootstrap installed without network fallback, checked and launched. Separate SQLite histories in Studio-v3/workspace and Workspace-v3 under local Reconcilia. Legacy Studio untouched. All eight locked hashes matched PyPI. 3.12 and 3.15 retained from baseline, not rerun. 3.14 excluded. |
| Publication | Local Edge checks covered all languages, four guide sections and five asset links. Deployed routes, scripts, style, screenshots and manifest verified. All six release downloads matched SHA-256. |
| Legacy | All prior public release IDs, asset IDs and digests and pre-existing branch and tag refs compared unchanged. final-productization remains at `8e3b843666ad537864c63439fdc0dac69ddb99dd`. [v2.0.1](../../../../releases/tag/v2.0.1) checksums downloaded and verified. |

## Accepted GitHub files

| File | SHA-256 |
|---|---|
| `CHANGELOG.txt` | `a52a95ec42fc7c130130693e947e06ff3e519672d306b6f474bf94b47b775824` |
| `Reconcilia-Excel-3.0.0-TXT.zip` | `a8f2d01f8cf8541420da6ae8bf0b5c3acd9d7071573ca7465c4e19dbf6dac8cb` |
| `Reconcilia-Studio-3.0.0-TXT.zip` | `8d978f34c5bedb261739ca75dec7067b46d16523223444eb2558ff0677a8aede` |
| `SHA256SUMS.txt` | `ee0a4cc5f67d0a05f79558e5fc2e32940477809f7435bd32ea7bd6106264eaa7` |
| `VERSION.json` | `e6da5d7aeb0fd074805fa67096a3b53f62e6bbe146d2e18192dfe8e7ac68f3d3` |
| `wheels.zip` | `7c4822a9b4f3b3487d4ee464e58aa0839fc549537c569cdde8b8ac67cbdcd220` |

## Owner action

Follow [PYPI_UPLOAD.md](../release/PYPI_UPLOAD.md) from the repository root. It contains the hash checks, interactive Twine command and pinned installation check for [reconcilia-studio 3.0.0](https://pypi.org/project/reconcilia-studio/). The project API returned 404 before upload. Registrability is unconfirmed. No rebuild or site change is needed on successful upload. No token was requested or used.

The Studio subtree at build commit `dd655f740950c67c695a32517f1eb0418d9b83be` is identical to the release tag. Both packages passed strict Twine validation and content inspection. Only these two files are in `.local/v3-final/pypi/dist/`.

| File | SHA-256 |
|---|---|
| `reconcilia_studio-3.0.0-py3-none-any.whl` | `fa3675d04fc2914b1069ad7952b8ce8a65fb05b4139695eba0868b7031a6b26f` |
| `reconcilia_studio-3.0.0.tar.gz` | `2e3c96d880352e583835ca8300b65161e72c226f9dbcefd132075d00cec1d111` |

Campaign storage under `.local/v3-final/` is approximately 1.1 GiB. Retained environments include publish (Twine), verify (wheel) and smoke (offline). Two superseded offline test generations were removed. The final folder contains release files and the local publication receipt records live URLs and evidence.

## Preserved v2.0.1

| Legacy asset | GitHub SHA-256 |
|---|---|
| CHANGELOG.txt | 1285047343c7367c40f4c4fa5b837a3581ddb095cc862aec328586ea8b5c1035 |
| Reconcilia-Excel-2.0.1-TXT.zip | 730c812e521d3ffe1197170750a8a57e9a71e9dcb155f3bbcfe99ad44222c615 |
| Reconcilia-Studio-2.0.1-TXT.zip | d2494064c67f67e2ebc4bae95ea5135b21df46dccaebb7f947aa52b552d4d732 |
| SHA256SUMS.txt | cbb0b672e6b2ca55441be4e57503c382656022e3cdd799caaaa8206c5cd3b0f4 |
| wheels.zip | eb5b4b3481a75555d622215b58eb85e0049e9cd6638f80f338d9a5a11bc6e86b |

