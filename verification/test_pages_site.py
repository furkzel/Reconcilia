"""Tests for isolated GitHub Pages site generation and deployment workflow invariants."""

from __future__ import annotations

import hashlib
import json
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT / "packaging") not in sys.path:
    sys.path.insert(0, str(ROOT / "packaging"))

import build_pages_site  # noqa: E402
import build_wheelhouse_zip  # noqa: E402

SAMPLE_PNG = (
    b"\x89PNG\r\n\x1a\n"
    b"\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01\x08\x06\x00\x00\x00\x1f\x15c4"
    b"\x00\x00\x00\x0bIDATx\x9cc`\x00\x02\x00\x00\x05\x00\x01\r\n-\xb4"
    b"\x00\x00\x00\x00IEND\xaeB`\x82"
)


class PagesSiteTests(unittest.TestCase):
    def _write_fake_release(self, release_dir: Path) -> Path:
        files = {
            "Reconcilia-Excel-2.0.0rc4-TXT.zip": b"PK\x05\x06" + b"\x00" * 18,
            "Reconcilia-Studio-2.0.0rc4-TXT.zip": b"PK\x05\x06" + b"\x00" * 18,
            "CHANGELOG.txt": b"Reconcilia 2.0.0rc4\n",
        }
        pkg_rows = []
        sums_lines = []
        for name, content in files.items():
            (release_dir / name).write_bytes(content)
            digest = hashlib.sha256(content).hexdigest()
            pkg_rows.append({"name": name, "bytes": len(content), "sha256": digest})
            sums_lines.append(f"{digest}  {name}")
        sums_bytes = ("\n".join(sums_lines) + "\n").encode("utf-8")
        (release_dir / "SHA256SUMS.txt").write_bytes(sums_bytes)
        pkg_rows.append(
            {
                "name": "SHA256SUMS.txt",
                "bytes": len(sums_bytes),
                "sha256": hashlib.sha256(sums_bytes).hexdigest(),
            }
        )
        manifest_path = release_dir / "package-manifest.json"
        manifest_path.write_text(json.dumps({"version": "2.0.0rc4", "packages": pkg_rows}), encoding="utf-8")
        return manifest_path

    def test_public_safe_excludes_downloads_and_archives(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            screens = tmp_path / "screens"
            screens.mkdir()
            for spec in build_pages_site.SCREENSHOT_CATALOG:
                (screens / spec["file"]).write_bytes(SAMPLE_PNG)

            release_dir = tmp_path / "release"
            release_dir.mkdir()
            pkg_manifest = self._write_fake_release(release_dir)

            out_dir = tmp_path / "pages-public"
            manifest = build_pages_site.build_pages_site(
                out_dir=out_dir,
                mode="public-safe",
                package_manifest=pkg_manifest,
                screenshots_dir=screens,
                source_dir=ROOT / "portal",
            )

            self.assertFalse((out_dir / "downloads").exists())
            self.assertTrue((out_dir / ".nojekyll").is_file())
            self.assertFalse(manifest["publication_authorized"])
            self.assertFalse(manifest["downloads_enabled"])
            self.assertEqual(len(manifest["screenshots"]), len(build_pages_site.SCREENSHOT_CATALOG))
            self.assertEqual(len(manifest["packages"]), 4)
            for f in out_dir.rglob("*"):
                if f.is_file() and f.name != ".nojekyll":
                    self.assertIn(f.suffix.lower(), build_pages_site.PUBLIC_ALLOWED_EXTS)

    def test_qa_preview_verifies_checksums_and_rejects_tampering(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            release_dir = tmp_path / "release"
            release_dir.mkdir()
            pkg_manifest = self._write_fake_release(release_dir)

            qa_out = tmp_path / "pages-qa"
            manifest = build_pages_site.build_pages_site(
                out_dir=qa_out,
                mode="qa-preview",
                package_manifest=pkg_manifest,
                release_dir=release_dir,
                source_dir=ROOT / "portal",
            )
            self.assertFalse(manifest["publication_authorized"])
            for name in ("Reconcilia-Excel-2.0.0rc4-TXT.zip", "Reconcilia-Studio-2.0.0rc4-TXT.zip", "SHA256SUMS.txt", "CHANGELOG.txt"):
                self.assertTrue((qa_out / "downloads" / name).is_file())

            # Tamper a release file and verify fail-closed error
            (release_dir / "CHANGELOG.txt").write_bytes(b"TAMPERED\n")
            with self.assertRaises(RuntimeError):
                build_pages_site.build_pages_site(
                    out_dir=tmp_path / "pages-qa-tampered",
                    mode="qa-preview",
                    package_manifest=pkg_manifest,
                    release_dir=release_dir,
                    source_dir=ROOT / "portal",
                )

    def test_accepts_build_text_release_filename_schema_and_sidecars(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            release_dir = tmp_path / "release"
            release_dir.mkdir()
            excel_bytes = b"PK\x05\x06" + b"\x00" * 18
            studio_bytes = b"PK\x05\x06" + b"\x00" * 18
            changelog_bytes = b"Reconcilia 2.0.0rc4\n"
            (release_dir / "Reconcilia-Excel-2.0.0rc4-TXT.zip").write_bytes(excel_bytes)
            (release_dir / "Reconcilia-Studio-2.0.0rc4-TXT.zip").write_bytes(studio_bytes)
            (release_dir / "CHANGELOG.txt").write_bytes(changelog_bytes)
            sums = (
                f"{hashlib.sha256(excel_bytes).hexdigest()}  Reconcilia-Excel-2.0.0rc4-TXT.zip\n"
                f"{hashlib.sha256(studio_bytes).hexdigest()}  Reconcilia-Studio-2.0.0rc4-TXT.zip\n"
                f"{hashlib.sha256(changelog_bytes).hexdigest()}  CHANGELOG.txt\n"
            )
            (release_dir / "SHA256SUMS.txt").write_text(sums, encoding="utf-8")
            pkg_manifest = release_dir / "package-manifest.json"
            pkg_manifest.write_text(
                json.dumps(
                    {
                        "version": "2.0.0rc4",
                        "packages": [
                            {
                                "filename": "Reconcilia-Excel-2.0.0rc4-TXT.zip",
                                "bytes": len(excel_bytes),
                                "sha256": hashlib.sha256(excel_bytes).hexdigest(),
                            },
                            {
                                "filename": "Reconcilia-Studio-2.0.0rc4-TXT.zip",
                                "bytes": len(studio_bytes),
                                "sha256": hashlib.sha256(studio_bytes).hexdigest(),
                            },
                        ],
                    }
                ),
                encoding="utf-8",
            )
            pub_out = tmp_path / "pages-public"
            manifest = build_pages_site.build_pages_site(
                out_dir=pub_out,
                mode="public-safe",
                package_manifest=pkg_manifest,
                source_dir=ROOT / "portal",
            )
            self.assertEqual([p["name"] for p in manifest["packages"]], [
                "Reconcilia-Excel-2.0.0rc4-TXT.zip",
                "Reconcilia-Studio-2.0.0rc4-TXT.zip",
                "SHA256SUMS.txt",
                "CHANGELOG.txt",
            ])
            self.assertFalse((pub_out / "downloads").exists())

    def test_authorize_txt_downloads_attaches_https_urls_and_fails_closed(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            release_dir = tmp_path / "release"
            release_dir.mkdir()
            pkg_manifest = self._write_fake_release(release_dir)

            pub_out = tmp_path / "pages-public-auth"
            base_url = "https://github.com/example/Reconcilia/releases/download/v2.0.0rc5"
            manifest = build_pages_site.build_pages_site(
                out_dir=pub_out,
                mode="public-safe",
                package_manifest=pkg_manifest,
                screenshots_dir=ROOT / "portal" / "assets" / "screens",
                source_dir=ROOT / "portal",
                authorize_txt_downloads=True,
                approved_release_base=base_url + "/",
            )
            self.assertTrue(manifest["publication_authorized"])
            self.assertTrue(manifest["downloads_enabled"])
            self.assertEqual(manifest["supported_python"], ["3.12", "3.13", "3.15"])
            self.assertFalse((pub_out / "downloads").exists())
            self.assertEqual(len(manifest["screenshots"]), len(build_pages_site.SCREENSHOT_CATALOG))
            for pkg in manifest["packages"]:
                self.assertEqual(pkg["approved_url"], f"{base_url}/{pkg['name']}")

            with self.assertRaises(ValueError):
                build_pages_site.build_pages_site(
                    out_dir=tmp_path / "pages-bad-scheme",
                    mode="public-safe",
                    package_manifest=pkg_manifest,
                    source_dir=ROOT / "portal",
                    authorize_txt_downloads=True,
                    approved_release_base="http://github.com/example/Reconcilia/releases/download/v2.0.0rc5",
                )

    def test_build_wheelhouse_zip_packs_compliance_docs_and_rejects_mismatch(self) -> None:
        import zipfile

        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            wh_src = tmp_path / "wh"
            wh_src.mkdir()
            whl_path = wh_src / "et_xmlfile-2.0.0-py3-none-any.whl"
            with zipfile.ZipFile(whl_path, "w") as whl_zf:
                whl_zf.writestr("et_xmlfile-2.0.0.dist-info/LICENCE.python", b"MIT License\n")
            digest = hashlib.sha256(whl_path.read_bytes()).hexdigest()
            lock = tmp_path / "lock.txt"
            lock.write_text(f"et-xmlfile==2.0.0 --hash=sha256:{digest}\n", encoding="utf-8")

            out_zip = tmp_path / "wheels.zip"
            meta = build_wheelhouse_zip.build_wheelhouse_zip(wh_src, out_zip, lock_path=lock)
            self.assertEqual(meta["filename"], "wheels.zip")
            self.assertEqual(meta["wheel_count"], 1)
            with zipfile.ZipFile(out_zip, "r") as zf:
                names = set(zf.namelist())
                self.assertIn("et_xmlfile-2.0.0-py3-none-any.whl", names)
                self.assertIn("licenses/LGPL-3.0.txt", names)
                self.assertIn("licenses/GPL-3.0.txt", names)
                self.assertIn("LGPL_SOURCE_OFFER.txt", names)
                self.assertIn("WHEELHOUSE-SHA256SUMS.txt", names)

            lock.write_text(f"et-xmlfile==2.0.0 --hash=sha256:{'0' * 64}\n", encoding="utf-8")
            with self.assertRaises(RuntimeError):
                build_wheelhouse_zip.build_wheelhouse_zip(wh_src, out_zip, lock_path=lock)

    def test_pages_deploy_workflow_invariants(self) -> None:
        wf = (ROOT / ".github" / "workflows" / "pages-deploy.yml").read_text(encoding="utf-8")
        self.assertIn("workflow_dispatch:", wf)
        self.assertNotIn("\n  push:", wf)
        self.assertIn("confirm_public_docs_deploy:", wf)
        self.assertIn("default: false", wf)
        self.assertIn("name: github-pages", wf)
        self.assertIn("--mode public-safe", wf)
        self.assertIn("--screenshots-dir portal/assets/screens", wf)
        self.assertIn("--authorize-txt-downloads", wf)
        self.assertIn("actions/configure-pages@v5", wf)
        self.assertIn("actions/upload-pages-artifact@v3", wf)
        self.assertIn("actions/deploy-pages@v4", wf)


if __name__ == "__main__":
    unittest.main()
