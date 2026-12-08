"""Regression tests for the text bootstrap's package intake."""
import importlib.util
import json
import os
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
SPEC = importlib.util.spec_from_file_location("reconcilia_bootstrap", ROOT / "packaging/Reconcilia.py")
bootstrap = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(bootstrap)


class TextDistributionTests(unittest.TestCase):
    def setUp(self):
        scratch = ROOT / ".local"
        scratch.mkdir(exist_ok=True)
        work = tempfile.TemporaryDirectory(dir=scratch)
        self.addCleanup(work.cleanup)
        self.root = Path(work.name)
        self.entries = []
        self.add_file("Reconcilia.txt", b"# test bootstrap\n")
        for name in ("requirements-lock.txt", "reconcilia_studio/__init__.py", "reconcilia_studio/ui/app.py"):
            dest = "source/" + name
            self.add_file(dest + ".txt", b"# synthetic text\n", dest)
        self.write_manifest()

    def add_file(self, name, content, dest=None):
        path = self.root / name
        path.parent.mkdir(exist_ok=True, parents=True)
        path.write_bytes(content)
        self.entries.append({"member": name, "destination": dest, "sha256": bootstrap.digest(content)})

    def write_manifest(self):
        (self.root / bootstrap.MANIFEST).write_text(
            json.dumps({"schema_version": 1, "edition": "studio", "version": "2.0.0rc4",
                        "source_commit": "a" * 40, "files": self.entries}), encoding="utf-8"
        )

    def test_read_only_intake_hashes_and_round_trip(self):
        meta, sources = bootstrap.package(self.root)
        self.assertEqual(len(sources), 3)
        self.assertEqual(meta["version"], "2.0.0rc4")
        (self.root / "source/reconcilia_studio/ui/app.py.txt").write_text("changed", encoding="utf-8")
        with self.assertRaisesRegex(bootstrap.SetupError, "SHA-256 mismatch"):
            bootstrap.package(self.root)

    def test_reject_unexpected_member_and_unsafe_manifest_destinations(self):
        unexpected = self.root / "unexpected.exe"
        unexpected.write_bytes(b"fake")
        with self.assertRaisesRegex(bootstrap.SetupError, "Unexpected or missing"):
            bootstrap.package(self.root)
        unexpected.unlink()
        self.entries.append(self.entries[-1].copy())
        self.write_manifest()
        with self.assertRaisesRegex(bootstrap.SetupError, "Duplicate"):
            bootstrap.package(self.root)
        self.entries.pop()
        self.entries[-1]["destination"] = "../outside.py"
        self.write_manifest()
        with self.assertRaisesRegex(bootstrap.SetupError, "Disallowed"):
            bootstrap.package(self.root)

    def test_binary_content_cannot_be_delivered_as_text(self):
        self.add_file("binary.txt", b"header\x00payload")
        self.write_manifest()
        with self.assertRaisesRegex(bootstrap.SetupError, "Invalid text file"):
            bootstrap.package(self.root)

    def test_redirected_turkish_error_is_utf8(self):
        runner = self.root / "Reconcilia.txt"
        runner.write_bytes(Path(bootstrap.__file__).read_bytes())
        self.entries[0]["sha256"] = bootstrap.file_digest(runner)
        self.write_manifest()
        result = subprocess.run(
            [sys.executable, "-B", str(runner), "--lang", "tr", "--check", "--install-dir",
             str(self.root / "missing-install")],
            env={**os.environ, "PYTHONIOENCODING": "cp1252"},
            capture_output=True, check=False,
        )
        self.assertEqual(result.returncode, 2)
        self.assertIn("Kurulum veya başlatma engellendi.", result.stderr.decode("utf-8"))

    def test_verified_wheels_supports_nested_extract_and_rejects_missing(self):
        nested = self.root / "wheels" / "inner"
        nested.mkdir(parents=True)
        whl_bytes = b"PK\x05\x06" + b"\x00" * 18
        digest = bootstrap.digest(whl_bytes)
        (nested / "et_xmlfile-2.0.0-py3-none-any.whl").write_bytes(whl_bytes)
        lock = f"et-xmlfile==2.0.0 --hash=sha256:{digest}\n".encode("utf-8")
        found = bootstrap.verified_wheels(self.root / "wheels", lock)
        self.assertEqual([p.name for p in found], ["et_xmlfile-2.0.0-py3-none-any.whl"])
        with self.assertRaisesRegex(bootstrap.SetupError, "missing a required hash-locked wheel"):
            bootstrap.verified_wheels(self.root / "wheels", f"et-xmlfile==2.0.0 --hash=sha256:{'0' * 64}\n".encode("utf-8"))

    def test_python_version_guard_allows_312_313_315_only(self):
        src = Path(bootstrap.__file__).read_text(encoding="utf-8")
        self.assertIn("{(3, 12), (3, 13), (3, 15)}", src)
