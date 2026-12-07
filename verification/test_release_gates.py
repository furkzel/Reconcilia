"""Regression tests for F03 (Publish-ApprovedRelease.ps1) and F05 (Install-ReconciliaStudio.ps1)."""
from __future__ import annotations

import hashlib
import json
import shutil
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
PWSH = shutil.which("pwsh") or shutil.which("powershell")


@unittest.skipUnless(sys.platform == "win32" and PWSH is not None, "Windows PowerShell gate test")
class ReleaseGateTests(unittest.TestCase):
    def setUp(self) -> None:
        scratch = ROOT / ".local"
        scratch.mkdir(exist_ok=True)
        td = tempfile.TemporaryDirectory(dir=scratch)
        self.addCleanup(td.cleanup)
        self.work = Path(td.name)

    def _run_ps(self, script: Path, *args: str) -> subprocess.CompletedProcess[str]:
        return subprocess.run(
            [PWSH, "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(script), *args],
            cwd=str(ROOT),
            capture_output=True,
            text=True,
            check=False,
        )

    def test_f05_installer_fails_closed_without_or_with_mismatched_manifest(self) -> None:
        bundle = self.work / "bundle"
        wh = bundle / "wheelhouse"
        wh.mkdir(parents=True)
        fake_whl = wh / "reconcilia_studio-2.0.0rc4-py3-none-any.whl"
        fake_whl.write_bytes(b"not-a-real-wheel")
        (bundle / "requirements-lock.txt").write_text("", encoding="utf-8")

        target_venv = self.work / "venv"
        installer = ROOT / "packaging" / "Install-ReconciliaStudio.ps1"

        # 1. Missing SHA256SUMS.txt -> must fail before touching wheel
        r1 = self._run_ps(
            installer,
            "-TargetVenv",
            str(target_venv),
            "-WheelhouseDir",
            str(wh),
            "-PythonExe",
            sys.executable,
        )
        self.assertNotEqual(r1.returncode, 0)
        self.assertIn("Missing trusted SHA256SUMS.txt", r1.stderr + r1.stdout)

        # 2. Tampered / mismatched SHA256SUMS.txt -> must fail closed
        (bundle / "SHA256SUMS.txt").write_text(f"{'0' * 64}  wheelhouse/{fake_whl.name}\n", encoding="utf-8")
        r2 = self._run_ps(
            installer,
            "-TargetVenv",
            str(target_venv),
            "-WheelhouseDir",
            str(wh),
            "-PythonExe",
            sys.executable,
        )
        self.assertNotEqual(r2.returncode, 0)
        self.assertIn("SHA-256 mismatch", r2.stderr + r2.stdout)

    def test_f03_publish_gate_fails_closed_on_missing_or_fake_authorization(self) -> None:
        head = subprocess.check_output(["git", "-C", str(ROOT), "rev-parse", "HEAD"], text=True).strip()
        tree = subprocess.check_output(["git", "-C", str(ROOT), "rev-parse", "HEAD^{tree}"], text=True).strip()
        bundle = self.work / "release_bundle"
        bundle.mkdir(parents=True)
        dummy = bundle / "artifact.txt"
        dummy.write_text("candidate\n", encoding="utf-8")
        d_sha = hashlib.sha256(dummy.read_bytes()).hexdigest()
        sums_path = bundle / "SHA256SUMS.txt"
        sums_path.write_text(f"{d_sha}  artifact.txt\n", encoding="utf-8")
        sums_sha = hashlib.sha256(sums_path.read_bytes()).hexdigest()

        (bundle / "release_manifest.json").write_text(
            json.dumps(
                {
                    "product": "Reconcilia",
                    "version": "2.0.0rc4",
                    "git_commit": head,
                    "git_tree_hash": tree,
                    "sha256sums_sha256": sums_sha,
                    "publication_authorized": False,
                }
            ),
            encoding="utf-8",
        )
        publisher = ROOT / "tools" / "Publish-ApprovedRelease.ps1"
        dirty = bool(subprocess.check_output(["git", "-C", str(ROOT), "status", "--porcelain"], text=True).strip())

        # 1. Dry-run without -AllowUnsignedInternalDryRun fails closed on missing signatures
        r_sig = self._run_ps(publisher, "-BundleDir", str(bundle))
        self.assertNotEqual(r_sig.returncode, 0)
        if not dirty:
            self.assertIn("SIGNATURE VERIFICATION FAILED", r_sig.stderr + r_sig.stdout)

        # 2. Live publish without AcceptanceManifestPath must fail even if ApprovalToken is non-empty
        r_no_acc = self._run_ps(
            publisher, "-BundleDir", str(bundle), "-ConfirmPublish", "-ApprovalToken", "arbitrary-non-empty-string"
        )
        self.assertNotEqual(r_no_acc.returncode, 0)
        if not dirty:
            self.assertIn("-AcceptanceManifestPath is required", r_no_acc.stderr + r_no_acc.stdout)

        # 3. Acceptance manifest with publication_authorized=false must fail closed
        acc = self.work / "acceptance.json"
        token = "real-secret-token"
        tok_sha = hashlib.sha256(token.encode("utf-8")).hexdigest()
        acc.write_text(
            json.dumps(
                {
                    "git_commit": head,
                    "git_tree_hash": tree,
                    "sha256sums_sha256": sums_sha,
                    "publication_authorized": False,
                    "approval_token_sha256": tok_sha,
                }
            ),
            encoding="utf-8",
        )
        r_unauth = self._run_ps(
            publisher,
            "-BundleDir",
            str(bundle),
            "-AcceptanceManifestPath",
            str(acc),
            "-ConfirmPublish",
            "-ApprovalToken",
            token,
        )
        self.assertNotEqual(r_unauth.returncode, 0)
        if not dirty:
            self.assertIn("publication_authorized=true", r_unauth.stderr + r_unauth.stdout)

        # 4. Wrong ApprovalToken even with publication_authorized=true must fail closed
        acc.write_text(
            json.dumps(
                {
                    "git_commit": head,
                    "git_tree_hash": tree,
                    "sha256sums_sha256": sums_sha,
                    "publication_authorized": True,
                    "approval_token_sha256": tok_sha,
                }
            ),
            encoding="utf-8",
        )
        r_bad_tok = self._run_ps(
            publisher,
            "-BundleDir",
            str(bundle),
            "-AcceptanceManifestPath",
            str(acc),
            "-ConfirmPublish",
            "-ApprovalToken",
            "wrong-token",
        )
        self.assertNotEqual(r_bad_tok.returncode, 0)
        if not dirty:
            self.assertIn("approval_token_sha256", r_bad_tok.stderr + r_bad_tok.stdout)

        # 5. Valid token + authorized manifest still fails closed on unsigned bundle
        r_unsigned = self._run_ps(
            publisher,
            "-BundleDir",
            str(bundle),
            "-AcceptanceManifestPath",
            str(acc),
            "-ConfirmPublish",
            "-ApprovalToken",
            token,
        )
        self.assertNotEqual(r_unsigned.returncode, 0)
        if not dirty:
            self.assertIn("SIGNATURE VERIFICATION FAILED", r_unsigned.stderr + r_unsigned.stdout)


if __name__ == "__main__":
    unittest.main()
