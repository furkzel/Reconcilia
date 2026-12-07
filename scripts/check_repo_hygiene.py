"""Repository hygiene, binary-exclusion, OPSEC, and required-deliverable gate."""
from __future__ import annotations

import re
import struct
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]

REQUIRED_FILES = [
    ".gitignore",
    ".gitattributes",
    ".github/workflows/ci.yml",
    "README.md",
    "SECURITY.md",
    "CHANGELOG.md",
    "AGENTS.md",
    "LICENSE_NOTICE.md",
    "NOTICE.md",
    "contracts/README.md",
    "contracts/catalog/controls_k01_k30.json",
    "contracts/vectors/canonical_hash_vectors.json",
    "docs/architecture/REFORMATION_CHARTER.md",
    "docs/architecture/LEGACY_TRACEABILITY.md",
    "docs/architecture/DOMAIN_CONTRACTS.md",
    "docs/architecture/TRANSACTION_PROTOCOL.md",
    "docs/architecture/SUPPORTED_CAPABILITIES.md",
    "docs/architecture/ACCEPTANCE_MATRIX.md",
    "docs/architecture/PERFORMANCE_PROTOCOL.md",
    "docs/architecture/DECISION_REGISTER.md",
    "editions/excel/README.md",
    "editions/studio/README.md",
    "editions/studio/pyproject.toml",
    "verification/contracts/test_contracts_valid.py",
    "verification/legacy_regression/test_karma_model.py",
]

FORBIDDEN_EXTENSIONS = {
    ".zip", ".xlsm", ".xlsx", ".xlsb", ".xls",
    ".png", ".jpg", ".jpeg", ".pdf", ".pyc", ".pyo", ".whl",
}

ALLOWED_PORTAL_SCREENSHOTS = {
    "portal/assets/screens/excel-panel.png",
    "portal/assets/screens/excel-kontroller.png",
    "portal/assets/screens/excel-denetim.png",
    "portal/assets/screens/studio-overview.png",
    "portal/assets/screens/studio-preflight.png",
    "portal/assets/screens/studio-analytics-a4.png",
}

PNG_SIG = b"\x89PNG\r\n\x1a\n"
PNG_SAFE_CHUNKS = {
    b"IHDR", b"PLTE", b"IDAT", b"IEND",
    b"tRNS", b"gAMA", b"cHRM", b"sRGB", b"iCCP", b"pHYs", b"bKGD",
}
PNG_MAX_BYTES = 512 * 1024


def _validate_allowlisted_png(path: Path, rel: str) -> str | None:
    raw = path.read_bytes()
    if len(raw) > PNG_MAX_BYTES:
        return f"Allowlisted PNG exceeds {PNG_MAX_BYTES} bytes: {rel} ({len(raw)})"
    if not raw.startswith(PNG_SIG):
        return f"Invalid PNG signature in allowlisted asset: {rel}"
    pos = len(PNG_SIG)
    saw_iend = False
    while pos < len(raw):
        if pos + 12 > len(raw):
            return f"Truncated PNG chunk in allowlisted asset: {rel}"
        length = struct.unpack(">I", raw[pos : pos + 4])[0]
        ctype = raw[pos + 4 : pos + 8]
        end = pos + 12 + length
        if end > len(raw):
            return f"Corrupt PNG chunk bounds in allowlisted asset: {rel}"
        if ctype not in PNG_SAFE_CHUNKS:
            return f"Forbidden PNG metadata/auxiliary chunk {ctype!r} in {rel}"
        pos = end
        if ctype == b"IEND":
            saw_iend = True
            break
    if not saw_iend or pos != len(raw):
        return f"Unexpected trailing/missing IEND chunk in allowlisted PNG: {rel}"
    text_view = raw.decode("latin-1")
    for name, rx in TEXT_PATTERNS.items():
        if rx.search(text_view):
            return f"OPSEC/HYGIENE pattern [{name}] matched in allowlisted PNG bytes: {rel}"
    return None

FORBIDDEN_DIR_NAMES = {"__pycache__", ".pytest_cache", ".mypy_cache", ".ruff_cache", "dist", "build", "wheelhouse"}

TEXT_PATTERNS = {
    "windows_user_path": re.compile(r"[A-Za-z]:\\Users\\[^\s\"'`]+", re.IGNORECASE),
    "unix_home_path": re.compile(r"(?:/Users/|/home/)[^\s\"'`]+"),
    "legacy_repo_ref": re.compile("furk" + "zel/pnL", re.IGNORECASE),
    "legacy_handle": re.compile("furk" + "zel", re.IGNORECASE),
    "private_fixture_ref": re.compile(r"_/Kitap1\.xlsm", re.IGNORECASE),
    "leaked_prompt_name": re.compile("AGENT_" + "PROMPT|V1\\.1_" + "GOREV|INCELEME_" + "v1\\.0", re.IGNORECASE),
    "private_key_block": re.compile(r"-----BEGIN [A-Z ]*PRIVATE KEY-----"),
    "aws_key": re.compile(r"\bAKIA[0-9A-Z]{16}\b"),
}

SELF_PATH = Path(__file__).resolve()


def main() -> int:
    errors: list[str] = []

    for rel in REQUIRED_FILES:
        if not (ROOT / rel).is_file():
            errors.append(f"MISSING required file: {rel}")

    for p in sorted(ROOT.rglob("*")):
        rel_parts = p.relative_to(ROOT).parts
        if rel_parts[0] in {".git", ".local"}:
            continue
        if p.is_dir():
            if p.name in FORBIDDEN_DIR_NAMES:
                errors.append(f"FORBIDDEN directory present: {p.relative_to(ROOT).as_posix()}")
            continue

        rel = p.relative_to(ROOT).as_posix()
        if rel in ALLOWED_PORTAL_SCREENSHOTS:
            png_err = _validate_allowlisted_png(p, rel)
            if png_err:
                errors.append(png_err)
            continue

        if p.suffix.lower() in FORBIDDEN_EXTENSIONS:
            errors.append(f"FORBIDDEN binary/artifact extension: {rel}")
            continue

        if p.resolve() == SELF_PATH:
            continue

        try:
            text = p.read_text(encoding="utf-8")
        except UnicodeDecodeError:
            errors.append(f"NON-UTF8 file in repository: {rel}")
            continue

        for name, rx in TEXT_PATTERNS.items():
            if rx.search(text):
                errors.append(f"OPSEC/HYGIENE pattern [{name}] matched in {rel}")

    if errors:
        print("REPO HYGIENE CHECK FAILED:")
        for e in errors:
            print("  -", e)
        return 1

    print("repo hygiene: ok")
    return 0


if __name__ == "__main__":
    sys.exit(main())
