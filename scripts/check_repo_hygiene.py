"""Repository hygiene, binary-exclusion, OPSEC, and required-deliverable gate."""
from __future__ import annotations

import re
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
