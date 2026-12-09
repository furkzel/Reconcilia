"""Build an isolated static GitHub Pages output directory from portal/."""

from __future__ import annotations

import argparse
import hashlib
import json
import re
import shutil
import subprocess
import sys
import tomllib
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]

PORTAL_FILES = ("index.html", "app.js", "styles.css")
RELEASE_TXT_NAME_RE = re.compile(r"^Reconcilia-(?:Excel|Studio)-[0-9]+\.[0-9]+\.[0-9]+(?:rc[0-9]+)?-TXT\.zip$")
ALLOWED_STATIC_RELEASE_FILES = {
    "wheels.zip",
    "SHA256SUMS.txt",
    "CHANGELOG.txt",
}

SCREENSHOT_CATALOG: list[dict[str, Any]] = [
    {
        "file": "excel-panel.png",
        "id": "excel-panel",
        "edition": "excel",
        "title": {
            "tr": "Reconcilia Excel — Ana Görev Paneli",
            "en": "Reconcilia Excel — Main Task Pane",
            "fr": "Reconcilia Excel — Volet principal",
        },
        "caption": {
            "tr": "Sentetik test verileriyle Excel içi set seçimi ve aktarım paneli.",
            "en": "In-Excel set selection and transfer workbench on synthetic fixtures.",
            "fr": "Sélection de lots et transfert dans Excel sur données synthétiques.",
        },
    },
    {
        "file": "excel-kontroller.png",
        "id": "excel-kontroller",
        "edition": "excel",
        "title": {
            "tr": "Reconcilia Excel — K01–K30 Kontroller Sayfası",
            "en": "Reconcilia Excel — K01–K30 Controls Sheet",
            "fr": "Reconcilia Excel — Feuille de contrôles K01–K30",
        },
        "caption": {
            "tr": "Ön kontrol ve mutabakat kuralı durumları (sentetik veri).",
            "en": "Preflight and reconciliation rule statuses (synthetic fixture).",
            "fr": "Statuts des pré-contrôles et règles de réconciliation (données synthétiques).",
        },
    },
    {
        "file": "excel-denetim.png",
        "id": "excel-denetim",
        "edition": "excel",
        "title": {
            "tr": "Reconcilia Excel — Denetim İzi",
            "en": "Reconcilia Excel — Audit Trail",
            "fr": "Reconcilia Excel — Piste d’audit",
        },
        "caption": {
            "tr": "Zaman damgalı aktarım geçmişi ve geri alma kayıtları.",
            "en": "Timestamped transfer history and rollback audit entries.",
            "fr": "Historique horodaté des transferts et entrées d’annulation.",
        },
    },
    {
        "file": "studio-overview.png",
        "id": "studio-overview",
        "edition": "studio",
        "title": {
            "tr": "Reconcilia Studio — Doğrulanmış Aktarım Makbuzu",
            "en": "Reconcilia Studio — Verified Transfer Receipt",
            "fr": "Reconcilia Studio — Reçu de transfert vérifié",
        },
        "caption": {
            "tr": "Okunan, yazılan ve hücre hücre doğrulanan satırlar; tutar mutabakatı; geri alma ve rapor (sentetik veri).",
            "en": "Rows read, written and verified cell by cell, amount reconciliation, undo and report export (synthetic data).",
            "fr": "Lignes lues, écrites et vérifiées cellule par cellule, rapprochement des montants, annulation et rapport (données synthétiques).",
        },
    },
    {
        "file": "studio-preflight.png",
        "id": "studio-preflight",
        "edition": "studio",
        "title": {
            "tr": "Reconcilia Studio — Ön Kontrol ve Çözüm Merkezi",
            "en": "Reconcilia Studio — Preflight and Resolution Center",
            "fr": "Reconcilia Studio — Contrôle préalable et centre de résolution",
        },
        "caption": {
            "tr": "Sorunlar konumlarıyla (sayfa, sütun harfi, Excel satırı) listelenir ve uygulama içinde düzeltilir (sentetik veri).",
            "en": "Issues listed with exact locations (sheet, column letter, Excel row) and resolved inside the app (synthetic data).",
            "fr": "Problèmes listés avec leur emplacement exact (feuille, lettre de colonne, ligne Excel) et résolus dans l’application (données synthétiques).",
        },
    },
    {
        "file": "studio-analytics-a4.png",
        "id": "studio-analytics-a4",
        "edition": "studio",
        "title": {
            "tr": "Reconcilia Studio — A4 Sapma Isı Haritası",
            "en": "Reconcilia Studio — A4 Variance Heatmap",
            "fr": "Reconcilia Studio — Carte thermique des écarts A4",
        },
        "caption": {
            "tr": "A1–A9 aktüeryal analitik görünümü (sentetik test matrisi).",
            "en": "A1–A9 actuarial analytics matrix view on synthetic cohorts.",
            "fr": "Matrice analytique actuarielle A1–A9 sur cohortes synthétiques.",
        },
    },
]

PUBLIC_ALLOWED_EXTS = {".html", ".css", ".js", ".json", ".png", ".svg"}
QA_ALLOWED_EXTS = PUBLIC_ALLOWED_EXTS | {".zip", ".txt"}

FORBIDDEN_CONTENT_PATTERNS = [
    re.compile(r"C:" + r"\\\\Users\\\\|" + r"C:" + r"\\Users\\", re.IGNORECASE),
    re.compile(r"/" + r"Users/[^/\s]+"),
    re.compile(r"/" + r"home/[^/\s]+"),
    re.compile(r"http://localhost", re.IGNORECASE),
    re.compile(r"http://127\.0\.0\.1", re.IGNORECASE),
    re.compile(r"""(?:href|src)=["']/(?![/])""", re.IGNORECASE),
]


def _git(*args: str, cwd: Path = ROOT) -> str:
    proc = subprocess.run(
        ["git", *args],
        cwd=str(cwd),
        capture_output=True,
        text=True,
        encoding="utf-8",
        check=True,
    )
    return proc.stdout


def _git_blob(commit: str, rel_path: str, cwd: Path = ROOT) -> bytes:
    proc = subprocess.run(
        ["git", "show", f"{commit}:{rel_path}"],
        cwd=str(cwd),
        capture_output=True,
        check=True,
    )
    return proc.stdout


def _sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def _is_allowed_release_name(name: str) -> bool:
    return name in ALLOWED_STATIC_RELEASE_FILES or bool(RELEASE_TXT_NAME_RE.fullmatch(name))


def _package_category(name: str) -> str:
    if name == "wheels.zip":
        return "wheelhouse-binary"
    if name == "SHA256SUMS.txt":
        return "checksums"
    if name == "CHANGELOG.txt":
        return "changelog"
    return "txt-source"


def _default_version() -> str:
    pyproject = ROOT / "editions" / "studio" / "pyproject.toml"
    if pyproject.is_file():
        return str(tomllib.loads(pyproject.read_text(encoding="utf-8"))["project"]["version"])
    return "2.0.1"


def _load_package_metadata(manifest_path: Path | None, release_dir: Path | None = None) -> tuple[str, list[dict[str, Any]]]:
    if manifest_path is None:
        return _default_version(), []
    raw = json.loads(manifest_path.read_text(encoding="utf-8"))
    version = str(raw.get("version") or _default_version())
    packages_raw = raw.get("packages") or []
    entries: list[dict[str, Any]] = []
    seen: set[str] = set()
    for item in packages_raw:
        name = str(item.get("name") or item.get("filename") or "")
        if not _is_allowed_release_name(name) or name in seen:
            continue
        seen.add(name)
        entries.append(
            {
                "name": name,
                "bytes": int(item["bytes"]),
                "sha256": str(item["sha256"]),
                "kind": "zip" if name.endswith(".zip") else "txt",
                "category": str(item.get("category") or _package_category(name)),
            }
        )
    search_dir = release_dir if release_dir is not None else manifest_path.parent
    for extra in ("wheels.zip", "SHA256SUMS.txt", "CHANGELOG.txt"):
        if extra in seen:
            continue
        extra_path = search_dir / extra
        if extra_path.is_file():
            raw_bytes = extra_path.read_bytes()
            seen.add(extra)
            entries.append(
                {
                    "name": extra,
                    "bytes": len(raw_bytes),
                    "sha256": _sha256_bytes(raw_bytes),
                    "kind": "zip" if extra.endswith(".zip") else "txt",
                    "category": _package_category(extra),
                }
            )
    return version, entries


def _validate_built_tree(out_dir: Path, mode: str) -> None:
    allowed_exts = PUBLIC_ALLOWED_EXTS if mode == "public-safe" else QA_ALLOWED_EXTS
    for path in sorted(out_dir.rglob("*")):
        if path.is_dir():
            if mode == "public-safe" and path.name.lower() == "downloads":
                raise RuntimeError(f"downloads directory forbidden in public-safe mode: {path}")
            continue
        rel = path.relative_to(out_dir).as_posix()
        if mode == "public-safe" and rel.startswith("downloads/"):
            raise RuntimeError(f"downloads artifact forbidden in public-safe mode: {rel}")
        if path.name != ".nojekyll" and path.suffix.lower() not in allowed_exts:
            raise RuntimeError(f"Disallowed file extension in Pages output ({mode}): {rel}")
        if path.suffix.lower() in {".html", ".css", ".js", ".json"}:
            text = path.read_text(encoding="utf-8")
            for pattern in FORBIDDEN_CONTENT_PATTERNS:
                if pattern.search(text):
                    raise RuntimeError(f"Forbidden content pattern {pattern.pattern!r} matched in {rel}")


def build_pages_site(
    out_dir: Path,
    mode: str = "public-safe",
    package_manifest: Path | None = None,
    release_dir: Path | None = None,
    screenshots_dir: Path | None = None,
    source_dir: Path | None = None,
    allow_dirty: bool = False,
    authorize_txt_downloads: bool = False,
    approved_release_base: str = "",
) -> dict[str, Any]:
    if mode not in {"public-safe", "qa-preview"}:
        raise ValueError(f"Unsupported mode: {mode}")

    if source_dir is None:
        if not allow_dirty and _git("status", "--porcelain").strip():
            raise RuntimeError("Working tree is dirty. Commit changes before building Pages site (or pass --allow-dirty).")
        commit = _git("rev-parse", "HEAD").strip()
    else:
        commit = "local-source"

    if out_dir.exists():
        shutil.rmtree(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    for rel_name in PORTAL_FILES:
        if source_dir is not None:
            data = (source_dir / rel_name).read_bytes()
        else:
            data = _git_blob(commit, f"portal/{rel_name}")
        (out_dir / rel_name).write_bytes(data)

    (out_dir / ".nojekyll").write_bytes(b"")

    screenshots_manifest: list[dict[str, Any]] = []
    if screenshots_dir is not None:
        screens_out = out_dir / "assets" / "screens"
        screens_out.mkdir(parents=True, exist_ok=True)
        for spec in SCREENSHOT_CATALOG:
            src_png = screenshots_dir / spec["file"]
            if not src_png.is_file():
                raise FileNotFoundError(f"Expected sanitized screenshot not found: {src_png}")
            dst_png = screens_out / spec["file"]
            shutil.copy2(src_png, dst_png)
            screenshots_manifest.append(
                {
                    "id": spec["id"],
                    "edition": spec["edition"],
                    "src": f"assets/screens/{spec['file']}",
                    "title": spec["title"],
                    "caption": spec["caption"],
                    "sha256": _sha256_bytes(dst_png.read_bytes()),
                }
            )

    version, packages_manifest = _load_package_metadata(package_manifest, release_dir=release_dir)

    publication_authorized = False
    downloads_enabled = False
    if authorize_txt_downloads:
        if mode != "public-safe":
            raise ValueError("--authorize-txt-downloads is supported only in public-safe mode")
        if not packages_manifest:
            raise ValueError("--authorize-txt-downloads requires non-empty --package-manifest metadata")
        base = approved_release_base.strip().rstrip("/")
        if not base.startswith("https://") or any(ch.isspace() for ch in base):
            raise ValueError(f"--approved-release-base must be a valid https:// URL without spaces: {approved_release_base!r}")
        for pkg in packages_manifest:
            pkg["approved_url"] = f"{base}/{pkg['name']}"
        publication_authorized = True
        downloads_enabled = True

    if mode == "qa-preview":
        if release_dir is None or package_manifest is None:
            raise ValueError("qa-preview mode requires both --release-dir and --package-manifest")
        if not packages_manifest:
            raise ValueError("qa-preview requires non-empty package metadata")
        downloads_out = out_dir / "downloads"
        downloads_out.mkdir(parents=True, exist_ok=True)

        sums_path = release_dir / "SHA256SUMS.txt"
        sums_lines = {
            parts[1].strip(): parts[0].strip()
            for line in sums_path.read_text(encoding="utf-8").splitlines()
            if (parts := line.split(maxsplit=1)) and len(parts) == 2
        }

        for pkg in packages_manifest:
            src_pkg = release_dir / pkg["name"]
            if not src_pkg.is_file():
                raise FileNotFoundError(f"Release file missing for qa-preview: {src_pkg}")
            raw = src_pkg.read_bytes()
            actual_sha = _sha256_bytes(raw)
            if actual_sha != pkg["sha256"] or len(raw) != pkg["bytes"]:
                raise RuntimeError(f"Checksum/size mismatch for {pkg['name']} against package manifest")
            if pkg["name"] in sums_lines and sums_lines[pkg["name"]] != actual_sha:
                raise RuntimeError(f"Checksum mismatch for {pkg['name']} against SHA256SUMS.txt")
            (downloads_out / pkg["name"]).write_bytes(raw)

    manifest_obj = {
        "schema_version": 2,
        "version": version,
        "status": "release-candidate" if "rc" in version else "stable",
        "mode": mode,
        "publication_authorized": publication_authorized,
        "downloads_enabled": downloads_enabled,
        "source_commit": commit,
        "supported_python": ["3.12", "3.13", "3.15"],
        "packages": packages_manifest,
        "screenshots": screenshots_manifest,
    }
    (out_dir / "manifest.json").write_text(
        json.dumps(manifest_obj, indent=2, ensure_ascii=False) + "\n",
        encoding="utf-8",
    )

    _validate_built_tree(out_dir, mode)
    return manifest_obj


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Build isolated static GitHub Pages output.")
    parser.add_argument("--out", required=True, help="Output directory (recommended inside .local/)")
    parser.add_argument("--mode", choices=["public-safe", "qa-preview"], default="public-safe")
    parser.add_argument("--package-manifest", help="Path to package-manifest.json")
    parser.add_argument("--release-dir", help="Path to verified TXT/ZIP release directory (qa-preview only)")
    parser.add_argument("--screenshots-dir", help="Optional directory containing sanitized PNG previews")
    parser.add_argument("--source-dir", help="Optional portal source directory (default: committed Git HEAD)")
    parser.add_argument("--allow-dirty", action="store_true", help="Allow building from HEAD even with unstaged local edits")
    parser.add_argument(
        "--authorize-txt-downloads",
        action="store_true",
        help="Attach verified HTTPS GitHub Release download URLs to TXT candidate packages (owner-authorized only)",
    )
    parser.add_argument(
        "--approved-release-base",
        default="",
        help="Approved HTTPS base URL hosting the 4 TXT/ZIP assets (e.g. https://.../releases/download/v2.0.0rc4)",
    )
    args = parser.parse_args(argv)

    manifest = build_pages_site(
        out_dir=Path(args.out),
        mode=args.mode,
        package_manifest=Path(args.package_manifest) if args.package_manifest else None,
        release_dir=Path(args.release_dir) if args.release_dir else None,
        screenshots_dir=Path(args.screenshots_dir) if args.screenshots_dir else None,
        source_dir=Path(args.source_dir) if args.source_dir else None,
        allow_dirty=args.allow_dirty,
        authorize_txt_downloads=args.authorize_txt_downloads,
        approved_release_base=args.approved_release_base,
    )
    print(
        f"Built Pages output ({manifest['mode']}) at {args.out}: "
        f"{len(manifest['packages'])} package entries, {len(manifest['screenshots'])} screenshots, "
        f"publication_authorized={manifest['publication_authorized']}"
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
