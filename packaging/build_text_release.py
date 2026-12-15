"""Build deterministic TXT source ZIPs and offline portal metadata from a clean Git commit."""
from __future__ import annotations

import argparse
import hashlib
import json
import re
import shutil
import subprocess
import tomllib
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo


REPO = Path(__file__).resolve().parents[1]
PORTAL_FILES = ("index.html", "app.js", "styles.css")
GUIDES = {
    "en": {
        "excel": "Requires approved Microsoft Excel for Windows and a separately supplied workbook. Ask your installation contact for the signed workbook or the authorized native build procedure. Open the workbook, activate a set, select files, run Preflight, then approve Transfer. Open History for undo and recovery.",
        "studio": "Extract to a new folder. Ask your installation contact for approved Windows x64 CPython 3.12, 3.13 or 3.15 and the separate hash-locked wheelhouse. Run <approved-python> -B Reconcilia.txt --wheelhouse <approved-wheelhouse>. Then select a set, select files, review Preflight and approve Transfer. Use Help or History for undo and recovery.",
    },
    "tr": {
        "excel": "Onaylı Windows Microsoft Excel ve ayrı olarak sağlanan çalışma kitabı gerekir. İmzalı kitabı veya yetkili derleme işlemini kurulum sorumlusundan isteyin. Kitabı açın, seti etkinleştirin, dosyaları seçin, Ön Kontrol yapın ve Aktar'ı onaylayın. Geri alma ve kurtarma için Geçmiş'i açın.",
        "studio": "Arşivi yeni bir klasöre çıkarın. Kurulum sorumlusundan onaylı Windows x64 CPython 3.12, 3.13 veya 3.15 ve ayrı, özet doğrulamalı wheel deposunu isteyin. <onaylı-python> -B Reconcilia.txt --wheelhouse <onaylı-wheel-deposu> komutunu çalıştırın. Seti ve dosyaları seçin, Ön Kontrol'ü inceleyin ve Aktar'ı onaylayın. Geri alma ve kurtarma için Yardım veya Geçmiş'i kullanın.",
    },
    "fr": {
        "excel": "Excel pour Windows approuvé et le classeur fourni séparément sont requis. Demandez le classeur signé ou la procédure de construction autorisée. Ouvrez le classeur, activez un jeu, sélectionnez les fichiers, lancez le contrôle préalable, puis confirmez le transfert. Utilisez l’historique pour l’annulation et la récupération.",
        "studio": "Extrayez l’archive dans un nouveau dossier. Demandez CPython 3.12, 3.13 ou 3.15 Windows x64 approuvé et le dépôt séparé de roues vérifiées. Exécutez <python-approuvé> -B Reconcilia.txt --wheelhouse <dépôt-approuvé>. Sélectionnez le jeu et les fichiers, examinez le contrôle préalable et confirmez le transfert. Ouvrez l’aide ou l’historique pour l’annulation et la récupération.",
    },
}


def git(*arguments: str) -> bytes:
    return subprocess.check_output(["git", "-C", str(REPO), *arguments])


def blob(commit: str, path: str) -> bytes:
    return git("show", f"{commit}:{path}")


def sha(content: bytes) -> str:
    return hashlib.sha256(content).hexdigest()


def json_bytes(value: object) -> bytes:
    return (json.dumps(value, ensure_ascii=False, sort_keys=True, indent=2) + "\n").encode("utf-8")


def members(edition: str, paths: list[str]) -> dict[str, tuple[str, str | None]]:
    selected = {
        "NOTICE.txt": ("NOTICE.md", None),
        "LICENSE_NOTICE.txt": ("LICENSE_NOTICE.md", None),
        "INSTALLATION_USER.txt": ("docs/operations/INSTALLATION_USER.md", None),
        "TEAM_QUICK_START.txt": ("docs/operations/TEAM_QUICK_START.md", None),
        "TEAM_OPERATIONS.txt": ("docs/operations/TEAM_OPERATIONS.md", None),
    }
    if edition == "excel":
        for path in paths:
            if path.startswith("editions/excel/src/") and path.endswith((".bas", ".cls", ".frm")):
                destination = "vba/" + Path(path).name
                selected[destination + ".txt"] = (path, destination)
    else:
        selected.update({
            **{f"licenses/{name}.txt": (f"packaging/licenses/{name}.txt", None)
               for name in ("LGPL-3.0", "GPL-3.0", "LGPL_SOURCE_OFFER")},
            "Reconcilia.txt": ("packaging/Reconcilia.py", None),
            "source/requirements-lock.txt.txt": ("packaging/requirements-lock.txt", "source/requirements-lock.txt"),
            "sbom.cdx.json.txt": ("packaging/sbom.cdx.json", None),
            "THIRD_PARTY_LICENSES.txt": ("packaging/THIRD_PARTY_LICENSES.md", None),
        })
        prefix = "editions/studio/src/"
        for path in paths:
            if path.startswith(prefix + "reconcilia_studio/") and path.endswith(".py"):
                destination = "source/" + path.removeprefix(prefix)
                selected[destination + ".txt"] = (path, destination)
    return selected


def make_zip(out: Path, commit: str, version: str, edition: str, paths: list[str]) -> dict:
    source = members(edition, paths)
    bodies = {name: blob(commit, path) for name, (path, _) in source.items()}
    bodies.update({
        f"README.{lang}.txt": (f"Reconcilia {edition.title()} {version}\n{commit}\n\n{guides[edition]}\n").encode("utf-8")
        for lang, guides in GUIDES.items()
    })
    entries = []
    for name, content in sorted(bodies.items()):
        decoded = content.decode("utf-8")
        if not name.endswith(".txt") or any(ord(char) < 32 and char not in "\r\n\t" for char in decoded):
            raise ValueError(f"Non-text package member: {name}")
        destination = source.get(name, (None, None))[1]
        entries.append({"member": name, "destination": destination, "sha256": sha(content)})
    bodies["PACKAGE-MANIFEST.txt"] = json_bytes(
        {"schema_version": 1, "edition": edition, "version": version, "source_commit": commit, "files": entries}
    )
    name = f"Reconcilia-{edition.title()}-{version}-TXT.zip"
    with ZipFile(out / name, "x", compression=ZIP_DEFLATED, compresslevel=9) as archive:
        for relative, content in sorted(bodies.items()):
            info = ZipInfo(relative)
            info.create_system = 3
            info.external_attr = 0o100644 << 16
            archive.writestr(info, content, compress_type=ZIP_DEFLATED, compresslevel=9)
    with ZipFile(out / name) as archive:
        if archive.testzip() or any(archive.read(relative) != content for relative, content in bodies.items()):
            raise ValueError(f"ZIP round-trip failed: {name}")
    payload = (out / name).read_bytes()
    return {"edition": edition, "filename": name, "sha256": sha(payload), "bytes": len(payload),
            "member_count": len(bodies), "path": f"downloads/{name}"}


def copy_native_bundle(path: Path, out: Path, commit: str, tree: str, version: str) -> None:
    manifest = json.loads((path / "release_manifest.json").read_text(encoding="utf-8-sig"))
    if (manifest["git_commit"], manifest["git_tree_hash"], manifest["version"]) != (commit, tree, version):
        raise ValueError("Native bundle source identity does not match.")
    sums = (path / "SHA256SUMS.txt").read_bytes()
    if sha(sums) != manifest["sha256sums_sha256"]:
        raise ValueError("Native bundle checksum manifest does not match.")
    checked = []
    for line in sums.decode("utf-8-sig").splitlines():
        expected, name = line.split("  ", 1)
        name = name.replace("\\", "/")
        if not re.fullmatch(r"[\w.-]+(?:/[\w.-]+)*", name) or any(n in {".", ".."} for n in name.split("/")):
            raise ValueError("Unexpected native artifact path.")
        source = (path / name).resolve()
        if not source.is_relative_to(path) or name.casefold() in {item.casefold() for item in checked}:
            raise ValueError("Duplicate or redirected native artifact.")
        with source.open("rb") as stream:
            if hashlib.file_digest(stream, "sha256").hexdigest() != expected:
                raise ValueError(f"Native artifact SHA-256 mismatch: {name}")
        checked.append(name)
    if len(checked) != manifest["artifacts"] or not any(name.endswith(".xlsm") for name in checked):
        raise ValueError("Native bundle is incomplete.")
    for name in (*checked, "SHA256SUMS.txt", "release_manifest.json"):
        destination = out / "native" / name
        destination.parent.mkdir(exist_ok=True, parents=True)
        shutil.copyfile(path / name, destination)


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", required=True, type=Path)
    parser.add_argument("--native-bundle", type=Path, help="Optional verified same-commit native release bundle")
    args = parser.parse_args()
    if git("status", "--porcelain"):
        parser.error("Freeze a clean commit before generating candidate artifacts.")
    commit = git("rev-parse", "HEAD").decode().strip()
    tree = git("rev-parse", "HEAD^{tree}").decode().strip()
    paths = git("ls-tree", "-r", "--name-only", commit).decode().splitlines()
    version = tomllib.loads(blob(commit, "editions/studio/pyproject.toml").decode())["project"]["version"]
    out = args.out.resolve()
    if not out.is_relative_to(REPO / ".local"):
        parser.error("Select a new output directory under .local/.")
    out.mkdir(parents=True)
    portal = out / "portal"
    downloads = portal / "downloads"
    downloads.mkdir(parents=True)
    packages = [make_zip(downloads, commit, version, edition, paths) for edition in ("excel", "studio")]
    if args.native_bundle is not None:
        copy_native_bundle(args.native_bundle.resolve(), out, commit, tree, version)
    for name in PORTAL_FILES:
        (portal / name).write_bytes(blob(commit, "portal/" + name))
    metadata = {"schema_version": 1, "version": version, "source_commit": commit, "source_tree": tree,
                "publication_authorized": False, "packages": packages}
    (portal / "manifest.json").write_bytes(json_bytes(metadata))
    (downloads / "CHANGELOG.txt").write_bytes(blob(commit, "CHANGELOG.md"))
    sum_lines = "".join(f"{p['sha256']}  {p['filename']}\n" for p in packages)
    sum_lines += f"{sha((downloads / 'CHANGELOG.txt').read_bytes())}  CHANGELOG.txt\n"
    (downloads / "SHA256SUMS.txt").write_text(sum_lines, encoding="ascii", newline="\n")
    for p in packages:
        shutil.copyfile(downloads / p["filename"], out / p["filename"])
    shutil.copyfile(downloads / "CHANGELOG.txt", out / "CHANGELOG.txt")
    shutil.copyfile(downloads / "SHA256SUMS.txt", out / "SHA256SUMS.txt")
    (out / "package-manifest.json").write_bytes(json_bytes(metadata))
    print(json_bytes(metadata).decode(), end="")


if __name__ == "__main__":
    main()
