"""Build a deterministic, hash-verified offline wheelhouse archive (wheels.zip)."""

from __future__ import annotations

import argparse
import hashlib
import json
import re
import sys
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZIP_STORED, ZipFile, ZipInfo

REPO = Path(__file__).resolve().parents[1]
LOCK_RE = re.compile(r"([\w-]+)==([\w.]+) --hash=sha256:([a-f0-9]{64})")


def _sha256(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def _parse_lockfile(lock_path: Path) -> dict[str, tuple[str, str]]:
    """Return {sha256: (normalized_name, version)} from requirements-lock.txt."""
    required: dict[str, tuple[str, str]] = {}
    for line in lock_path.read_text(encoding="utf-8").splitlines():
        s = line.strip()
        if not s or s.startswith("#"):
            continue
        m = LOCK_RE.fullmatch(s)
        if m is None:
            raise ValueError(f"Unsupported lockfile line in {lock_path}: {s}")
        pkg, ver, digest = m.groups()
        required[digest] = (pkg.replace("-", "_").lower(), ver)
    if not required:
        raise ValueError(f"Empty lockfile: {lock_path}")
    return required


def _extract_wheel_licenses(whl_path: Path, norm_name: str) -> dict[str, bytes]:
    """Extract upstream .dist-info license notices embedded in a permissive wheel."""
    out: dict[str, bytes] = {}
    if norm_name in {"pyside6_essentials", "shiboken6"}:
        # Upstream Qt Commercial text file inside wheel is replaced by full GNU LGPL-3.0 / GPL-3.0 + Offer
        return out
    with ZipFile(whl_path, "r") as zf:
        for member in sorted(zf.namelist()):
            lower = member.lower()
            if ".dist-info/" in lower and ("licen" in lower or "copying" in lower or "notice" in lower):
                leaf = Path(member).name
                out[f"licenses/{norm_name}-{leaf}"] = zf.read(member)
    if not out:
        raise RuntimeError(f"No upstream license notice found inside wheel: {whl_path.name}")
    return out


def build_wheelhouse_zip(
    wheelhouse_src: Path,
    out_zip: Path,
    lock_path: Path = REPO / "packaging" / "requirements-lock.txt",
    update_release_dir: Path | None = None,
) -> dict[str, object]:
    required = _parse_lockfile(lock_path)
    if not wheelhouse_src.is_dir():
        raise FileNotFoundError(f"Wheelhouse source directory not found: {wheelhouse_src}")

    matched: dict[str, Path] = {}
    for candidate in sorted(wheelhouse_src.glob("*.whl")):
        raw_digest = _sha256(candidate.read_bytes())
        if raw_digest not in required:
            continue
        norm_name, version = required[raw_digest]
        if not candidate.name.lower().startswith(f"{norm_name}-{version}-"):
            raise ValueError(f"Unexpected wheel filename {candidate.name} for lock entry {norm_name}=={version}")
        if raw_digest in matched:
            raise ValueError(f"Duplicate wheel for SHA-256 {raw_digest}: {candidate.name}")
        matched[raw_digest] = candidate

    if matched.keys() != required.keys():
        missing = [f"{required[k][0]}=={required[k][1]}" for k in required.keys() - matched.keys()]
        raise RuntimeError(f"Wheelhouse directory is missing locked wheel(s): {', '.join(sorted(missing))}")

    entries: dict[str, tuple[bytes, int]] = {}
    wheel_inventory: list[dict[str, object]] = []

    for digest, whl_path in sorted(matched.items(), key=lambda kv: kv[1].name):
        raw = whl_path.read_bytes()
        entries[whl_path.name] = (raw, ZIP_STORED)
        norm_name, version = required[digest]
        wheel_inventory.append(
            {
                "name": norm_name,
                "version": version,
                "filename": whl_path.name,
                "bytes": len(raw),
                "sha256": digest,
            }
        )
        for lic_rel, lic_bytes in _extract_wheel_licenses(whl_path, norm_name).items():
            entries[lic_rel] = (lic_bytes, ZIP_DEFLATED)

    # Repository third-party & LGPL compliance materials
    compliance_docs = {
        "NOTICE.txt": REPO / "NOTICE.md",
        "THIRD_PARTY_LICENSES.txt": REPO / "packaging" / "THIRD_PARTY_LICENSES.md",
        "LICENSE_NOTICE.txt": REPO / "LICENSE_NOTICE.md",
        "LGPL_SOURCE_OFFER.txt": REPO / "packaging" / "licenses" / "LGPL_SOURCE_OFFER.txt",
        "licenses/LGPL-3.0.txt": REPO / "packaging" / "licenses" / "LGPL-3.0.txt",
        "licenses/GPL-3.0.txt": REPO / "packaging" / "licenses" / "GPL-3.0.txt",
    }
    for arc_name, src_path in compliance_docs.items():
        if not src_path.is_file():
            raise FileNotFoundError(f"Missing compliance document: {src_path}")
        entries[arc_name] = (src_path.read_bytes(), ZIP_DEFLATED)

    sums_lines = [f"{_sha256(data)}  {arc_name}" for arc_name, (data, _) in sorted(entries.items())]
    sums_bytes = ("\n".join(sums_lines) + "\n").encode("ascii")
    entries["WHEELHOUSE-SHA256SUMS.txt"] = (sums_bytes, ZIP_DEFLATED)

    out_zip.parent.mkdir(parents=True, exist_ok=True)
    if out_zip.exists():
        out_zip.unlink()

    with ZipFile(out_zip, "x") as archive:
        for arc_name, (payload, method) in sorted(entries.items()):
            info = ZipInfo(arc_name)
            info.create_system = 3
            info.external_attr = 0o100644 << 16
            archive.writestr(info, payload, compress_type=method, compresslevel=9 if method == ZIP_DEFLATED else None)

    with ZipFile(out_zip, "r") as check_zf:
        bad = check_zf.testzip()
        if bad is not None:
            raise RuntimeError(f"wheels.zip corruption detected at {bad}")

    zip_bytes = out_zip.read_bytes()
    zip_sha = _sha256(zip_bytes)
    result: dict[str, object] = {
        "filename": out_zip.name,
        "bytes": len(zip_bytes),
        "sha256": zip_sha,
        "wheel_count": len(wheel_inventory),
        "wheels": wheel_inventory,
    }

    if update_release_dir is not None:
        _merge_into_release_dir(update_release_dir, out_zip.name, len(zip_bytes), zip_sha, len(wheel_inventory))

    return result


def _merge_into_release_dir(rel_dir: Path, filename: str, byte_len: int, sha_hex: str, wheel_count: int) -> None:
    sums_path = rel_dir / "SHA256SUMS.txt"
    if not sums_path.is_file():
        raise FileNotFoundError(f"Expected SHA256SUMS.txt in {rel_dir}")
    filtered_lines = [
        line
        for line in sums_path.read_text(encoding="utf-8").splitlines()
        if line.strip() and line.split()[-1] != filename
    ]
    filtered_lines.append(f"{sha_hex}  {filename}")
    sums_path.write_text("\n".join(filtered_lines) + "\n", encoding="ascii", newline="\n")

    manifest_path = rel_dir / "package-manifest.json"
    if manifest_path.is_file():
        data = json.loads(manifest_path.read_text(encoding="utf-8"))
        pkgs = [p for p in data.get("packages", []) if (p.get("filename") or p.get("name")) != filename]
        pkgs.append(
            {
                "bytes": byte_len,
                "category": "wheelhouse-binary",
                "edition": "studio-wheelhouse",
                "filename": filename,
                "member_count": wheel_count,
                "path": f"downloads/{filename}",
                "sha256": sha_hex,
            }
        )
        data["packages"] = pkgs
        manifest_path.write_text(
            json.dumps(data, ensure_ascii=False, sort_keys=True, indent=2) + "\n",
            encoding="utf-8",
        )


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--wheelhouse-src", required=True, type=Path, help="Directory holding hash-locked runtime wheels")
    parser.add_argument("--out", required=True, type=Path, help="Destination path for wheels.zip")
    parser.add_argument("--lockfile", default=REPO / "packaging" / "requirements-lock.txt", type=Path)
    parser.add_argument(
        "--update-release-dir",
        type=Path,
        default=None,
        help="Optional release directory whose SHA256SUMS.txt and package-manifest.json should include wheels.zip",
    )
    args = parser.parse_args(argv)
    meta = build_wheelhouse_zip(
        wheelhouse_src=args.wheelhouse_src.resolve(),
        out_zip=args.out.resolve(),
        lock_path=args.lockfile.resolve(),
        update_release_dir=args.update_release_dir.resolve() if args.update_release_dir else None,
    )
    print(json.dumps(meta, indent=2, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
