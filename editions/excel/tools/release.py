"""
release.py - build release packages and checksums for Reconcilia Excel.

  python editions/excel/tools/release.py [--version v2.0]
  python editions/excel/tools/release.py --version v2.0 --macros-only [--out dist/release]
      Portable (no Excel): only the macro source archive and SHA256SUMS.txt
      with reproducible timestamps.

Output in dist/release/:
  AktarimPaneli_<v>.xlsm          workbook + macros
  AktarimPaneli_<v>_makrosuz.xlsx  macro-free template copy (documentation/review)
  AktarimPaneli_<v>_makrolar.zip   VBA modules (CRLF) + KURULUM.txt
  SHA256SUMS.txt                   SHA-256 checksums for verification
"""
from __future__ import annotations

import argparse
import hashlib
import os
import re
import sys
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
ROOT = Path(__file__).resolve().parents[1]
SRC = ROOT / "src"
ZIP_TIME = (2026, 11, 17, 0, 0, 0)   # fixed member timestamps: identical bytes on every build

KURULUM = """RECONCILIA EXCEL {v} - MAKRO KAYNAK ARSIVI
========================================

Bu arsiv, denetim ve kurum ici imzali derleme surecleri icin tum VBA
kaynak modullerini acik metin olarak icerir. Kurumsal ortamlarda makrolu
calisma kitaplari yalnizca BT onayli kod imzasi ve guvenilir konum
politikalari altinda dagitilmalidir.

1) AktarimPaneli_{v}_makrosuz.xlsx sablonunu acip
   Dosya > Farkli Kaydet > "Excel Makro Etkin Calisma Kitabi (*.xlsm)" secin.

2) Alt+F11 ile VBA editorunu acin ve File > Import File... ile ice aktarin:
       Sozluk.cls
       M01_Ayarlar.bas ... M16_Bellek.bas

3) "Panel" sayfasinin kod sayfasina Panel_sayfa_kodu.txt icerigini,
   "ThisWorkbook" ("BuCalismaKitabi") sayfasina ThisWorkbook_kodu.txt
   icerigini yapistirin.

4) Debug > Compile VBAProject (hata cikmamali).

5) Kurum ici kod imzalama sertifikanizla imzalayip kaydedin.

GUVENLIK
- Dosyalarin butunlugunu SHA256SUMS.txt ile dogrulayabilirsiniz
  (PowerShell: Get-FileHash dosya -Algorithm SHA256).
- Kodun tamami ACIK metindir; ice aktarmadan once okuyabilirsiniz.
- Makrolar dis ag baglantisi kurmaz, telemetri gondermez.
"""


KURULUM_ONSURUM = """RECONCILIA EXCEL {v} ON SURUM - MAKRO KAYNAK ARSIVI
===================================================

DURUM: Bu paket inceleme ve test ortamlari icindir. Denemeyi bir KOPYA
uzerinde yapin ve kurumsal kod imzasi / guvenlik politikalarini devre disi
birakmayin.

1) Calisma kitabinizin bir KOPYASINI alin ve acin.

2) Alt+F11 ile VBA editorunu acin. Mevcut Sozluk ve M01_... modullerini
   kaldirip bu arsivdeki dosyalari File > Import File... ile ice aktarin:
       Sozluk.cls
       M01_Ayarlar.bas ... M16_Bellek.bas

3) "Panel" kod sayfasina Panel_sayfa_kodu.txt, "ThisWorkbook"
   ("BuCalismaKitabi") kod sayfasina ThisWorkbook_kodu.txt icerigini alin.

4) Debug > Compile VBAProject adimini calistirip hatasiz derlendigini dogrulayin.

5) Alt+F8 > SifirdanKur calistirin ve kaydedin.

GUVENLIK
- Dosyalarin butunlugunu SHA256SUMS.txt ile dogrulayin
  (PowerShell: Get-FileHash dosya -Algorithm SHA256).
- Kodun tamami ACIK metindir; dis baglanti veya telemetri icermez.
"""


def macros_zip(zp: Path, v: str, kurulum: str) -> None:
    def add(z, name, data):
        info = zipfile.ZipInfo(name, ZIP_TIME)
        info.compress_type = zipfile.ZIP_DEFLATED
        info.external_attr = 0o644 << 16
        z.writestr(info, data)
    with zipfile.ZipFile(zp, "w") as z:
        for f in [SRC / "Sozluk.cls"] + sorted(SRC.glob("M*.bas")):
            add(z, f"makrolar/{f.name}", crlf(f.read_text(encoding="ascii")))
        add(z, "makrolar/Panel_sayfa_kodu.txt", crlf((SRC / "Panel.cls").read_text(encoding="ascii")))
        add(z, "makrolar/ThisWorkbook_kodu.txt", crlf((SRC / "ThisWorkbook.cls").read_text(encoding="ascii")))
        add(z, "makrolar/KURULUM.txt", crlf(kurulum.format(v=v)))


def sha256(p: Path) -> str:
    h = hashlib.sha256()
    with open(p, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


DEFAULT_TRACE_PATTERNS = (rb":\users\\", b"/users/", b"/home/")


def forbidden_traces() -> tuple[bytes, ...]:
    extra = [
        item.strip().lower().encode("utf-8")
        for item in os.environ.get("RECONCILIA_FORBIDDEN_TRACES", "").split(",")
        if item.strip()
    ]
    return DEFAULT_TRACE_PATTERNS + tuple(extra)


def audit(p: Path) -> list[str]:
    """Search every member of an OOXML package for local path or user identity traces."""
    bad = []
    traces = forbidden_traces()
    with zipfile.ZipFile(p) as z:
        for n in z.namelist():
            low = z.read(n).lower()
            for t in traces:
                if t in low:
                    bad.append(f"{p.name}: {n} contains {t.decode('utf-8', errors='replace')}")
    return bad


def crlf(text: str) -> bytes:
    return text.replace("\r\n", "\n").replace("\n", "\r\n").encode("ascii")


def main(argv=None) -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--version", default="v2.0")
    ap.add_argument("--prefix", default="AktarimPaneli", help="output artifact base prefix")
    ap.add_argument("--macros-only", action="store_true",
                    help="portable: only the macro zip and its checksum (pre-release, no Excel)")
    ap.add_argument("--out", default=None, help="output folder (default dist/release)")
    a = ap.parse_args(argv)
    v = a.version
    if a.macros_only:
        from source_checks import check_sources, check_contrast
        from vba_lint import lint
        problems = check_sources() + check_contrast() + lint()
        if problems:
            print("SOURCE CHECK FAILED:\n" + "\n".join(problems))
            return 1
        out = Path(a.out).resolve() if a.out else ROOT / ".local" / "dist" / "release"
        out.mkdir(parents=True, exist_ok=True)
        zp = out / f"{a.prefix}_{v}_makrolar.zip"
        macros_zip(zp, v, KURULUM_ONSURUM)
        bad = audit(zp)
        if bad:
            print("TRACE AUDIT FAILED:\n" + "\n".join(bad))
            return 1
        (out / "SHA256SUMS.txt").write_text(f"{sha256(zp)}  {zp.name}\n", encoding="ascii")
        print("saved:", zp, sha256(zp))
        return 0
    import build  # noqa: F401  Windows/COM only from here on
    import xlauto
    out = Path(a.out).resolve() if a.out else xlauto.ROOT / ".local" / "dist" / "release"
    out.mkdir(parents=True, exist_ok=True)
    xlsm = out / f"{a.prefix}_{v}.xlsm"
    xlsx = out / f"{a.prefix}_{v}_makrosuz.xlsx"
    zp = out / f"{a.prefix}_{v}_makrolar.zip"

    # 1) merged workbook (built + set up from src/)
    if build.main(["--new", str(xlsm)]) != 0:
        return 1

    # 2) macro-free copy: same sheets, panel and guide; VBA project dropped
    if xlsx.exists():
        xlsx.unlink()
    with xlauto.ExcelSession() as s:
        wb = s.xl.Workbooks.Open(str(xlsm))
        xlauto.scrub_personal_info(wb)
        wb.SaveAs(str(xlsx), FileFormat=51)
        wb.Close(False)
    xlauto.strip_package_identity(xlsx)
    print("saved:", xlsx)

    # 3) macros only
    src = xlauto.SRC
    with zipfile.ZipFile(zp, "w", zipfile.ZIP_DEFLATED) as z:
        for f in [src / "Sozluk.cls"] + sorted(src.glob("M*.bas")):
            z.writestr(f"makrolar/{f.name}", crlf(f.read_text(encoding="ascii")))
        z.writestr("makrolar/Panel_sayfa_kodu.txt", crlf((src / "Panel.cls").read_text(encoding="ascii")))
        z.writestr("makrolar/ThisWorkbook_kodu.txt", crlf((src / "ThisWorkbook.cls").read_text(encoding="ascii")))
        z.writestr("makrolar/KURULUM.txt", crlf(KURULUM.format(v=v)))
    print("saved:", zp)

    # Distribution files must be free of local identity traces
    traces = forbidden_traces()
    bad = audit(xlsm) + audit(xlsx)
    for src_f in sorted(src.glob("*")):
        low = src_f.read_bytes().lower()
        bad += [f"{src_f.name} contains {t.decode('utf-8', errors='replace')}" for t in traces if t in low]
    if bad:
        print("IDENTITY TRACES FOUND:")
        print(chr(10).join(bad))
        return 1
    print("identity audit: clean")

    sums = "".join(f"{sha256(p)}  {p.name}" + chr(10) for p in (xlsm, xlsx, zp))
    (out / "SHA256SUMS.txt").write_text(sums, encoding="ascii", newline=chr(10))
    print(sums)

    # Keep the download page's checksum table in sync with the packages
    page = xlauto.ROOT / "docs" / "index.html"
    if page.exists():
        html = page.read_text(encoding="utf-8")
        for f in (xlsm, xlsx, zp):
            html = re.sub(r"(<td>" + re.escape(f.name) + r"</td><td class=\"hash\">)[0-9a-f]{64}",
                          lambda m, h=sha256(f): m.group(1) + h, html)
        page.write_text(html, encoding="utf-8")
        print("updated checksums in", page)
    return 0


if __name__ == "__main__":
    sys.exit(main())
