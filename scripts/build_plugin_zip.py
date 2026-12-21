"""Bangun ulang paket plugin in.torma Jersey Studio v3.1.

Paket rilis = kumpulan file dari repo + launcher root khusus paket.
Nama file hasil build TIDAK boleh berubah: web/public/downloads/ adalah
URL unduhan resmi yang dipakai tutorial.
"""

from pathlib import Path
import zipfile

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "web" / "public" / "downloads" / "inTorma-JerseyStudio-v3.1-Plugin.zip"

# Launcher root paket: dari root hasil ekstrak, bridge ada di src/desktop-bridge.
ROOT_LAUNCHER = (
    "@echo off\r\n"
    "title in.torma Jersey Studio v3.1\r\n"
    'powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0src\\desktop-bridge\\inTorma_Bridge.ps1"\r\n'
    "if errorlevel 1 pause\r\n"
)

FIXED_ENTRIES = [
    ("README_INSTALL.txt", ROOT / "docs" / "README_INSTALL.txt"),
    ("docs/LOGIC.md", ROOT / "docs" / "LOGIC.md"),
    ("samples/template_order_jersey_v3.csv", ROOT / "samples" / "template_order_jersey_v3.csv"),
    ("src/desktop-bridge/Install_Macro.ps1", ROOT / "src" / "desktop-bridge" / "Install_Macro.ps1"),
    ("src/desktop-bridge/Start_inTorma_Studio.bat", ROOT / "src" / "desktop-bridge" / "Start_inTorma_Studio.bat"),
    ("src/desktop-bridge/inTorma_Bridge.ps1", ROOT / "src" / "desktop-bridge" / "inTorma_Bridge.ps1"),
    ("src/vba/inTorma_JerseyStudio_v3.bas", ROOT / "src" / "vba" / "inTorma_JerseyStudio_v3.bas"),
]


def main() -> None:
    entries = list(FIXED_ENTRIES)
    ui_dir = ROOT / "src" / "docker-ui"
    for path in sorted(ui_dir.rglob("*")):
        if path.is_file():
            entries.append((path.relative_to(ROOT).as_posix(), path))

    with zipfile.ZipFile(OUT, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("Start_inTorma_Studio.bat", ROOT_LAUNCHER)
        for arcname, path in entries:
            zf.write(path, arcname)

    with zipfile.ZipFile(OUT) as zf:
        names = zf.namelist()
    print(f"[OK] {OUT.relative_to(ROOT)}: {len(names)} file, {OUT.stat().st_size} bytes")
    for name in names:
        print(f"     {name}")


if __name__ == "__main__":
    main()
