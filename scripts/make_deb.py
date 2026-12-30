"""Package a native PyInstaller Linux onedir bundle without dereferencing its symlinks."""
from __future__ import annotations

import argparse
from pathlib import Path
import re
import shutil
import subprocess
from tempfile import TemporaryDirectory

ROOT = Path(__file__).resolve().parents[1]
MACHINES = {62: "amd64", 183: "arm64"}
PACKAGE = "screenshot-to-word"


def deb_version(version: str) -> str:
    if re.fullmatch(r"dev-[0-9a-f]{7}", version):
        return "0~" + version.replace("-", ".")
    if not re.fullmatch(r"v\d+\.\d+\.\d+(?:-[a-zA-Z0-9]+(?:[.-][a-zA-Z0-9]+)*)?", version):
        raise ValueError("Expected a release tag or development build version")
    return version[1:].replace("-", "~", 1).replace("-", ".")


def architecture(executable: Path) -> str:
    with executable.open("rb") as stream:
        header = stream.read(20)
    machine = int.from_bytes(header[18:20], "little")
    if not header.startswith(b"\x7fELF\x02\x01") or machine not in MACHINES:
        raise ValueError("Expected an x86_64 or ARM64 little-endian Linux executable")
    return MACHINES[machine]


def stage(bundle: Path, root: Path, version: str, arch: str) -> None:
    if architecture(bundle / "DesktopTestTool") != arch:
        raise ValueError("Bundle architecture differs from target")
    version = deb_version(version)
    shutil.copytree(bundle, root / "opt" / PACKAGE, symlinks=True)
    apps = root / "usr/share/applications"
    apps.mkdir(parents=True)
    shutil.copyfile(ROOT / "installer/linux/screenshot-to-word.desktop", apps / f"{PACKAGE}.desktop")
    icons = root / "usr/share/pixmaps"
    icons.mkdir(parents=True)
    shutil.copyfile(ROOT / "assets/icon.png", icons / f"{PACKAGE}.png")
    meta = root / "DEBIAN"
    meta.mkdir()
    (meta / "control").write_text(f"""Package: {PACKAGE}
Version: {version}
Architecture: {arch}
Section: utils
Priority: optional
Maintainer: DavisDing <DavisDing@users.noreply.github.com>
Depends: libc6 (>= 2.41), libstdc++6, libgl1, libegl1, libdbus-1-3, libfontconfig1, libx11-xcb1,
 libxcb-cursor0, libxcb-icccm4, libxcb-image0, libxcb-keysyms1, libxcb-randr0,
 libxcb-render-util0, libxcb-shape0, libxcb-sync1, libxcb-xfixes0, libxcb-xkb1,
 libxkbcommon-x11-0, libwayland-client0, libwayland-cursor0, libwayland-egl1, libsm6, xdg-utils
Recommends: xdg-desktop-portal
Description: Screenshot To Word desktop client
 Annotate test screenshots, generate Word reports and update Excel workbooks.
""", encoding="utf-8")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("version")
    parser.add_argument("arch", choices=MACHINES.values())
    args = parser.parse_args()
    output = ROOT / "dist" / f"DesktopTestTool-linux-{args.arch}.deb"
    with TemporaryDirectory() as temporary:
        staging = Path(temporary) / "root"
        stage(ROOT / "dist/DesktopTestTool", staging, args.version, args.arch)
        subprocess.run(["dpkg-deb", "--root-owner-group", "-Zxz", "--build", staging, output], check=True)


if __name__ == "__main__":
    main()
