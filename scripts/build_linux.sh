#!/usr/bin/env bash
# Run only in the disposable native Linux build container used by Actions.
set -euo pipefail
: "${BUILD_VERSION:?Missing build version}"
: "${DEB_ARCH:?Missing Debian architecture}"
test "$(dpkg --print-architecture)" = "$DEB_ARCH"
test "$(getconf GNU_LIBC_VERSION)" = "glibc 2.41"
export DEBIAN_FRONTEND=noninteractive
apt-get -o Acquire::Retries=3 -o APT::Update::Error-Mode=any update
apt-get -o Acquire::Retries=3 install -y --no-install-recommends \
  binutils git desktop-file-utils xauth xvfb xdotool dbus python3-dbus python3-gi fonts-noto-cjk \
  libgl1 libegl1 libdbus-1-3 libfontconfig1 libx11-xcb1 libxcb-cursor0 libxcb-icccm4 \
  libxcb-image0 libxcb-keysyms1 libxcb-randr0 libxcb-render-util0 libxcb-shape0 libxcb-sync1 \
  libxcb-xfixes0 libxcb-xkb1 libxkbcommon-x11-0 libwayland-client0 libwayland-cursor0 \
  libwayland-egl1 libsm6 xdg-utils
python -m pip install --only-binary=:all: -r requirements.txt
python -m pip check
python scripts/write_build_version.py "$BUILD_VERSION"
python -m compileall -q main.py qt_app scripts tests pyinstaller_hooks utils
python tests/smoke_test_services.py
QT_QPA_PLATFORM=offscreen timeout 300 python -m unittest discover -s tests -p 'test_*.py' -v
python -m PyInstaller --noconfirm --clean DesktopTestTool.spec
python scripts/check_bundle.py dist/DesktopTestTool
python scripts/make_deb.py "$BUILD_VERSION" "$DEB_ARCH"
dpkg -i "dist/DesktopTestTool-linux-$DEB_ARCH.deb"
desktop-file-validate /usr/share/applications/screenshot-to-word.desktop
test -s /usr/share/pixmaps/screenshot-to-word.png
# Exercise the installed executable under an ordinary account with an isolated desktop.
useradd --create-home tester
runuser -u tester -- env HOME=/home/tester QT_QPA_PLATFORM=xcb XDG_SESSION_TYPE=x11 \
  timeout 60 dbus-run-session -- xvfb-run -a python scripts/smoke_linux.py
