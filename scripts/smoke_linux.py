"""CI only. Check the installed GUI and real X11 capture inside a disposable Xvfb display."""
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
import time

from PySide6.QtWidgets import QApplication
from PIL import Image

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from qt_app.services.logger import AppLogger
from qt_app.services.paths import get_base_path, get_log_dir
from qt_app.services.portal import capture_desktop
from qt_app.services.screenshot_service import ScreenshotService
from qt_app.version import VERSION_LABEL


def check_portal_transport(shot):
    # The private D-Bus session has no desktop backend. Exercise the real wire
    # protocol against a fixture, without claiming compositor/permission coverage.
    with subprocess.Popen(["/usr/bin/python3", str(ROOT / "tests/portal_fixture.py"), shot.as_uri()],
                          stdout=subprocess.PIPE, text=True) as fixture:
        try:
            if fixture.stdout.readline().strip() != "ready":
                raise RuntimeError("Portal fixture failed to start")
            pixmap = capture_desktop()
            assert not pixmap.isNull() and shot.exists()
        finally:
            fixture.terminate()


def main():
    app = QApplication([])
    assert app.platformName() == "xcb"
    command = "/opt/screenshot-to-word/DesktopTestTool"
    client = subprocess.Popen([command], cwd=Path.home())
    try:
        for _ in range(100):
            if client.poll() is not None:
                raise RuntimeError(f"Installed application exited with {client.returncode}")
            found = subprocess.run(["xdotool", "search", "--onlyvisible", "--pid", str(client.pid),
                                    "--all", "--name", "Screenshot To Word"], capture_output=True)
            if found.returncode == 0:
                time.sleep(0.4)
                break
            time.sleep(0.2)
        else:
            raise RuntimeError("No visible application window")
        assert VERSION_LABEL in (get_log_dir(get_base_path()) / "output.log").read_text(encoding="utf-8")
        with TemporaryDirectory() as tmp:
            logger = AppLogger(Path(tmp) / "smoke.log")
            try:
                shot = ScreenshotService(Path(tmp), logger).capture_fullscreen()
                with Image.open(shot) as image:
                    low, high = image.convert("L").getextrema()
                    assert low < high
                check_portal_transport(shot)
            finally:
                logger.close()
    finally:
        if client.poll() is None:
            client.terminate()
            client.wait(timeout=5)


if __name__ == "__main__":
    main()
