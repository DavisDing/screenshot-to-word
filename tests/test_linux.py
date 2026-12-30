"""Linux packaging layout and desktop interaction contracts. No real desktop capture."""
from __future__ import annotations

import os
from pathlib import Path
import sys
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import Mock, patch

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PIL import Image
from PySide6.QtCore import QUrl
from PySide6.QtWidgets import QApplication

from qt_app.services.paths import ensure_app_dirs, get_base_path, get_log_dir, get_temp_dir
from qt_app.services.screenshot_service import CaptureCancelled, ScreenshotService, use_portal
from scripts.make_deb import deb_version, stage


class LinuxPackages(unittest.TestCase):
    def test_versions(self):
        self.assertEqual(deb_version("v2.1.0"), "2.1.0")
        self.assertEqual(deb_version("v2.1.0-rc.1"), "2.1.0~rc.1")
        self.assertEqual(deb_version("dev-123abcd"), "0~dev.123abcd")
        with self.assertRaises(ValueError):
            deb_version("v2.1.0\nArchitecture: unknown")

    def test_package_arch_and_layout(self):
        for arch, machine in (("amd64", 62), ("arm64", 183)):
            with self.subTest(arch=arch), TemporaryDirectory() as temp:
                source = Path(temp) / "dist"
                source.mkdir()
                executable = source / "DesktopTestTool"
                executable.write_bytes(b"\x7fELF\x02\x01" + bytes(12) + machine.to_bytes(2, "little"))
                executable.chmod(0o755)
                root = Path(temp) / "root"
                with self.assertRaisesRegex(ValueError, "architecture"):
                    stage(source, root, "v2.1.0", "arm64" if arch == "amd64" else "amd64")
                stage(source, root, "v2.1.0", arch)
                control = (root / "DEBIAN/control").read_text()
                self.assertIn(f"Architecture: {arch}\n", control)
                self.assertIn("libc6 (>= 2.41)", control)
                desktop = (root / "usr/share/applications/screenshot-to-word.desktop").read_text(encoding="utf-8")
                self.assertIn("Exec=/opt/screenshot-to-word/DesktopTestTool", desktop)
                self.assertTrue((root / "usr/share/pixmaps/screenshot-to-word.png").is_file())
                self.assertEqual((root / "opt/screenshot-to-word/DesktopTestTool").read_bytes(), executable.read_bytes())

    def test_unprivileged_paths_and_xdg_overrides(self):
        with TemporaryDirectory() as temp, patch.object(sys, "platform", "linux"), \
             patch.object(sys, "frozen", True, create=True), patch("pathlib.Path.home", return_value=Path(temp)), \
             patch.dict(os.environ, XDG_DATA_HOME="relative", XDG_STATE_HOME="", XDG_CACHE_HOME=""):
            home = Path(temp)
            self.assertEqual(get_base_path(), home / ".local/share/screenshot-to-word")
            self.assertEqual(get_log_dir(get_base_path()), home / ".local/state/screenshot-to-word/logs")
            self.assertEqual(get_temp_dir(get_base_path()), home / ".cache/screenshot-to-word/Temp")
            with patch.dict(os.environ, XDG_DATA_HOME=str(home / "data"), XDG_STATE_HOME=str(home / "state"),
                            XDG_CACHE_HOME=str(home / "cache")):
                base = get_base_path()
                ensure_app_dirs(base)
                for path in ("data/screenshot-to-word/excel_input", "data/screenshot-to-word/word_output",
                             "state/screenshot-to-word/logs", "cache/screenshot-to-word/Temp"):
                    self.assertTrue((home / path).is_dir())

    def test_display_backend(self):
        with patch.object(sys, "platform", "linux"), patch.dict(os.environ, XDG_SESSION_TYPE="x11"):
            self.assertFalse(use_portal("xcb"))
            self.assertTrue(use_portal("wayland-egl"))
            with patch.dict(os.environ, XDG_SESSION_TYPE="wayland"):
                self.assertTrue(use_portal("xcb"))
                self.assertFalse(use_portal("offscreen"))


@unittest.skipIf(sys.platform == "win32", "QtDBus is only required by the Linux client")
class PortalTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])

    def test_portal_keeps_original_and_uses_independent_copy(self):
        with TemporaryDirectory() as tmp:
            raw = Path(tmp) / "原图 1.png"
            Image.new("RGB", (55, 33), "green").save(raw)
            original = raw.read_bytes()
            service = ScreenshotService(Path(tmp) / "temp", Mock())
            uri = QUrl.fromLocalFile(str(raw)).toString()
            with patch("qt_app.services.screenshot_service.use_portal", return_value=True), \
                 patch("qt_app.services.portal._request", return_value=(0, {"uri": uri})):
                shot = service.capture_fullscreen()
            self.assertEqual(shot.parent, service.temp_dir)
            with Image.open(shot) as image:
                self.assertEqual(image.size, (55, 33))
            shot.unlink()
            self.assertEqual(raw.read_bytes(), original)

    def test_cancel_restores_panel_without_starting_annotation(self):
        from qt_app.ui.control_window import ControlWindow
        from qt_app.models.test_case import TestItem
        service = Mock()
        service.capture_fullscreen.side_effect = CaptureCancelled
        item = TestItem(2, "登录", "成功")
        panel = ControlWindow([item], Mock(), service, Mock(), Mock())
        self.addCleanup(panel.close)
        with patch.object(panel, "_restore_panel") as restore, \
             patch("qt_app.ui.control_window.QMessageBox.critical", side_effect=AssertionError), \
             patch("qt_app.ui.control_window.AnnotatorWindow") as editor:
            panel._do_capture(item)
            restore.assert_called_once()
            editor.assert_not_called()
            self.assertFalse(panel.current_saved)
            self.assertEqual(panel.index, 0)

    def test_cancel_denial_or_nonlocal_result(self):
        from qt_app.services.portal import capture_desktop
        for result, error in (((1, {}), CaptureCancelled), ((2, {}), RuntimeError),
                              ((0, {"uri": "https://example.invalid/a.png"}), RuntimeError),
                              ((0, {}), RuntimeError)):
            with self.subTest(result=result), patch("qt_app.services.portal._request", return_value=result):
                with self.assertRaises(error):
                    capture_desktop()

    def test_timeout_closes_request_and_removes_listener(self):
        from qt_app.services.portal import _request, QDBusMessage
        bus = Mock()
        bus.baseService.return_value = ":1.42"
        reply = bus.call.return_value
        reply.signature.return_value = "o"
        reply.type.return_value = QDBusMessage.MessageType.ReplyMessage
        reply.arguments.return_value = [Mock()]
        reply.arguments.return_value[0].path.return_value = "/org/freedesktop/portal/desktop/request/alternate"
        with self.assertRaisesRegex(RuntimeError, "超时"):
            _request(bus, timeout_ms=10)
        self.assertEqual(bus.send.call_args.args[0].member(), "Close")
        self.assertEqual(bus.connect.call_args_list, bus.disconnect.call_args_list)
