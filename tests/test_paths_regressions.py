from __future__ import annotations

from pathlib import Path
import sys
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from qt_app.services.paths import ensure_app_dirs, get_base_path, get_log_dir, get_temp_dir


class AppPathRegressionTests(unittest.TestCase):
    def test_frozen_macos_data_and_runtime_directories_are_outside_app_bundle(self) -> None:
        with TemporaryDirectory() as temporary:
            home = Path(temporary)
            with patch("qt_app.services.paths.sys.platform", "darwin"), \
                 patch.object(sys, "frozen", True, create=True), \
                 patch("qt_app.services.paths.Path.home", return_value=home):
                base_path = get_base_path()
                log_dir = get_log_dir(base_path)
                temp_dir = get_temp_dir(base_path)
                ensure_app_dirs(base_path)

            self.assertEqual(base_path, home / "Documents" / "Screenshot To Word")
            self.assertEqual(log_dir, home / "Library" / "Logs" / "Screenshot To Word")
            self.assertEqual(temp_dir, home / "Library" / "Caches" / "Screenshot To Word" / "Temp")
            self.assertTrue((base_path / "excel_input").is_dir())
            self.assertTrue((base_path / "word_output").is_dir())
            self.assertTrue(log_dir.is_dir())
            self.assertTrue(temp_dir.is_dir())

    def test_source_and_frozen_windows_data_paths_keep_existing_behavior(self) -> None:
        with TemporaryDirectory() as temporary:
            executable = Path(temporary) / "DesktopTestTool.exe"
            with patch("qt_app.services.paths.sys.platform", "win32"), \
                 patch.object(sys, "frozen", True, create=True), \
                 patch("qt_app.services.paths.sys.executable", str(executable)):
                self.assertEqual(get_base_path(), executable.resolve().parent)

            with patch("qt_app.services.paths.sys.platform", "darwin"), \
                 patch.object(sys, "frozen", False, create=True):
                self.assertEqual(
                    get_base_path(),
                    Path(__file__).resolve().parents[1],
                )


if __name__ == "__main__":
    unittest.main()
