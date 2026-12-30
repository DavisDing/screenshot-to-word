from __future__ import annotations

from pathlib import Path
import sys
import unittest

from PIL import Image


ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from scripts.check_bundle import check_contents, REQUIRED_MODULES


class BundleChecksTests(unittest.TestCase):
    def test_windows_installer_shows_directory_choice_for_current_user(self):
        lines = (ROOT / "installer/windows.iss").read_text(encoding="utf-8").splitlines()
        setup = lines[lines.index("[Setup]") + 1:lines.index("[Files]")]
        self.assertIn("DisableDirPage=no", setup)
        self.assertIn(r"DefaultDirName={localappdata}\Programs\DesktopTestTool", setup)
        self.assertIn("PrivilegesRequired=lowest", setup)

    def test_windows_installer_icon_is_ico(self):
        installer = ROOT / "installer/windows.iss"
        setting = next(
            line for line in installer.read_text(encoding="utf-8").splitlines()
            if line.startswith("SetupIconFile=")
        )
        icon_path = installer.parent / setting.split("=", 1)[1]
        with Image.open(icon_path, formats=["ICO"]) as icon:
            icon.load()

    def paths(self, platform: str) -> list[str]:
        prefix = "Contents/Resources/" if platform == "darwin" else "_internal/"
        paths = [prefix + name for name in (
            "icon.ico", "assets/icon.png", "assets/hero.png", "assets/chevron-down.svg",
            "docx/templates/default.docx",
        )]
        suffix = ".pyd" if platform == "win32" else ".abi3.so"
        paths.extend(prefix + name + suffix for name in (
            "PySide6/QtCore", "PySide6/QtGui", "PySide6/QtWidgets", "PySide6/QtSvg",
            "shiboken6/Shiboken", "lxml/etree",
        ))
        plugins = ("platforms/qwindows.dll", "imageformats/qsvg.dll") if platform == "win32" else (
            "platforms/libqcocoa.dylib", "imageformats/libqsvg.dylib",
        )
        if platform == "linux":
            paths.append(prefix + "PySide6/QtDBus.abi3.so")
            plugins = ("platforms/libqxcb.so", "platforms/libqwayland-generic.so", "imageformats/libqsvg.so")
        paths.extend(prefix + "PySide6/Qt/plugins/" + name for name in plugins)
        return paths

    def test_both_platform_layouts(self):
        for platform in ("win32", "darwin"):
            with self.subTest(platform=platform):
                self.assertEqual(check_contents(self.paths(platform), REQUIRED_MODULES, platform), [])

    def test_linux_requires_portal_and_both_display_plugins(self):
        paths = self.paths("linux")
        modules = REQUIRED_MODULES | {"qt_app.services.portal"}
        self.assertEqual(check_contents(paths, modules, "linux"), [])
        self.assertIn("Missing bundled module: qt_app.services.portal",
                      check_contents(paths, REQUIRED_MODULES, "linux"))
        for missing in ("libqwayland-generic.so", "libqxcb.so", "libqsvg.so", "QtDBus.abi3.so"):
            with self.subTest(missing=missing):
                self.assertTrue(check_contents([p for p in paths if not p.endswith(missing)], modules, "linux"))

    def test_missing_runtime_resources_or_plugins_fail(self):
        for missing in ("hero.png", "chevron-down.svg", "default.docx", "qwindows.dll", "qsvg.dll", "Shiboken.pyd"):
            with self.subTest(missing=missing):
                paths = [path for path in self.paths("win32") if not path.endswith(missing)]
                self.assertTrue(check_contents(paths, REQUIRED_MODULES, "win32"))

    def test_missing_delayed_import_or_pillow_fails(self):
        for missing in ("qt_app.services.word_service", "qt_app.ui.log_view", "qt_app.ui.folder_button",
                        "PIL.Image", "PySide6.support.deprecated"):
            with self.subTest(missing=missing):
                errors = check_contents(self.paths("darwin"), REQUIRED_MODULES - {missing}, "darwin")
                self.assertIn(f"Missing bundled module: {missing}", errors)

    def test_unused_stacks_fail_for_dll_framework_and_qml_data(self):
        for extra in (
            "_internal/PySide6/Qt6WebEngineCore.dll",
            "Contents/Frameworks/QtQuick.framework/Versions/A/QtQuick",
            "_internal/PySide6/QtMultimedia.pyd",
            "_internal/PySide6/Qt6Qml.dll",
            "_internal/PySide6/Qt3DCore.pyd",
            "_internal/PySide6/Qt/plugins/platforminputcontexts/qtvirtualkeyboardplugin.dll",
            "_internal/PySide6/Qt/qml/Qt/labs/qmldir",
        ):
            with self.subTest(extra=extra):
                errors = check_contents(self.paths("win32") + [extra], REQUIRED_MODULES, "win32")
                self.assertTrue(any("Unused Qt stacks" in error for error in errors))


if __name__ == "__main__":
    unittest.main()
