"""Offscreen launcher checks. Only the native pickers and OS shell are simulated."""
import os
from pathlib import Path
from tempfile import TemporaryDirectory
from threading import Thread
import unittest
from unittest.mock import patch

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from docx import Document
from PIL import Image
from PySide6.QtCore import Qt
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QFileDialog, QPushButton
from PySide6.QtGui import QAction, QKeySequence

from qt_app.services.logger import AppLogger
from qt_app.ui.main_window import MainWindow
from qt_app.ui.preferences import Preferences
from qt_app.ui.settings_dialog import SettingsDialog
from qt_app.ui.style import APP_QSS


class WorkspaceTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])
        cls.original_style = cls.app.styleSheet()
        cls.app.setStyleSheet(APP_QSS)

    @classmethod
    def tearDownClass(cls):
        cls.app.setStyleSheet(cls.original_style)

    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.base = Path(temp.name)
        self.path = self.base / "settings.json"
        self.source = self.base / "测试 用例"
        self.target = self.base / "新报告"
        self.source.mkdir()
        self.target.mkdir()
        self.logger = AppLogger(self.base / "logs" / "output.log")
        self.addCleanup(self.logger.close)
        self.addCleanup(self.logger.set_sink, None)
        self.win = MainWindow(self.base, self.logger)
        self.addCleanup(self.win.close)
        self.win.show()
        self.app.processEvents()

    def choose(self, dialog):
        with patch.object(QFileDialog, "getExistingDirectory", side_effect=[str(self.source), str(self.target), ""]):
            dialog.input_btn.click()
            dialog.output_btn.click()
            dialog.input_btn.click()
        self.assertEqual(dialog.draft().folders(self.base), (self.source, self.target))

    def test_switch_after_first_report_and_restart(self):
        self.win._ensure_runtime_services()
        self.addCleanup(self.win.excel_service.close)
        png = self.base / "test.png"
        Image.new("RGB", (70, 40)).save(png)
        original = self.win.word_service.add_image("登录", "成功", png)
        self.assertEqual(original.parent, self.base / "word_output")

        def save(dialog):
            self.choose(dialog)
            dialog.apply_btn.click()
            return dialog.result()

        with patch.object(SettingsDialog, "exec", save):
            self.win.settings_btn.click()
        self.assertEqual(self.win.output_btn.toolTip(), str(self.target))
        self.assertEqual(self.win.input_btn.toolTip(), str(self.source))
        with patch.object(QFileDialog, "getOpenFileName", return_value=("", "")) as picker:
            self.win.select_and_run()
        self.assertEqual(Path(picker.call_args.args[2]), self.source)
        report = self.win.word_service.add_image("登录", "成功", png)
        self.assertEqual(report.parent, self.target)
        self.assertEqual(len(Document(report).inline_shapes), 1)
        self.assertEqual(len(Document(original).inline_shapes), 1)
        restarted = MainWindow(self.base, self.logger)
        self.addCleanup(restarted.close)
        self.assertEqual(restarted.prefs.folders(self.base), (self.source, self.target))
        with patch("qt_app.ui.main_window.QDesktopServices.openUrl", return_value=True) as open_url:
            restarted.input_btn.click()
            restarted.output_btn.click()
            log_folder = next(b for b in restarted.log_view.findChildren(QPushButton)
                              if b.accessibleName() == "打开日志文件夹")
            log_folder.click()
        self.assertEqual([Path(call.args[0].toLocalFile()) for call in open_url.call_args_list],
                         [self.source, self.target, self.logger.log_file.parent])

    def test_cancel_reset_and_invalid_folders(self):
        dlg = SettingsDialog(self.win.prefs, self.path)
        self.addCleanup(dlg.close)
        self.choose(dlg)
        dlg.reject()
        self.assertFalse(self.path.exists())
        self.assertEqual(self.win.prefs, Preferences())
        dlg.start.setValue(13)
        dlg.reset_folders.click()
        self.assertEqual(dlg.draft(), Preferences(number_start=13))
        dlg.reset_page()
        self.assertEqual(dlg.draft(), Preferences())
        self.choose(dlg)
        self.target.rmdir()
        dlg.accept()
        self.assertIn("Word", dlg.error.text())
        self.assertFalse(self.path.exists())
        self.target.mkdir()
        with patch("qt_app.ui.preferences.NamedTemporaryFile", side_effect=PermissionError):
            dlg.accept()
        self.assertIn("不可写", dlg.error.text())
        self.assertFalse(self.path.exists())
        dlg.accept()
        self.assertEqual(Preferences.load(self.path).output_dir, str(self.target))
        self.source.rmdir()
        self.source.touch()
        with self.assertRaisesRegex(OSError, "Excel"):
            dlg.prefs.check_folders(self.base)
        for invalid in ("relative", 7, None, "bad\x00path"):
            with self.assertRaises(ValueError):
                Preferences(output_dir=invalid).validate()

    def test_disconnected_drive_preserves_config_and_blocks_execution(self):
        prefs = Preferences(input_dir=str(self.source), output_dir=str(self.target), number_start=9)
        prefs.save(self.path)
        self.target.rmdir()
        win = MainWindow(self.base, self.logger)
        self.addCleanup(win.close)
        with patch("qt_app.ui.main_window.QMessageBox.warning") as warning, \
             patch("qt_app.ui.main_window.QMessageBox.critical") as critical, \
             patch.object(QFileDialog, "getOpenFileName") as picker:
            win.output_btn.click()
            win.select_and_run()
            warning.assert_called_once()
            critical.assert_called_once()
            picker.assert_not_called()
        self.assertIsNone(win.excel_service)
        self.assertEqual(win.prefs, prefs)
        self.assertFalse(self.target.exists())
        self.target.mkdir()
        win._ensure_runtime_services()
        self.addCleanup(win.excel_service.close)
        self.assertEqual(win.word_service.output_dir, self.target)

    def test_log_search_filter_copy_expand_and_background_message(self):
        log = self.win.log_view
        self.logger.log("[警告] 清理失败")
        self.logger.log("[错误] 保存 Excel 失败\n<原文>")
        self.logger.log("[完成] 测试成功")
        log.search.setText("EXCEL")
        log.level.setCurrentText("错误")
        self.assertIn("保存 Excel 失败\n<原文>", log.toPlainText())
        self.assertNotIn("清理失败", log.toPlainText())
        with patch.object(QApplication, "clipboard") as clipboard:
            log.copy_btn.click()
            clipboard.return_value.setText.assert_called_once_with(log.toPlainText())
        log.level.setCurrentText("警告")
        self.assertFalse(log.copy_btn.isEnabled())
        self.assertTrue(log.empty.isVisible())
        thread = Thread(target=self.logger.log, args=("[警告] Excel 只读",))
        thread.start()
        thread.join()
        self.app.processEvents()
        self.assertIn("Excel 只读", log.toPlainText())
        self.assertTrue(log.copy_btn.isEnabled())
        log.search.clear()
        log.table.selectRow(1)
        with patch.object(QApplication, "clipboard") as clipboard:
            log.copy()
            self.assertIn("清理失败", clipboard.return_value.setText.call_args.args[0])
            self.assertNotIn("只读", clipboard.return_value.setText.call_args.args[0])
        log.expand_btn.click()
        self.assertTrue(self.win.workspace.isHidden())
        log.expand_btn.click()
        self.assertFalse(self.win.workspace.isHidden())
        log.toggle.click()
        self.logger.log("[警告] 测试折叠")
        self.assertTrue(log.table.isHidden())
        log.expand_btn.click()
        self.assertTrue(log.table.isVisible())
        self.assertIn("测试折叠", log.toPlainText())
        log.toggle.click()
        self.assertFalse(self.win.workspace.isHidden())
        self.assertIn("测试成功", self.logger.log_file.read_text(encoding="utf-8"))

    def test_system_appearance_preserves_log_filter_and_updates_existing_rows(self):
        log = self.win.log_view
        self.logger.log("[错误] 无法保存")
        log.level.setCurrentText("错误")
        previous = log.toPlainText()
        light = log.table.item(1, 1).foreground().color()
        try:
            self.win.apply_appearance(Qt.ColorScheme.Dark)
            self.assertNotEqual(log.table.item(1, 1).foreground().color(), light)
            self.logger.log("[错误] 第二条")
            self.assertEqual(log.table.item(1, 1).foreground(), log.table.item(2, 1).foreground())
            self.assertTrue(log.toPlainText().startswith(previous))
            self.assertNotIn("[启动]", log.toPlainText())
        finally:
            self.win.apply_appearance(Qt.ColorScheme.Light)
        self.assertEqual(log.table.item(1, 1).foreground().color(), light)

    def test_mac_settings_action_and_window_modality(self):
        with patch("qt_app.ui.main_window.sys.platform", "darwin"):
            window = MainWindow(self.base, self.logger)
            self.addCleanup(window.close)
            actions = [a for a in window.findChildren(QAction)
                       if a.menuRole() == QAction.MenuRole.PreferencesRole]
            self.assertEqual(len(actions), 1)
            self.assertEqual(actions[0].shortcut(), QKeySequence("Ctrl+,"))
            opened = []

            def inspect_dialog(dialog):
                opened.append(dialog.windowModality())
                return 0

            with patch.object(SettingsDialog, "exec", inspect_dialog):
                actions[0].trigger()
            self.assertEqual(opened, [Qt.WindowModality.WindowModal])

    def test_small_window_long_paths_and_switch_keyboard(self):
        self.win.resize(780, 560)
        path = self.base / ("Long folder " * 20) / "报告"
        self.win.output_btn.set_path(path)
        self.app.processEvents()
        button = self.win.output_btn
        self.assertEqual(button.toolTip(), str(path))
        self.assertLess(len(button.caption.text()), len(str(path)))
        self.assertGreater(self.win.log_view.table.viewport().height(), 30)
        dlg = SettingsDialog(self.win.prefs, self.path)
        self.addCleanup(dlg.close)
        dlg.show()
        self.app.processEvents()
        QTest.keyClick(dlg.remember, Qt.Key.Key_Space)
        self.assertFalse(dlg.draft().remember)
        self.assertTrue(self.win.prefs.remember)
