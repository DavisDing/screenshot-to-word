"""Qt flow checks with real Excel/Word services; no screen capture or native GUI acceptance."""
from __future__ import annotations

import os
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from pathlib import Path
import sys
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from docx import Document
from openpyxl import Workbook, load_workbook
from PIL import Image
from PySide6.QtGui import QPixmap
from PySide6.QtWidgets import QApplication, QDialog

from qt_app.services.excel_service import ExcelService
from qt_app.services.logger import AppLogger
from qt_app.services.screenshot_service import ScreenshotService
from qt_app.ui.main_window import MainWindow
from qt_app.ui.excel_mapping_dialog import ExcelMappingDialog


class ExecutionFlowTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])
        cls.app.setQuitOnLastWindowClosed(False)

    def setUp(self):
        self.temporary = TemporaryDirectory()
        self.addCleanup(self.temporary.cleanup)
        self.base = Path(self.temporary.name)
        self.path = self.base / "two_sheets.xlsx"
        workbook = Workbook()
        workbook.active.title = "第一张"
        workbook.active.append(["测试名称", "验证点", "测试结果"])
        workbook.active.append(["登录", "登录成功", None])
        second = workbook.create_sheet("第二张")
        second.append(["Status", "Case Name", "Check Point"])
        second.append([None, "支付", "支付成功"])
        workbook.active = 1
        workbook.save(self.path)
        workbook.close()
        self.logger = AppLogger(self.base / "logs/output.log")
        self.addCleanup(self.logger.close)
        # Static message boxes run a nested event loop, even on the offscreen
        # platform. Never wait for human interaction in an automated test.
        information = patch("qt_app.ui.control_window.QMessageBox.information")
        self.information = information.start()
        self.addCleanup(information.stop)
        critical = patch(
            "qt_app.ui.control_window.QMessageBox.critical",
            side_effect=AssertionError("Unexpected error dialog"),
        )
        self.critical = critical.start()
        self.addCleanup(critical.stop)
        self.window = MainWindow(self.base, self.logger)
        self.addCleanup(self.cleanup_window)

    def cleanup_window(self):
        if self.window.control_panel is not None:
            self.window.control_panel.reject()
        if self.window.excel_service is not None:
            self.window.excel_service.close()
        self.window.close()
        self.app.processEvents()
        self.logger.set_sink(None)
        self.app.setQuitOnLastWindowClosed(False)

    def test_mapping_execution_and_word_excel_persistence_cross_sheet_boundary(self):
        dialogs = []

        def confirm(dialog):
            dialogs.append(dialog.preview.sheet_name)
            return QDialog.DialogCode.Accepted

        with patch("qt_app.ui.main_window.QFileDialog.getOpenFileName", return_value=(str(self.path), "")), \
             patch.object(ExcelMappingDialog, "exec", confirm):
            self.window.select_and_run()
        panel = self.window.control_panel
        self.assertEqual(dialogs, ["第一张", "第二张"])
        self.assertEqual([(item.sheet_name, item.row_index) for item in panel.items], [("第一张", 2), ("第二张", 2)])
        image = self.base / "annotated.png"
        Image.new("RGB", (80, 40), "blue").save(image)
        with patch("qt_app.ui.control_window.QMessageBox.information") as finished:
            for sheet in dialogs:
                item = panel._current()
                self.assertEqual(item.sheet_name, sheet)
                self.assertIn(sheet, panel.windowTitle())
                panel.last_image = image
                self.assertTrue(panel._save_current_result(item, image))
                panel.finish_current()
            self.assertEqual(finished.call_count, 1)
        self.assertIsNone(self.window.control_panel)
        saved = load_workbook(self.path)
        try:
            self.assertEqual(saved["第一张"]["C2"].value, "已执行")
            self.assertEqual(saved["第二张"]["A2"].value, "已执行")
            self.assertEqual(saved["第二张"]["B2"].value, "支付")
        finally:
            saved.close()
        for case in ("登录", "支付"):
            report = Document(self.base / "word_output" / f"{case}.docx")
            self.assertEqual(report.paragraphs[0].text, case)
            self.assertEqual(len(report.inline_shapes), 1)

    def test_same_case_name_across_sheets_has_separate_word_reports(self):
        workbook = load_workbook(self.path)
        workbook["第一张"]["A2"] = "共同用例"
        workbook["第二张"]["B2"] = "共同用例"
        workbook.save(self.path)
        workbook.close()
        with patch("qt_app.ui.main_window.QFileDialog.getOpenFileName", return_value=(str(self.path), "")), \
             patch.object(ExcelMappingDialog, "exec", return_value=QDialog.DialogCode.Accepted):
            self.window.select_and_run()
        panel = self.window.control_panel
        image = self.base / "annotated.png"
        Image.new("RGB", (80, 40), "blue").save(image)
        panel.last_image = image
        first = panel._current()
        self.assertTrue(panel._save_current_result(first, image))
        panel.finish_current()
        panel.last_image = image
        second = panel._current()
        self.assertTrue(panel._save_current_result(second, image))
        panel.finish_current()
        reports = list((self.base / "word_output").glob("*.docx"))
        self.assertEqual(len(reports), 2)
        self.assertTrue(all(len(Document(path).inline_shapes) == 1 for path in reports))
        self.information.assert_called_once()

    def test_cancel_second_mapping_creates_no_execution_or_partial_writes(self):
        original = self.path.read_bytes()
        with patch("qt_app.ui.main_window.QFileDialog.getOpenFileName", return_value=(str(self.path), "")), \
             patch.object(ExcelMappingDialog, "exec", side_effect=[QDialog.DialogCode.Accepted, QDialog.DialogCode.Rejected]):
            self.window.select_and_run()
        self.assertIsNone(self.window.control_panel)
        self.assertIsNone(self.window.excel_service.workbook)
        self.assertEqual(self.path.read_bytes(), original)
        self.assertEqual(list((self.base / "word_output").glob("*.docx")), [])

    def test_skip_and_end_leave_other_sheets_pending(self):
        original = self.path.read_bytes()
        with patch("qt_app.ui.main_window.QFileDialog.getOpenFileName", return_value=(str(self.path), "")), \
             patch.object(ExcelMappingDialog, "exec", return_value=QDialog.DialogCode.Accepted):
            self.window.select_and_run()
        panel = self.window.control_panel
        panel.skip_current()
        self.assertEqual(panel._current().sheet_name, "第二张")
        panel.reject()
        self.assertEqual(self.path.read_bytes(), original)
        self.assertEqual(list((self.base / "word_output").glob("*.docx")), [])

    def test_save_failure_keeps_image_and_retry_does_not_duplicate_word_entry(self):
        with patch("qt_app.ui.main_window.QFileDialog.getOpenFileName", return_value=(str(self.path), "")), \
             patch.object(ExcelMappingDialog, "exec", return_value=QDialog.DialogCode.Accepted):
            self.window.select_and_run()
        panel = self.window.control_panel
        image = self.base / "retry.png"
        Image.new("RGB", (80, 40), "blue").save(image)
        panel.last_image = image
        original_mark = panel.excel_service.mark_executed
        attempts = 0

        def fail_once(*args, **kwargs):
            nonlocal attempts
            attempts += 1
            if attempts == 1:
                raise OSError("临时锁定")
            return original_mark(*args, **kwargs)

        with patch("qt_app.ui.control_window.QMessageBox.critical"), \
             patch.object(panel.excel_service, "mark_executed", side_effect=fail_once):
            self.assertFalse(panel._save_current_result(panel._current(), image))
            self.assertTrue(panel.finish_btn.isEnabled())
            self.assertEqual(panel.finish_btn.text(), "重试保存")
            panel.finish_current()

        report = self.base / "word_output" / "登录.docx"
        self.assertEqual(len(Document(report).inline_shapes), 1)
        saved = load_workbook(self.path)
        try:
            self.assertEqual(saved["第一张"]["C2"].value, "已执行")
        finally:
            saved.close()

    def test_identical_captures_are_new_entries_on_each_execution(self):
        image = self.base / "same.png"
        Image.new("RGB", (80, 40), "blue").save(image)
        second = self.base / "second.xlsx"
        for source, step in [(self.path, "单击确定"), (second, "验证跳转"), (second, "验证跳转")]:
            book = Workbook()
            book.active.append(["测试名称", "验证点", "步骤描述", "测试结果"])
            book.active.append(["登录", "成功", step, None])
            book.save(source)
            book.close()
            with patch("qt_app.ui.main_window.QFileDialog.getOpenFileName", return_value=(str(source), "")), \
                 patch.object(ExcelMappingDialog, "exec", return_value=QDialog.DialogCode.Accepted):
                self.window.select_and_run()
            panel = self.window.control_panel
            self.assertTrue(panel._save_current_result(panel._current(), image))
            panel.finish_current()
            saved = load_workbook(source)
            self.assertEqual(saved.active["D2"].value, "已执行")
            saved.close()

        report = Document(self.base / "word_output" / "登录.docx")
        self.assertEqual([p.text for p in report.paragraphs if p.text], [
            "登录", "验证点：成功", "步骤描述：单击确定", "步骤描述：验证跳转", "步骤描述：验证跳转",
        ])
        self.assertEqual(len(report.inline_shapes), 3)
        self.assertEqual(len({s._inline.docPr.get("descr") for s in report.inline_shapes}), 3)

    def test_workbook_lock_covers_word_insertion_and_busy_retry(self):
        with patch("qt_app.ui.main_window.QFileDialog.getOpenFileName", return_value=(str(self.path), "")), \
             patch.object(ExcelMappingDialog, "exec", return_value=QDialog.DialogCode.Accepted):
            self.window.select_and_run()
        panel = self.window.control_panel
        other = ExcelService(self.logger)
        self.addCleanup(other.close)
        other.load_all(self.path, {p.sheet_name: p.suggested_mapping for p in other.preview_all(self.path)})
        image = self.base / "retry.png"
        Image.new("RGB", (80, 40), "blue").save(image)
        original = self.path.read_bytes()
        with other.save_guard(), patch("qt_app.ui.control_window.QMessageBox.critical"):
            self.assertFalse(panel._save_current_result(panel._current(), image))
        self.assertEqual(self.path.read_bytes(), original)
        self.assertEqual(list((self.base / "word_output").glob("*.docx")), [])

        add_image = panel.word_service.add_image

        def check_lock(*args, **kwargs):
            with self.assertRaises(BlockingIOError):
                other.validate_for_save()
            return add_image(*args, **kwargs)

        with patch.object(panel.word_service, "add_image", side_effect=check_lock) as insert:
            panel.finish_current()
            insert.assert_called_once()
        self.assertEqual(len(Document(self.base / "word_output" / "登录.docx").inline_shapes), 1)
        with self.assertRaisesRegex(ValueError, "重新加载"):
            other.validate_for_save()

    def test_same_name_captures_use_independent_files_and_clean_up_on_failure(self):
        folder = self.base / "Temp"
        first = ScreenshotService(folder, self.logger)
        second = ScreenshotService(folder, self.logger)
        with patch("PySide6.QtGui.QGuiApplication.primaryScreen") as primary:
            screen = primary.return_value
            def capture(service, color):
                source = self.base / f"{color}.png"
                Image.new("RGB", (80, 40), color).save(source)
                screen.grabWindow.return_value = QPixmap(str(source))
                path = service.capture_fullscreen("同名/用例")
                self.assertEqual(path.parent, folder)
                return path

            original = capture(first, "red")
            content = original.read_bytes()
            path = capture(second, "blue")
            self.assertNotEqual(original, path)
            self.assertEqual(original.read_bytes(), content)
            self.assertNotEqual(path.read_bytes(), content)
            with patch.object(QPixmap, "save", return_value=False):
                self.assertIsNone(second.capture_fullscreen("同名/用例"))
            self.assertEqual(set(folder.glob("*.png")), {original, path})


if __name__ == "__main__":
    unittest.main()
