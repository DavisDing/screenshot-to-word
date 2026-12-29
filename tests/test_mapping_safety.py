from __future__ import annotations

import os
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from openpyxl import Workbook, load_workbook
from PySide6.QtCore import QCoreApplication, QEvent
from PySide6.QtWidgets import QApplication, QDialog

from qt_app.services.excel_service import ExcelService
from qt_app.services.logger import AppLogger
from qt_app.ui.excel_mapping_dialog import ExcelMappingDialog
from qt_app.ui.main_window import MainWindow
from utils.excel_schema import suggest_column_mapping


class MappingSafetyTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])

    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.base = Path(temp.name)
        self.path = self.base / "cases.xlsx"
        self.logger = AppLogger(self.base / "app.log")
        self.addCleanup(self.logger.close)
        self.excel = ExcelService(self.logger)
        self.addCleanup(self.excel.close)

    def write_workbook(self, headers, values):
        book = Workbook()
        book.active.append(headers)
        book.active.append(values)
        book.save(self.path)
        book.close()

    def test_expected_result_cannot_be_silently_overwritten(self):
        self.write_workbook(["测试名称", "验证点", "预期结果"], ["登录", "跳转", "显示用户首页"])
        original = self.path.read_bytes()
        preview = self.excel.preview(self.path)
        self.assertEqual(preview.missing_required_roles, ["测试结果"])
        self.assertEqual(preview.suggested_mapping["预期结果"], "预期结果")
        dialog = ExcelMappingDialog(preview)
        self.addCleanup(dialog.close)
        with patch("qt_app.ui.excel_mapping_dialog.QMessageBox.warning") as warning:
            dialog.accept()
            self.assertEqual(warning.call_args.args[1], "缺少必要列")
            dialog.combos["测试结果"].setCurrentIndex(3)
            dialog.accept()
            self.assertEqual(warning.call_args.args[1], "列映射冲突")
            self.assertEqual(dialog.result(), QDialog.DialogCode.Rejected)
        with self.assertRaisesRegex(ValueError, "不能共用"):
            self.excel.load(self.path, dialog.mapping())
        self.assertIsNone(self.excel.workbook)
        self.assertEqual(self.path.read_bytes(), original)

    def test_exact_headers_are_reserved_and_only_unique_read_fields_can_use_substrings(self):
        mapping, _ = suggest_column_mapping(["案例名", "验证点", "步骤描述", "状态说明"])
        self.assertEqual(mapping["测试名称"], "案例名")
        self.assertIsNone(mapping["步骤名称"])
        self.assertEqual(mapping["步骤描述"], "步骤描述")
        self.assertIsNone(mapping["测试结果"])
        mapping, _ = suggest_column_mapping(["步骤描述补充", "主验证点", "次验证点", "自定义用例名"])
        self.assertIsNone(mapping["步骤名称"])
        self.assertIsNone(mapping["步骤描述"])
        self.assertIsNone(mapping["验证点"])
        self.assertEqual(mapping["测试名称"], "自定义用例名")
        mapping, _ = suggest_column_mapping(["主验证点", "检查点", "Expected Result", "Step Name"])
        self.assertEqual(mapping["验证点"], "检查点")
        self.assertIsNone(mapping["测试结果"])
        self.assertIsNone(mapping["测试名称"])

    def test_ambiguous_result_headers_require_explicit_choice(self):
        for names in (["测试结果", "状态"], ["Status", "STATUS"], ["测试结果", "测试结果"]):
            with self.subTest(names=names):
                mapping, _ = suggest_column_mapping(names)
                self.assertIsNone(mapping["测试结果"])

    def test_duplicate_header_label_collision_preserves_manually_chosen_column(self):
        self.write_workbook(
            ["测试名称", "验证点", "测试结果", "测试结果(5)", "测试结果"],
            ["登录", "跳转", "旧结果", "勿改", None],
        )
        preview = self.excel.preview(self.path)
        self.assertIsNone(preview.suggested_mapping["测试结果"])
        self.assertEqual(len({column.header for column in preview.columns}), 5)
        dialog = ExcelMappingDialog(preview)
        self.addCleanup(dialog.close)
        dialog.combos["测试结果"].setCurrentIndex(5)
        with patch("qt_app.ui.excel_mapping_dialog.QMessageBox.warning", side_effect=AssertionError):
            dialog.accept()
        self.assertEqual(dialog.result(), QDialog.DialogCode.Accepted)
        items = self.excel.load(self.path, dialog.mapping())
        self.excel.mark_executed([items[0].row_index])
        saved = load_workbook(self.path)
        try:
            self.assertEqual(list(saved.active.values)[1][2:], ("旧结果", "勿改", "已执行"))
        finally:
            saved.close()

    def test_accepted_and_rejected_dialogs_are_released(self):
        self.write_workbook(["测试名称", "验证点", "测试结果"], ["登录", "跳转", "已执行"])
        window = MainWindow(self.base, self.logger)
        self.addCleanup(window.close)
        self.addCleanup(self.logger.set_sink, None)
        window._ensure_runtime_services()
        self.addCleanup(window.excel_service.close)
        for result in (QDialog.DialogCode.Rejected, QDialog.DialogCode.Accepted):
            with self.subTest(result=result), \
                 patch("qt_app.ui.main_window.QFileDialog.getOpenFileName", return_value=(str(self.path), "")), \
                 patch.object(ExcelMappingDialog, "exec", return_value=result), \
                 patch("qt_app.ui.main_window.QMessageBox.information"), \
                 patch("qt_app.ui.main_window.QMessageBox.critical", side_effect=AssertionError):
                window.select_and_run()
                QCoreApplication.sendPostedEvents(None, QEvent.Type.DeferredDelete)
                self.assertEqual(window.findChildren(ExcelMappingDialog), [])
