"""Offscreen Qt integration with real PNG, DOCX, workbook and preference files."""
from __future__ import annotations

import os
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import Mock, patch
from zipfile import ZipFile

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from docx import Document
from openpyxl import Workbook, load_workbook
from PySide6.QtCore import QPoint, QRect, QSize, Qt
from PySide6.QtGui import QColor, QImage, QKeySequence
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QDialog, QLabel

from qt_app.models.test_case import TestItem
from qt_app.services.excel_service import ColumnInfo, ExcelPreview
from qt_app.services.logger import AppLogger
from qt_app.ui.annotator_window import AnnotatorWindow, AnnotationCanvas
from qt_app.ui.control_window import ControlWindow
from qt_app.ui.excel_mapping_dialog import ExcelMappingDialog
from qt_app.ui.main_window import MainWindow
from qt_app.ui.preferences import DEFAULT_KEYS, Preferences, Style, validate_keys
from qt_app.ui.settings_dialog import SettingsDialog
from qt_app.ui.style import APP_QSS

LEFT = Qt.MouseButton.LeftButton


class EditorWorkflow(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])
        cls.app.setQuitOnLastWindowClosed(False)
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
        self.image = self.base / "test.png"
        self.logger = AppLogger(self.base / "test.log")
        self.addCleanup(self.logger.close)
        raw = QImage(400, 260, QImage.Format.Format_ARGB32)
        raw.fill(QColor("white"))
        self.assertTrue(raw.save(str(self.image)))
        self.canvas = AnnotationCanvas(self.image)
        self.addCleanup(self.canvas.close)

    def show(self, widget):
        widget.show()
        self.app.processEvents()
        self.addCleanup(widget.close)
        return widget

    def drag(self, tool, start, end, modifiers=Qt.KeyboardModifier.NoModifier):
        c = self.canvas
        if tool != c.tool:
            c.set_tool(tool)
        QTest.mousePress(c, LEFT, modifiers, QPoint(*start))
        QTest.mouseMove(c, QPoint(*end))
        QTest.mouseRelease(c, LEFT, modifiers, QPoint(*end))

    def test_settings_record_conflict_cancel_reset_and_restart(self):
        prefs = Preferences()
        prefs.styles["rect"] = Style(width=22)
        dlg = self.show(SettingsDialog(prefs, self.path, shortcuts=True))
        dlg.editors["arrow"].setFocus()
        QTest.keyClick(dlg.editors["arrow"], Qt.Key.Key_R)
        self.assertFalse(dlg.apply_btn.isEnabled())
        self.assertIn("矩形", dlg.error.text())
        dlg.editors["arrow"].setKeySequence(QKeySequence("Shift+G"))
        dlg.editors["capture"].setKeySequence(QKeySequence("F9"))
        dlg.editors["pen"].clear()
        dlg.tool.setCurrentIndex(dlg.tool.findData("number"))
        dlg.start.setValue(7)
        dlg.opacity.setValue(77)
        self.assertTrue(dlg.apply_btn.isEnabled())
        dlg.apply_btn.click()
        restarted = MainWindow(self.base, self.logger)
        self.addCleanup(restarted.close)
        loaded = restarted.prefs
        self.assertEqual(loaded.keys["capture"], "F9")
        self.assertEqual(loaded.keys["arrow"], "Shift+G")
        self.assertEqual(loaded.keys["pen"], "")
        self.assertEqual(loaded.styles["rect"].width, 22)
        self.assertEqual((loaded.initial_tool, loaded.number_start, loaded.opacity), ("number", 7, 77))
        cancel = self.show(SettingsDialog(loaded, self.path, shortcuts=True))
        cancel.reset_page()
        self.assertEqual(cancel.draft().keys, DEFAULT_KEYS)
        cancel.reject()
        self.assertEqual(Preferences.load(self.path), loaded)
        reset = self.show(SettingsDialog(loaded, self.path, shortcuts=True))
        reset.reset_page()
        reset.accept()
        self.assertEqual(Preferences.load(self.path).keys, DEFAULT_KEYS)
        self.assertEqual(Preferences.load(self.path).number_start, 7)

    def test_settings_tabs_and_failure_do_not_replace_live_values(self):
        win = self.show(MainWindow(self.base, self.logger))
        seen = []

        def open_dialog(dialog):
            dialog.show()
            self.app.processEvents()
            seen.append(dialog.tabs.currentIndex())
            bar = dialog.tabs.tabBar()
            QTest.mouseClick(bar, LEFT, pos=bar.tabRect(1).center())
            seen.append(dialog.tabs.currentIndex())
            dialog.reject()
            return dialog.result()

        with patch.object(SettingsDialog, "exec", open_dialog):
            win.settings_btn.click()
        self.assertEqual(seen, [0, 1])
        dlg = SettingsDialog(win.prefs, self.base, win)
        dlg.opacity.setValue(80)
        dlg.accept()
        self.assertTrue(dlg.error.text())
        self.assertEqual(win.prefs.opacity, 96)

    def test_bad_settings_and_reserved_keys(self):
        self.path.write_text('{"keys":{"save":"Ctrl+Z"}}')
        win = MainWindow(self.base, self.logger)
        self.addCleanup(win.close)
        self.assertEqual(win.prefs.keys, DEFAULT_KEYS)
        self.assertIn("读取设置失败", win.log_view.toPlainText())
        for key in ("Esc", "Tab", "Ctrl+K, Ctrl+L", "invalid"):
            with self.assertRaises(ValueError):
                validate_keys({"line": key})
        self.assertEqual(validate_keys({"capture": "A"})["capture"], "A")

    def test_custom_capture_binding(self):
        prefs = Preferences()
        prefs.keys["capture"] = "F9"
        with patch.object(ControlWindow, "capture_and_annotate") as capture:
            panel = self.show(ControlWindow([TestItem(2, "支付", "成功")], None, None, None, self.logger, prefs=prefs))
            self.assertIn("F9", panel.capture_btn.text())
            QTest.keyClick(panel, Qt.Key.Key_F8)
            capture.assert_not_called()
            QTest.keyClick(panel, Qt.Key.Key_F9)
            capture.assert_called_once()

    def test_custom_shortcuts_and_inline_editing(self):
        prefs = Preferences()
        prefs.keys.update(arrow="G", save="F6", line="")
        editor = self.show(AnnotatorWindow(self.image, prefs=prefs))
        c = editor.canvas
        QTest.keyClick(c, Qt.Key.Key_A)
        QTest.keyClick(c, Qt.Key.Key_L)
        self.assertEqual(c.tool, "rect")
        QTest.keyClick(c, Qt.Key.Key_G)
        self.assertEqual(c.tool, "arrow")
        QTest.keyClick(c, Qt.Key.Key_T)
        QTest.mouseClick(c, LEFT, pos=QPoint(30, 30))
        QTest.keyClicks(c.input, "agtn")
        QTest.keyClick(c.input, Qt.Key.Key_Return)
        self.assertEqual(c.annotations[0].text, "agtn")
        QTest.keyClick(c, Qt.Key.Key_V)
        QTest.mouseDClick(c, LEFT, pos=QPoint(36, 36))
        self.assertTrue(c.input.isVisible())
        c.input.setText("已收藏")
        QTest.keyClick(c.input, Qt.Key.Key_Return)
        self.assertEqual(c.annotations[0].text, "已收藏")
        QTest.keyClick(c, Qt.Key.Key_F6)
        self.assertEqual(editor.result_path, self.image)

    def test_move_resize_style_delete_and_history(self):
        c = self.canvas
        self.drag("rect", (40, 40), (100, 100))
        self.drag("select", (70, 70), (90, 80))
        self.assertEqual(c.annotations[0].bounds().topLeft(), QPoint(60, 50))
        self.drag("select", (120, 110), (160, 120))
        self.assertEqual(c.annotations[0].bounds().bottomRight(), QPoint(160, 120))
        c.change_style(color="#00ff00", width=7, fill=True)
        self.assertEqual(c.output_image().pixelColor(70, 70), QColor("#00ff00"))
        c.delete_selected()
        self.assertFalse(c.annotations)
        c.undo()
        c.undo()
        self.assertFalse(c.annotations[0].style.fill)
        c.redo()
        self.assertTrue(c.annotations[0].style.fill)
        self.drag("ellipse", (120, 70), (210, 115))
        self.assertFalse(c.can_redo)

    def test_counter_and_crop_history(self):
        c = self.canvas
        c.set_tool("number")
        c.change_number(4)
        for x in (50, 150):
            QTest.mouseClick(c, LEFT, pos=QPoint(x, 80))
        self.assertEqual([a.text for a in c.annotations], ["4", "5"])
        c.undo()
        self.assertEqual(c.next_number, 5)
        c.redo()
        self.drag("crop", (15, 15), (260, 170))
        self.drag("crop", (260, 170), (280, 200))
        self.drag("crop", (90, 50), (100, 60))
        self.assertEqual(c.crop_rect, QRect(QPoint(25, 25), QPoint(290, 210)))
        c.set_tool("arrow")
        c.undo()
        self.assertEqual(c.output_image().size(), QSize(266, 186))
        c.undo()
        c.undo()
        self.assertIsNone(c.crop_rect)

    def test_line_snap_crop_and_freehand_crossing(self):
        c = self.canvas
        self.drag("line", (10, 60), (350, 70), Qt.KeyboardModifier.ShiftModifier)
        self.assertEqual(c.annotations[0].points[-1].y(), 60)
        self.drag("pen", (10, 90), (350, 90))
        self.drag("crop", (150, 30), (249, 129))
        output = c.output_image()
        self.assertEqual(output.size(), QSize(100, 100))
        for y in (30, 60):
            self.assertEqual(output.pixelColor(50, y), QColor("#ef4444"))

    def test_redaction_lens_and_preview(self):
        item = TestItem(2, "目的地收藏", "添加收藏", "1", "点击收藏", "已收藏")
        editor = self.show(AnnotatorWindow(self.image, item=item))
        self.canvas = c = editor.canvas
        self.drag("loupe", (40, 40), (160, 160))
        self.drag("redact", (90, 90), (110, 110))
        c.change_style(color="#000000")
        self.assertEqual(c.output_image().pixelColor(115, 100), QColor("black"))
        self.drag("crop", (30, 30), (240, 230))
        before = self.image.read_bytes()
        labels = []

        def inspect(dialog):
            labels.extend(label.text() for label in dialog.findChildren(QLabel))
            return QDialog.DialogCode.Rejected

        with patch.object(QDialog, "exec", inspect):
            editor.preview()
        self.assertIn("预期结果：已收藏", labels)
        self.assertEqual(self.image.read_bytes(), before)
        self.assertIsNone(editor.result_path)
        editor._save()
        result = QImage(str(self.image))
        self.assertEqual(result.pixelColor(70, 70), QColor("black"))
        self.assertEqual(result.size(), QSize(211, 201))

    def test_extra_tools_render_and_pick(self):
        c = self.canvas
        c.image.setPixelColor(55, 55, QColor("#0099ff"))
        c.set_tool("picker")
        QTest.mouseClick(c, LEFT, pos=QPoint(55, 55))
        self.assertEqual(c.style.color, "#0099ff")
        for name in ("blur", "pixelate", "spotlight", "highlighter", "stamp", "arrow"):
            self.drag(name, (25, 25), (135, 150))
            self.assertNotEqual(c.output_image().convertToFormat(c.image.format()), c.image)
            c.undo()
        self.assertEqual(c.output_image().pixelColor(55, 55), QColor("#0099ff"))

    def test_mapping_samples_follow_selected_column(self):
        columns = (ColumnInfo(1, "用例名称", ("订单",)), ColumnInfo(2, "不使用旧名称", ("登录",)))
        preview = ExcelPreview(Path("demo.xlsx"), "Sheet1", 1, columns, {"测试名称": "用例名称"}, {})
        dlg = self.show(ExcelMappingDialog(preview))
        self.assertEqual(dlg.samples["测试名称"].text(), "订单")
        dlg.combos["测试名称"].setCurrentIndex(2)
        self.assertEqual(dlg.mapping()["测试名称"], "不使用旧名称")
        self.assertEqual(dlg.samples["测试名称"].text(), "登录")
        dlg.combos["测试名称"].setCurrentIndex(0)
        with patch("qt_app.ui.excel_mapping_dialog.QMessageBox.warning") as warning:
            dlg.accept()
            warning.assert_called_once()

    def test_annotate_to_word_and_excel_then_reload_style(self):
        book = Workbook()
        book.active.append(["测试名称", "验证点", "测试结果"])
        book.active.append(["登录", "成功", None])
        path = self.base / "data.xlsx"
        book.save(path)
        book.close()
        win = self.show(MainWindow(self.base, self.logger))
        with patch("qt_app.ui.main_window.QFileDialog.getOpenFileName", return_value=(str(path), "")), \
             patch.object(ExcelMappingDialog, "exec", return_value=QDialog.DialogCode.Accepted):
            win.select_and_run()
        panel = win.control_panel
        captured = panel.screenshot_service.temp_dir / "test.png"
        captured.write_bytes(self.image.read_bytes())

        def annotate(editor):
            self.canvas = editor.canvas
            self.drag("redact", (50, 60), (145, 95))
            editor.canvas.change_style(color="#121212")
            editor._save()
            return editor.result()

        with patch.object(panel.screenshot_service, "capture_fullscreen", return_value=captured), \
             patch.object(AnnotatorWindow, "exec", annotate), \
             patch("qt_app.ui.control_window.QMessageBox.critical", side_effect=AssertionError):
            panel._do_capture(panel._current())
        self.app.processEvents()
        self.assertTrue(panel.current_saved)
        self.assertEqual(Preferences.load(self.path).styles["redact"].color, "#121212")
        docx = self.base / "word_output/登录.docx"
        self.assertEqual(len(Document(docx).inline_shapes), 1)
        with ZipFile(docx) as archive:
            images = [p for p in archive.namelist() if p.startswith("word/media/")]
            self.assertEqual(len(images), 1)
            output = QImage.fromData(archive.read(images[0]))
            self.assertEqual(output.pixelColor(80, 80), QColor("#121212"))
        data = load_workbook(path)
        self.assertEqual(data.active["C2"].value, "已执行")
        data.close()
        panel.reject()
        self.assertFalse(captured.exists())
        win.excel_service.close()
        self.logger.set_sink(None)

    def test_cancel_capture_discards_raw_png_without_writing_results(self):
        screenshot = Mock(temp_dir=self.base)
        screenshot.capture_fullscreen.return_value = self.image
        word, excel = Mock(), Mock()
        panel = self.show(ControlWindow([TestItem(2, "登录", "成功")], excel, screenshot, word, self.logger))
        with patch.object(AnnotatorWindow, "exec", return_value=QDialog.DialogCode.Rejected):
            panel._do_capture(panel._current())
        self.app.processEvents()
        self.assertFalse(self.image.exists())
        self.assertFalse(panel.finish_btn.isEnabled())
        word.add_image.assert_not_called()
        excel.mark_executed.assert_not_called()

    def test_save_failure_does_not_overwrite_image(self):
        before = self.image.read_bytes()
        self.drag("ellipse", (80, 80), (140, 140))
        with self.assertRaises(OSError):
            self.canvas.save_to(self.base / "missing" / "shot.png")
        self.assertEqual(self.image.read_bytes(), before)
        self.assertTrue(self.canvas.can_undo)
        self.canvas.save_to()
        self.assertNotEqual(self.image.read_bytes(), before)

    def test_shape_menu_and_bubble_text(self):
        editor = self.show(AnnotatorWindow(self.image))
        editor.buttons["rect"].menu().actions()[1].trigger()
        self.assertEqual(editor.canvas.tool, "ellipse")
        editor.buttons["more"].menu().actions()[2].trigger()
        c = editor.canvas
        self.assertEqual(c.tool, "bubble")
        QTest.mouseClick(c, LEFT, pos=QPoint(28, 40))
        c.input.setText("检查点")
        QTest.keyClick(c.input, Qt.Key.Key_Return)
        self.assertEqual(c.annotations[0].text, "检查点")
        self.assertNotEqual(c.output_image().pixelColor(35, 53), QColor("white"))
