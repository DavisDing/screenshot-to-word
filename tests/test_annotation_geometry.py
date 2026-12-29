"""Image-space geometry and exported pixels after canvas interactions."""
from __future__ import annotations

import os
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import QPoint, QRect, Qt
from PySide6.QtGui import QColor, QImage
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication

from qt_app.ui.annotation_canvas import AnnotationCanvas


LEFT = Qt.MouseButton.LeftButton


class AnnotationGeometryTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])

    def setUp(self):
        directory = TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.source = Path(directory.name) / "image.png"
        image = QImage(400, 300, QImage.Format.Format_RGB32)
        image.fill(QColor("white"))
        self.assertTrue(image.save(str(self.source)))
        self.canvas = AnnotationCanvas(self.source)
        self.addCleanup(self.canvas.close)

    def drag(self, tool, start, end):
        c = self.canvas
        if c.tool != tool:
            c.set_tool(tool)
        QTest.mousePress(c, LEFT, pos=QPoint(*start))
        QTest.mouseMove(c, QPoint(*end))
        QTest.mouseRelease(c, LEFT, pos=QPoint(*end))

    def test_all_directions_include_both_endpoints(self):
        c = self.canvas
        rect = QRect(40, 50, 121, 81)
        for tool in ("rect", "ellipse", "redact", "pixelate", "blur", "spotlight", "loupe", "crop"):
            for x in (40, 160):
                for y in (50, 130):
                    with self.subTest(tool=tool, x=x, y=y):
                        self.drag(tool, (x, y), (200 - x, 180 - y))
                        if tool == "crop":
                            self.assertEqual(c.crop_rect, rect)
                            self.assertEqual(c.output_image().size(), rect.size())
                        else:
                            self.assertEqual(c.annotations[0].bounds(), rect)
                        if tool == "redact":
                            output = QImage(str(c.save_to(self.source.with_name("export.png"))))
                            for corner in (rect.topLeft(), rect.topRight(), rect.bottomLeft(), rect.bottomRight()):
                                self.assertEqual(output.pixelColor(corner), QColor(c.style.color))
                            self.assertEqual(output.pixelColor(39, 50), QColor("white"))
                        c.undo()

    def test_select_click_and_small_movements_keep_redaction_and_history(self):
        c = self.canvas
        c.set_scale(0.5)
        self.drag("redact", (50, 50), (140, 80))
        original = c.output_image()
        c.set_tool("select")
        for pos in ((55, 55), (50, 50), (140, 50), (140, 80), (50, 80)):
            QTest.mouseClick(c, LEFT, pos=QPoint(*pos))
        self.assertEqual(c.selected, 0)
        self.drag("select", (55, 55), (56, 55))
        self.drag("select", (90, 65), (90, 66))
        self.assertEqual(c.output_image(), original)
        self.assertEqual(c.output_image().pixelColor(105, 105), QColor(c.style.color))
        c.undo()
        self.assertFalse(c.annotations)

    def test_crop_click_and_small_movements_keep_bounds_and_history(self):
        c = self.canvas
        c.set_scale(0.5)
        self.drag("crop", (50, 50), (140, 120))
        QTest.mouseClick(c, LEFT, pos=QPoint(55, 55))
        self.drag("crop", (135, 115), (135, 116))
        self.drag("crop", (90, 80), (91, 80))
        self.assertEqual(c.crop_rect, QRect(100, 100, 181, 141))
        c.undo()
        self.assertIsNone(c.crop_rect)

    def test_resize_keeps_handle_offset_and_clamps_at_edges(self):
        c = self.canvas
        c.set_scale(0.5)
        for tool in ("redact", "crop"):
            with self.subTest(tool=tool):
                self.drag(tool, (50, 50), (140, 120))
                edit = "crop" if tool == "crop" else "select"
                self.drag(edit, (55, 55), (35, 45))
                self.assertEqual(c.crop_rect or c.annotations[0].bounds(), QRect(60, 80, 221, 161))
                self.drag(edit, (35, 45), (1, 1))
                self.assertEqual(c.crop_rect or c.annotations[0].bounds(), QRect(0, 0, 281, 241))
                c.undo()
                c.undo()
                c.undo()

    def test_dragging_over_opposite_corner_and_returning_to_start(self):
        c = self.canvas
        self.drag("redact", (60, 60), (120, 120))
        c.set_tool("select")
        QTest.mousePress(c, LEFT, pos=QPoint(60, 60))
        QTest.mouseMove(c, QPoint(160, 150))
        self.assertEqual(c.annotations[0].bounds(), QRect(120, 120, 41, 31))
        QTest.mouseRelease(c, LEFT, pos=QPoint(60, 60))
        self.assertEqual(c.annotations[0].bounds(), QRect(60, 60, 61, 61))
        c.undo()
        self.assertFalse(c.annotations)

    def test_compact_mask_uses_nearest_handle_when_hit_areas_overlap(self):
        c = self.canvas
        c.set_scale(0.5)
        self.drag("redact", (50, 50), (54, 54))
        self.drag("select", (54, 54), (70, 70))
        self.assertEqual(c.annotations[0].bounds(), QRect(100, 100, 41, 41))
        self.assertEqual(c.output_image().pixelColor(100, 100), QColor(c.style.color))
