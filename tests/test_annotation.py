"""Exercise the Qt image plugins and drawing pipeline without screen capture."""
from __future__ import annotations

import os
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import QPoint, QSize, Qt
from PySide6.QtGui import QColor, QImage
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication

from qt_app.services.paths import get_resource_path
from qt_app.ui.annotator_window import AnnotationCanvas
from qt_app.ui.icons import app_icon


class AnnotationTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])

    def test_icon_and_svg_decode(self):
        self.assertFalse(app_icon().pixmap(32, 32).isNull())
        self.assertFalse(QImage(str(get_resource_path("assets/chevron-down.svg"))).isNull())

    def test_zoomed_annotation_is_translated_into_cropped_png(self):
        with TemporaryDirectory() as directory:
            source = Path(directory) / "shot.png"
            image = QImage(120, 100, QImage.Format.Format_ARGB32)
            image.fill(QColor("white"))
            self.assertTrue(image.save(str(source)))
            canvas = AnnotationCanvas(source)
            self.addCleanup(canvas.close)
            canvas.set_scale(2.0)
            for tool, start, end in (
                ("rect", QPoint(40, 40), QPoint(80, 80)),
                ("crop", QPoint(20, 20), QPoint(138, 118)),
            ):
                canvas.set_tool(tool)
                QTest.mousePress(canvas, Qt.MouseButton.LeftButton, pos=start)
                QTest.mouseRelease(canvas, Qt.MouseButton.LeftButton, pos=end)

            result = QImage(str(canvas.save_to()))
            self.assertEqual(result.size(), QSize(60, 50))
            self.assertEqual(result.pixelColor(10, 15), QColor("#ef4444"))
            self.assertEqual(result.pixelColor(20, 20), QColor("white"))
