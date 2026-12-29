from __future__ import annotations

from dataclasses import replace
from math import atan2, cos, hypot, pi, sin
from pathlib import Path

from PySide6.QtCore import QEvent, QIODevice, QPoint, QRect, QSaveFile, QSize, Qt, Signal
from PySide6.QtGui import QColor, QImage, QPainter, QPen, QRegion
from PySide6.QtWidgets import QLineEdit, QWidget

from qt_app.ui.annotation_render import (
    BADGES, LINES, MASKS, STROKES, TEXT, Annotation, corners, masked_image, paint_scene, pixel_rect,
)
from qt_app.ui.preferences import Preferences, Style


class AnnotationCanvas(QWidget):
    DRAG_THRESHOLD = 4  # Widget pixels, independent of image zoom.
    changed = Signal()
    zoom_changed = Signal(float)
    selection_changed = Signal()
    editing = Signal(bool)

    def __init__(self, image_path: Path, parent=None, prefs=None):
        super().__init__(parent)
        self.image_path = Path(image_path)
        self.image = QImage(str(image_path))
        if self.image.isNull():
            raise ValueError(f"无法打开图片：{image_path}")
        self.image.setDevicePixelRatio(1)
        self.scale_factor = 1.0
        self.setFixedSize(self.image.size())
        self.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        prefs = prefs or Preferences()
        self.styles = prefs.styles.copy()
        self.tool = prefs.initial_tool
        self.previous_tool = "rect"
        self.annotations: tuple[Annotation, ...] = ()
        self.crop_rect: QRect | None = None
        self.next_number = prefs.number_start
        self.selected = None
        self._past, self._future = [], []
        self._masks = ()
        self._source = self.image
        self._start = self._before = self._handle = None
        self._path = []
        self._writing = False
        self.input = QLineEdit(self)
        self.input.setObjectName("InlineText")
        self.input.setPlaceholderText("输入文字，回车确认")
        self.input.hide()
        self.input.editingFinished.connect(self.commit_text)
        self.input.installEventFilter(self)
        self.set_tool(self.tool)

    def set_scale(self, scale):
        self.commit_text()
        self.scale_factor = max(0.12, min(scale, 3.0))
        self.setFixedSize(self.image.size() * self.scale_factor)
        self.zoom_changed.emit(self.scale_factor)
        self.update()

    def fit_to(self, size: QSize):
        self.set_scale(min((size.width() - 24) / self.image.width(),
                           (size.height() - 24) / self.image.height(), 1.0))

    def snapshot(self):
        # Entries are immutable, so history shares stroke data and never copies the bitmap.
        return self.annotations, self.crop_rect, self.next_number

    def record(self, before):
        if before != self.snapshot():
            self._past.append(before)
            self._future.clear()
            self.changed.emit()
        self.selection_changed.emit()
        self.update()

    def _restore(self, source, target):
        self.cancel_drag()
        if source:
            target.append(self.snapshot())
            self.annotations, self.crop_rect, self.next_number = source.pop()
            self.selected = None
            self.changed.emit()
            self.selection_changed.emit()
            self.update()

    @property
    def can_undo(self):
        return bool(self._past)

    @property
    def can_redo(self):
        return bool(self._future)

    def undo(self):
        self._restore(self._past, self._future)

    def redo(self):
        self._restore(self._future, self._past)

    def cancel_drag(self):
        if self._before is not None:
            self.annotations, self.crop_rect, self.next_number = self._before
            self._before = self._start = self._handle = None
            self._path = []
            self.selected = None
            self.selection_changed.emit()
            self.update()

    def set_tool(self, tool):
        self.commit_text()
        self.cancel_drag()
        if tool == "picker" and self.tool != tool:
            self.previous_tool = self.current_kind
        self.tool = tool
        self.selected = None
        self.setCursor(Qt.CursorShape.ArrowCursor if tool == "select" else Qt.CursorShape.CrossCursor)
        self.selection_changed.emit()
        self.update()

    @property
    def current_kind(self):
        return self.annotations[self.selected].kind if self.selected is not None else self.tool

    @property
    def style(self):
        if self.selected is not None:
            return self.annotations[self.selected].style
        return self.styles.get(self.tool, Style())

    def _replace_selected(self, item):
        i = self.selected
        self.annotations = self.annotations[:i] + (item,) + self.annotations[i + 1:]

    def change_style(self, **changes):
        style = replace(self.style, **changes)
        style.validate()
        self.styles[self.current_kind] = style
        before = self.snapshot()
        if self.selected is not None:
            item = self.annotations[self.selected]
            self._replace_selected(replace(item, style=style, text=style.stamp if item.kind == "stamp" else item.text))
        self.record(before)

    def change_number(self, value):
        before = self.snapshot()
        if self.selected is not None and self.current_kind == "number":
            self._replace_selected(replace(self.annotations[self.selected], text=str(value)))
        self.next_number = value + int(self.selected is not None)
        self.record(before)

    def delete_selected(self):
        self.cancel_drag()
        before = self.snapshot()
        if self.selected is not None:
            i = self.selected
            self.annotations = self.annotations[:i] + self.annotations[i + 1:]
            self.selected = None
        elif self.tool == "crop":
            self.crop_rect = None
        self.record(before)

    def _masked(self):
        masks = tuple(item for item in self.annotations if item.kind in MASKS)
        if masks != self._masks:
            self._source = masked_image(self.image, masks)
            self._masks = masks
        return self._source

    def output_image(self):
        self.commit_text()
        crop = self.crop_rect or self.image.rect()
        result = QImage(crop.size(), QImage.Format.Format_ARGB32_Premultiplied)
        if result.isNull():
            raise MemoryError("无法分配截图缓冲区")
        result.fill(Qt.GlobalColor.transparent)
        painter = QPainter(result)
        try:
            painter.translate(-crop.topLeft())
            paint_scene(painter, self._masked(), self.annotations, crop)
        finally:
            painter.end()
        return result

    def save_to(self, output_path=None):
        target = Path(output_path or self.image_path)
        result = self.output_image()
        out = QSaveFile(str(target))
        if not out.open(QIODevice.OpenModeFlag.WriteOnly) or not result.save(out, "PNG") or not out.commit():
            raise OSError(f"保存图片失败：{target} {out.errorString()}")
        return target

    def paintEvent(self, event):
        painter = QPainter(self)
        try:
            painter.scale(self.scale_factor, self.scale_factor)
            crop = self.crop_rect or self.image.rect()
            paint_scene(painter, self._masked(), self.annotations, crop)
            if self.crop_rect is not None:
                painter.save()
                painter.setClipRegion(QRegion(self.image.rect()).subtracted(QRegion(crop)))
                painter.fillRect(self.image.rect(), QColor(0, 0, 0, 125))
                painter.restore()
                self._outline(painter, crop, corners(crop) if self.tool == "crop" else ())
            if self.selected is not None:
                item = self.annotations[self.selected]
                self._outline(painter, None if item.kind in LINES else item.bounds(), item.handles())
        finally:
            painter.end()

    def _outline(self, painter, rect, handles):
        painter.setPen(QPen(QColor("#007aff"), 1.5 / self.scale_factor, Qt.PenStyle.DashLine))
        painter.setBrush(Qt.BrushStyle.NoBrush)
        if rect is not None:
            painter.drawRect(rect)
        painter.setPen(QPen(QColor("#007aff"), 2 / self.scale_factor))
        painter.setBrush(Qt.GlobalColor.white)
        r = max(2, round(5 / self.scale_factor))
        for pt in handles:
            painter.drawEllipse(pt, r, r)

    def _clamp(self, p):
        return QPoint(max(0, min(self.image.width() - 1, p.x())), max(0, min(self.image.height() - 1, p.y())))

    def _point(self, event):
        return self._clamp((event.position() / self.scale_factor).toPoint())

    def _hit(self, point):
        margin = max(2, round(6 / self.scale_factor))
        return next((i for i in reversed(range(len(self.annotations)))
                     if self.annotations[i].hit(point, margin)), None)

    def _near(self, point, handles):
        if not handles:
            return None
        distances = [(p - point).manhattanLength() for p in handles]
        nearest = min(distances)
        return distances.index(nearest) if nearest <= 12 / self.scale_factor else None

    def mousePressEvent(self, event):
        if event.button() != Qt.MouseButton.LeftButton:
            return
        self.commit_text()
        point = self._point(event)
        if self.tool == "picker":
            color = self._masked().pixelColor(point).name()
            self.set_tool(self.previous_tool if self.previous_tool not in {"select", "crop"} else "rect")
            self.change_style(color=color)
            return
        if self.tool in TEXT:
            self._begin_text(point)
            return
        self._before = self.snapshot()
        self._start = point
        self._press_position = event.position()
        self._path = [point]
        self._handle = None
        if self.tool == "select":
            if self.selected is not None:
                self._handle = self._near(point, self.annotations[self.selected].handles())
            if self._handle is None:
                self.selected = self._hit(point)
                if self.selected is not None:
                    self._handle = self._near(point, self.annotations[self.selected].handles())
        elif self.tool == "crop" and self.crop_rect is not None:
            self._handle = self._near(point, corners(self.crop_rect))
            if self._handle is None and self.crop_rect.contains(point):
                self._handle = "move"
        else:
            self.selected = None
        self._waiting_for_drag = self.tool == "select" or (self.tool == "crop" and self._handle is not None)
        self.selection_changed.emit()
        self.update()

    def mouseDoubleClickEvent(self, event):
        if self.tool == "select":
            self.cancel_drag()
            i = self._hit(self._point(event))
            if i is not None and self.annotations[i].kind in TEXT:
                self._begin_text(self.annotations[i].points[0], i)
                return
        super().mouseDoubleClickEvent(event)

    def _begin_text(self, point, index=None):
        self._text_point, self._text_index = point, index
        self._writing = True
        width = min(360, self.width())
        self.input.setGeometry(min(round(point.x() * self.scale_factor), self.width() - width),
                               min(round(point.y() * self.scale_factor), max(0, self.height() - 40)), width, 40)
        self.input.setText(self.annotations[index].text if index is not None else "")
        self.editing.emit(True)
        self.input.show()
        self.input.setFocus()
        self.input.selectAll()

    def eventFilter(self, obj, event):
        if obj is self.input and event.type() == QEvent.Type.KeyPress and event.key() == Qt.Key.Key_Escape:
            self.input.clear()
            self.commit_text()
            return True
        return super().eventFilter(obj, event)

    def focusOutEvent(self, event):
        if self._start is not None:
            self.cancel_drag()
        super().focusOutEvent(event)

    def commit_text(self):
        if not self._writing:
            return
        self._writing = False
        text = self.input.text().strip()
        restore_focus = self.input.hasFocus()
        self.input.hide()
        if restore_focus:
            self.setFocus()
        self.editing.emit(False)
        if text:
            before = self.snapshot()
            if self._text_index is None:
                item = Annotation(self.tool, (self._text_point,), self.style, text)
                self.annotations += (item.moved(QPoint(), self.image.rect()),)
                self.selected = len(self.annotations) - 1
            else:
                self.selected = self._text_index
                self._replace_selected(replace(self.annotations[self.selected], text=text).moved(QPoint(), self.image.rect()))
            self.record(before)

    def mouseMoveEvent(self, event):
        if self._start is not None:
            self._drag(event)

    def _drag(self, event):
        start, kind = self._start, self.tool
        items, crop, _ = self._before
        movement = event.position() - self._press_position
        if self._waiting_for_drag:
            if movement.manhattanLength() < self.DRAG_THRESHOLD:
                return
            self._waiting_for_drag = False
        # Apply displacement to the original handle, preserving the grab offset.
        delta = (movement / self.scale_factor).toPoint()
        if kind == "select":
            if self.selected is not None:
                original = items[self.selected]
                if delta.isNull():
                    updated = original
                elif self._handle is None:
                    updated = original.moved(delta, self.image.rect())
                else:
                    target = self._clamp(original.handles()[self._handle] + delta)
                    updated = original.resized(self._handle, target)
                self._replace_selected(updated)
        elif kind == "crop":
            if self._handle == "move":
                pos = crop.topLeft() + delta
                self.crop_rect = QRect(QPoint(max(0, min(self.image.width() - crop.width(), pos.x())),
                                              max(0, min(self.image.height() - crop.height(), pos.y()))), crop.size())
            else:
                if self._handle is None:
                    end = self._point(event)
                else:
                    handles = corners(crop)
                    start = handles[(self._handle + 2) % 4]
                    end = self._clamp(handles[self._handle] + delta)
                rect = pixel_rect(start, end)
                self.crop_rect = rect if min(rect.width(), rect.height()) >= 20 else crop
        else:
            end = self._point(event)
            modifiers = event.modifiers()
            delta = end - start
            if modifiers & Qt.KeyboardModifier.ShiftModifier:
                if kind in LINES:
                    angle = round(atan2(delta.y(), delta.x()) / (pi / 4)) * pi / 4
                    length = hypot(delta.x(), delta.y())
                    for origin, limit, unit in ((start.x(), self.image.width(), cos(angle)),
                                                (start.y(), self.image.height(), sin(angle))):
                        if abs(unit) > 1e-8:
                            length = min(length, ((limit - 1 - origin) if unit > 0 else -origin) / unit)
                    end = start + QPoint(round(length * cos(angle)), round(length * sin(angle)))
                elif kind in ("rect", "ellipse"):
                    d = min(abs(delta.x()), abs(delta.y()))
                    end = start + QPoint(d if delta.x() >= 0 else -d, d if delta.y() >= 0 else -d)
            points, text = (start, end), ""
            if kind in STROKES:
                if end != self._path[-1]:
                    self._path.append(end)
                points = tuple(self._path)
                if kind == "highlighter" and modifiers & Qt.KeyboardModifier.ShiftModifier:
                    points = (start, QPoint(end.x(), start.y()))
            if kind in BADGES:
                points = (end,)
                text = str(self.next_number) if kind == "number" else self.style.stamp
            if kind in STROKES:
                valid = len(points) > 1
            elif kind in LINES:
                valid = (start - end).manhattanLength() >= 4
            else:
                rect = pixel_rect(start, end)
                valid = kind in BADGES or min(rect.width(), rect.height()) >= 4
            self.annotations = items + ((Annotation(kind, points, self.style, text),) if valid else ())
        self.update()

    def mouseReleaseEvent(self, event):
        if event.button() != Qt.MouseButton.LeftButton or self._start is None:
            return
        self._drag(event)
        before = self._before
        if len(self.annotations) > len(before[0]):
            self.selected = len(self.annotations) - 1
            if self.tool == "number":
                self.next_number += 1
        self._before = self._start = self._handle = None
        self._path = []
        self.record(before)
