"""Immutable image-space annotations. No editor handles are drawn into exports."""
from __future__ import annotations

from dataclasses import dataclass, replace
from math import atan2, cos, hypot, sin

from PySide6.QtCore import QPoint, QPointF, QRect, QRectF, QSize, Qt
from PySide6.QtGui import QColor, QFont, QFontMetrics, QImage, QPainter, QPainterPath, QPen, QPolygonF

from qt_app.ui.preferences import Style

MASKS = {"redact", "pixelate", "blur"}
LINES = {"line", "arrow"}
STROKES = {"pen", "highlighter"}
TEXT = {"text", "bubble"}
BADGES = {"number", "stamp"}


def pixel_rect(a: QPoint, b: QPoint) -> QRect:
    """Include both endpoint pixels even when dragging left or up."""
    return QRect(QPoint(min(a.x(), b.x()), min(a.y(), b.y())),
                 QPoint(max(a.x(), b.x()), max(a.y(), b.y())))


def corners(rect: QRect):
    return rect.topLeft(), rect.topRight(), rect.bottomRight(), rect.bottomLeft()


@dataclass(frozen=True)
class Annotation:
    kind: str
    points: tuple[QPoint, ...]
    style: Style
    text: str = ""

    def font(self):
        font = QFont()
        font.setPixelSize(self.style.size)
        font.setBold(True)
        return font

    def bounds(self):
        start, end = self.points[0], self.points[-1]
        if self.kind in TEXT:
            metrics = QFontMetrics(self.font())
            return QRect(start, QSize(metrics.horizontalAdvance(self.text) + 20, metrics.height() + 12))
        if self.kind in BADGES:
            d = max(round(self.style.size * 1.7), QFontMetrics(self.font()).horizontalAdvance(self.text) + 16)
            rect = QRect(0, 0, d, d)
            rect.moveCenter(start)
            return rect
        if self.kind in STROKES:
            return QPolygonF([QPointF(p) for p in self.points]).boundingRect().toAlignedRect()
        return pixel_rect(start, end)

    def handles(self):
        if self.kind in LINES:
            return self.points
        if self.kind in TEXT | BADGES:
            return ()
        return corners(self.bounds())

    def moved(self, delta, area):
        r = self.bounds()
        dx = max(-r.left(), min(delta.x(), area.right() - r.right()))
        dy = max(-r.top(), min(delta.y(), area.bottom() - r.bottom()))
        return replace(self, points=tuple(p + QPoint(dx, dy) for p in self.points))

    def resized(self, handle, point):
        if self.kind in LINES:
            points = list(self.points)
            points[handle] = point
            return replace(self, points=tuple(points))
        anchor = self.handles()[(handle + 2) % 4]
        if min(abs(anchor.x() - point.x()), abs(anchor.y() - point.y())) < 4:
            return self
        if self.kind in STROKES:
            old = self.handles()[handle] - anchor
            new = point - anchor
            sx, sy = new.x() / (old.x() or 1), new.y() / (old.y() or 1)
            return replace(self, points=tuple(anchor + QPoint(round((p.x() - anchor.x()) * sx),
                                                           round((p.y() - anchor.y()) * sy)) for p in self.points))
        return replace(self, points=(anchor, point))

    def hit(self, point, tolerance):
        if self.kind in LINES | STROKES:
            for a, b in zip(self.points, self.points[1:]):
                vx, vy = b.x() - a.x(), b.y() - a.y()
                dx, dy = point.x() - a.x(), point.y() - a.y()
                t = max(0, min(1, (vx * dx + vy * dy) / (vx * vx + vy * vy or 1)))
                if hypot(dx - t * vx, dy - t * vy) <= tolerance + self.style.width / 2:
                    return True
            return False
        return self.bounds().adjusted(-tolerance, -tolerance, tolerance, tolerance).contains(point)


def _arrowhead(painter, origin, tip, width, color):
    angle = atan2(origin.y() - tip.y(), origin.x() - tip.x())
    length = min(max(12, width * 4), (tip - origin).manhattanLength() * 0.6)
    corners = [QPointF(tip) + QPointF(cos(angle + a), sin(angle + a)) * length for a in (-0.46, 0.46)]
    painter.setPen(Qt.PenStyle.NoPen)
    painter.setBrush(color)
    painter.drawPolygon(QPolygonF([QPointF(tip), *corners]))


def draw_item(painter: QPainter, item: Annotation, source: QImage, crop: QRect):
    kind, points, style = item.kind, item.points, item.style
    color = QColor(style.color)
    color.setAlpha(255)
    rect = item.bounds()
    painter.save()
    pen = QPen(color, style.width, Qt.PenStyle.DashLine if style.dashed else Qt.PenStyle.SolidLine,
               Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin)
    painter.setPen(pen)
    painter.setBrush(color if style.fill else Qt.BrushStyle.NoBrush)
    if kind == "rect":
        radius = 12 if style.rounded else 0
        painter.drawRoundedRect(rect, radius, radius)
    elif kind == "ellipse":
        painter.drawEllipse(rect)
    elif kind in LINES:
        painter.drawLine(*points)
        if kind == "arrow":
            _arrowhead(painter, *points, style.width, color)
            if style.double:
                _arrowhead(painter, *reversed(points), style.width, color)
    elif kind in STROKES:
        if kind == "highlighter":
            painter.setOpacity(style.opacity / 100)
        path = QPainterPath(QPointF(points[0]))
        for a, b in zip(points[1:-1], points[2:]):
            path.quadTo(QPointF(a), (QPointF(a) + QPointF(b)) / 2)
        path.lineTo(QPointF(points[-1]))
        painter.strokePath(path, pen)
    elif kind in TEXT | BADGES:
        painter.setFont(item.font())
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(color)
        if kind in BADGES:
            painter.setPen(QPen(Qt.GlobalColor.white, 2))
            painter.drawEllipse(rect)
        elif style.fill or kind == "bubble":
            painter.drawRoundedRect(rect, 8, 8)
            if kind == "bubble":
                corner = rect.bottomLeft()
                painter.drawPolygon([corner + QPoint(12, -2), corner + QPoint(12, 14), corner + QPoint(30, -2)])
        if kind == "text" and not style.fill:
            painter.setPen(color)
        else:
            painter.setPen(QColor("#131313" if color.lightness() > 160 else "#ffffff"))
        painter.drawText(rect, Qt.AlignmentFlag.AlignCenter, item.text)
    elif kind == "loupe":
        path = QPainterPath()
        path.addEllipse(QRectF(rect))
        painter.setClipPath(path)
        sample = QRect(rect.center(), rect.size() / 2)
        sample.moveCenter(rect.center())
        # A lens near a crop edge may only sample retained pixels.
        sample = sample.intersected(crop)
        if sample.isValid():
            painter.drawImage(rect, source, sample)
        painter.setClipping(False)
        painter.setBrush(Qt.BrushStyle.NoBrush)
        painter.drawEllipse(rect)
    painter.restore()


def masked_image(image: QImage, masks: tuple[Annotation, ...]) -> QImage:
    if not masks:
        return image
    result = image.copy()
    if result.isNull():
        raise MemoryError("无法分配遮挡图像缓冲区")
    # Flatten solid masks before sampling any region (including overlapping effects).
    for item in sorted(masks, key=lambda m: m.kind != "redact"):
        rect = item.bounds().intersected(image.rect())
        if not rect.isValid():
            continue
        if item.kind == "redact":
            patch = QColor(item.style.color)
            patch.setAlpha(255)
        else:
            patch = result.copy(rect)
            if item.kind == "pixelate":
                patch = patch.scaled(max(1, rect.width() // 14), max(1, rect.height() // 14)).scaled(rect.size())
            else:
                from PIL import Image, ImageFilter
                patch = patch.convertToFormat(QImage.Format.Format_RGBA8888)
                tile = Image.frombytes("RGBA", (rect.width(), rect.height()), bytes(patch.constBits()))
                raw = tile.filter(ImageFilter.GaussianBlur(9)).tobytes()
                patch = QImage(raw, rect.width(), rect.height(), QImage.Format.Format_RGBA8888).copy()
        if item.kind != "redact" and patch.isNull():
            raise MemoryError("无法处理遮挡区域")
        painter = QPainter(result)
        if item.kind == "redact":
            painter.fillRect(rect, patch)
        else:
            painter.drawImage(rect, patch)
        painter.end()
    return result


def paint_scene(painter, source, items, crop):
    painter.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform)
    painter.drawImage(0, 0, source)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing)
    spots = [it for it in items if it.kind == "spotlight"]
    if spots:
        shade = QPainterPath()
        shade.addRect(QRectF(source.rect()))
        for spot in spots:
            opening = QPainterPath()
            opening.addRoundedRect(QRectF(spot.bounds()), 8, 8)
            shade = shade.subtracted(opening)
        painter.fillPath(shade, QColor(0, 0, 0, round(255 * spots[-1].style.opacity / 100)))
    for item in items:
        if item.kind not in MASKS and item.kind != "spotlight":
            draw_item(painter, item, source, crop)
    for item in items:
        if item.kind == "redact":
            color = QColor(item.style.color)
            color.setAlpha(255)
            painter.fillRect(item.bounds(), color)
