from __future__ import annotations

from functools import partial
from pathlib import Path

from PySide6.QtCore import QSize, Qt, QTimer
from PySide6.QtGui import QKeySequence, QPixmap, QShortcut
from PySide6.QtWidgets import (
    QApplication, QColorDialog, QComboBox, QDialog, QFrame, QHBoxLayout, QLabel,
    QMenu, QMessageBox, QPushButton, QScrollArea, QSizePolicy, QSpinBox, QToolButton, QVBoxLayout, QWidget,
)

from qt_app.services.word_service import REPORT_IMAGE_MM
from qt_app.ui.annotation_canvas import AnnotationCanvas
from qt_app.ui.annotation_render import BADGES, LINES, TEXT
from qt_app.ui.icons import app_icon, symbol
from qt_app.ui.preferences import ACTIONS, COLORS, PORTABLE, TOOLS, Preferences, shortcut_text

GROUPS = {
    "select": (), "arrow": ("arrow", "line"), "rect": ("rect", "ellipse"),
    "text": (), "number": (), "pen": (), "highlighter": (),
    "redact": ("redact", "pixelate", "blur"), "crop": (),
    "more": ("loupe", "spotlight", "bubble", "stamp", "picker"),
}


class AnnotatorWindow(QDialog):
    def __init__(self, image_path: Path, parent=None, *, prefs=None, item=None):
        super().__init__(parent)
        self.setWindowIcon(app_icon())
        self.setWindowTitle("截图标注")
        self.setObjectName("Editor")
        available = self.screen().availableGeometry()
        self.resize(min(1320, available.width() - 32), min(850, available.height() - 64))
        self.result_path = None
        self.item = item
        self.prefs = prefs or Preferences()
        self.canvas = AnnotationCanvas(image_path, self, self.prefs)
        self.auto_fit = True
        self.buttons = {}
        self.shortcuts = []
        self._build_ui()
        self._bind_keys()
        self.canvas.selection_changed.connect(self._sync)
        self.canvas.editing.connect(self._editing)
        QApplication.instance().focusChanged.connect(self._focus_changed)
        self.setMinimumWidth(850)
        self.canvas.setFocus()

    def _label(self, key):
        value = shortcut_text(self.prefs.keys[key])
        return ACTIONS[key][0] + (f"   {value}" if value else "")

    def _bind_keys(self):
        callbacks = {
            "delete": self.canvas.delete_selected, "undo": self.canvas.undo, "redo": self.canvas.redo,
            "preview": self.preview, "save": self._save,
        }
        for name in TOOLS:
            callbacks[name] = partial(self.activate_tool, name)
        for name, fn in callbacks.items():
            value = self.prefs.keys[name]
            if value:
                key = QShortcut(QKeySequence(value, PORTABLE), self, activated=fn)
                key.setAutoRepeat(False)
                self.shortcuts.append(key)

    def _editing(self, active):
        for key in self.shortcuts:
            key.setEnabled(not active)

    def _focus_changed(self, old, new):
        self._editing(self.canvas.input.isVisible() or
                      (isinstance(new, QSpinBox) and self.isAncestorOf(new)))

    def activate_tool(self, name):
        self.canvas.setFocus()
        self.canvas.set_tool(name)

    def _build_ui(self):
        root = QVBoxLayout(self)
        root.setContentsMargins(14, 12, 14, 12)
        root.setSpacing(10)
        top = QHBoxLayout()
        self.title = QLabel("截图标注")
        self.title.setObjectName("EditorTitle")
        top.addWidget(self.title)
        bar = QFrame()
        bar.setObjectName("Tools")
        tools = QHBoxLayout(bar)
        tools.setContentsMargins(5, 5, 5, 5)
        tools.setSpacing(2)
        for key, group in GROUPS.items():
            button = QToolButton()
            button.setIcon(symbol(key))
            button.setIconSize(QSize(18, 18))
            title = {"more": "更多", "rect": "形状", "redact": "遮挡"}.get(key)
            button.setText(title or ACTIONS[key][0])
            button.setToolTip(self._label(key) if key != "more" else "更多工具")
            button.setCheckable(True)
            button.setFocusPolicy(Qt.FocusPolicy.NoFocus)
            self.buttons[key] = button
            if group:
                menu = QMenu(button)
                for name in group:
                    action = menu.addAction(self._label(name))
                    action.triggered.connect(lambda checked=False, k=name: self.activate_tool(k))
                button.setMenu(menu)
                button.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup if key == "more"
                                    else QToolButton.ToolButtonPopupMode.MenuButtonPopup)
            if key != "more":
                button.clicked.connect(lambda checked=False, k=key: self.activate_tool(k))
            tools.addWidget(button)
        bar.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
        self.bar = bar
        top.addWidget(bar, 1)
        for key, callback in (("undo", self.canvas.undo), ("redo", self.canvas.redo),
                              ("delete", self.canvas.delete_selected)):
            b = QToolButton()
            b.setIcon(symbol(key))
            b.setToolTip(self._label(key))
            b.clicked.connect(callback)
            self.buttons[key] = b
            top.addWidget(b)
        cancel = QPushButton("取消")
        cancel.clicked.connect(self.reject)
        top.addWidget(cancel)
        save = QPushButton("保存到报告")
        save.setObjectName("PrimaryButton")
        save.setToolTip(self._label("save"))
        save.clicked.connect(self._save)
        top.addWidget(save)
        root.addLayout(top)

        self.scroll = QScrollArea()
        self.scroll.setWidget(self.canvas)
        self.scroll.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.scroll.setObjectName("Workspace")
        root.addWidget(self.scroll, 1)

        bottom = QHBoxLayout()
        bottom.addStrut(50)
        self.preview_btn = QPushButton(symbol("preview"), "报告预览")
        self.preview_btn.setToolTip(self._label("preview"))
        self.preview_btn.clicked.connect(self.preview)
        bottom.addWidget(self.preview_btn)
        bottom.addStretch()
        self.options = QFrame()
        self.options.setObjectName("Tools")
        options = QHBoxLayout(self.options)
        options.setContentsMargins(10, 5, 10, 5)
        self.kind_label = QLabel()
        options.addWidget(self.kind_label)
        options.setSpacing(4)
        self.swatches = []
        for color in COLORS:
            b = QToolButton()
            b.setFixedSize(24, 24)
            b.setCheckable(True)
            b.setStyleSheet("QToolButton {padding:0; border-radius:12px; background:" + color +
                            ";border:2px solid #41434b} QToolButton:checked {border:3px solid #82c4ff}")
            b.setToolTip(color)
            b.clicked.connect(lambda checked=False, c=color: self.canvas.change_style(color=c))
            options.addWidget(b)
            self.swatches.append(b)
        self.color_btn = QToolButton()
        self.color_btn.setText("+")
        self.color_btn.setToolTip("自定义颜色")
        self.color_btn.clicked.connect(self.choose_color)
        options.addWidget(self.color_btn)
        self.spins = {}
        for name, title, low, high, suffix in (
            ("width", "线宽", 1, 96, " px"), ("size", "字号", 8, 200, " px"),
            ("opacity", "不透明度", 5, 95, "%"), ("number", "编号", 1, 99999, ""),
        ):
            spin = QSpinBox()
            spin.setRange(low, high)
            spin.setSuffix(suffix)
            spin.setKeyboardTracking(False)
            spin.editingFinished.connect(self._finish_number_edit)
            spin.setToolTip(title)
            spin.setAccessibleName(title)
            spin.valueChanged.connect(lambda v, n=name: self._set_value(n, v))
            self.spins[name] = spin
            options.addWidget(spin)
        self.toggles = {}
        for name, label in (("dashed", "虚线"), ("double", "双向"), ("rounded", "圆角"), ("fill", "填充")):
            b = QToolButton()
            b.setText(label)
            b.setCheckable(True)
            b.clicked.connect(lambda state, k=name: self.canvas.change_style(**{k: state}))
            self.toggles[name] = b
            options.addWidget(b)
        self.stamp = QComboBox()
        self.stamp.addItems(["✓", "✕", "!"])
        self.stamp.textActivated.connect(lambda s: self.canvas.change_style(stamp=s))
        options.addWidget(self.stamp)
        bottom.addWidget(self.options)
        bottom.addStretch()
        for label, multiplier in (("−", 1 / 1.15), ("+", 1.15)):
            b = QToolButton()
            b.setText(label)
            b.clicked.connect(lambda checked=False, m=multiplier: self.set_zoom(self.canvas.scale_factor * m))
            bottom.addWidget(b)
            if label == "−":
                self.zoom_label = QToolButton()
                self.zoom_label.setText("100%")
                self.zoom_label.setToolTip("原始大小")
                self.zoom_label.clicked.connect(lambda: self.set_zoom(1))
                self.canvas.zoom_changed.connect(lambda v: self.zoom_label.setText(f"{round(v * 100)}%"))
                bottom.addWidget(self.zoom_label)
        fit = QToolButton()
        fit.setText("适配")
        fit.clicked.connect(self.fit_to_window)
        bottom.addWidget(fit)
        root.addLayout(bottom)
        for b in self.findChildren(QPushButton):
            b.setAutoDefault(False)
        self._compact()

    def _finish_number_edit(self):
        if self.sender().hasFocus():
            self.canvas.setFocus()

    def _set_value(self, name, value):
        if name == "number":
            self.canvas.change_number(value)
        else:
            self.canvas.change_style(**{name: value})

    def choose_color(self):
        from PySide6.QtGui import QColor
        color = QColorDialog.getColor(QColor(self.canvas.style.color), self, "选择标注颜色")
        if color.isValid():
            self.canvas.change_style(color=color.name())

    def _sync(self):
        c = self.canvas
        kind = c.current_kind
        style = c.style
        for name, group in GROUPS.items():
            self.buttons[name].setChecked(name == c.tool or c.tool in group)
        self.buttons["undo"].setEnabled(c.can_undo)
        self.buttons["redo"].setEnabled(c.can_redo)
        self.buttons["delete"].setEnabled(c.selected is not None or (kind == "crop" and c.crop_rect is not None))
        self.options.setVisible(kind not in {"select", "crop"})
        self.kind_label.setText(TOOLS[kind][0])
        colorable = kind not in {"spotlight", "blur", "pixelate", "picker"}
        for i, (b, color) in enumerate(zip(self.swatches, COLORS)):
            b.setVisible(colorable and (self.width() >= 990 or i in (0, 2, 4, 7)))
            b.setChecked(color == style.color)
        self.color_btn.setVisible(colorable)
        self.color_btn.setToolTip("自定义颜色 " + style.color)
        self.color_btn.setStyleSheet("" if style.color in COLORS else f"border-bottom: 4px solid {style.color};")
        for name, visible in {
            "width": kind in LINES | {"rect", "ellipse", "pen", "highlighter", "loupe"},
            "size": kind in BADGES | TEXT, "opacity": kind in {"highlighter", "spotlight"},
            "number": kind == "number",
        }.items():
            spin = self.spins[name]
            spin.setVisible(visible)
            spin.blockSignals(True)
            value = getattr(style, name, c.next_number)
            if name == "number" and kind == "number" and c.selected is not None:
                value = int(c.annotations[c.selected].text)
            spin.setValue(value)
            spin.blockSignals(False)
        self.stamp.setVisible(kind == "stamp")
        self.stamp.setCurrentText(style.stamp)
        for name, visible in {"rounded": kind == "rect", "fill": kind in ("rect", "ellipse", "text"),
                              "double": kind == "arrow", "dashed": kind in LINES | {"rect", "ellipse"}}.items():
            self.toggles[name].setVisible(visible)
            self.toggles[name].setChecked(getattr(style, name))

    def preview(self):
        try:
            image = self.canvas.output_image()
        except Exception as exc:
            QMessageBox.critical(self, "预览失败", str(exc))
            return
        dialog = QDialog(self)
        dialog.setWindowTitle("报告预览 · 当前步骤")
        image_width = round(REPORT_IMAGE_MM / 25.4 * self.logicalDpiX())
        dialog.resize(min(image_width + 170, self.width()), min(830, self.height()))
        layout = QVBoxLayout(dialog)
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        page = QWidget()
        page.setObjectName("Paper")
        body = QVBoxLayout(page)
        body.setContentsMargins(50, 38, 50, 38)
        body.setSpacing(12)
        if self.item:
            lines = [self.item.case_name, f"验证点：{self.item.checkpoint}", *self.item.step_note().splitlines()]
            for i, text in enumerate(lines):
                label = QLabel()
                label.setTextFormat(Qt.TextFormat.PlainText)
                label.setWordWrap(True)
                label.setText(text)
                if not i:
                    label.setObjectName("PageTitle")
                body.addWidget(label)
        preview = QLabel()
        width = min(image_width, dialog.width() - 155)
        preview.setPixmap(QPixmap.fromImage(image).scaledToWidth(width, Qt.TransformationMode.SmoothTransformation))
        body.addWidget(preview)
        body.addStretch()
        scroll.setWidget(page)
        layout.addWidget(scroll)
        buttons = QHBoxLayout()
        back = QPushButton("返回标注")
        back.clicked.connect(dialog.reject)
        save = QPushButton("保存到报告")
        save.setObjectName("PrimaryButton")
        save.clicked.connect(dialog.accept)
        save.setAutoDefault(False)
        buttons.addWidget(back)
        buttons.addStretch()
        buttons.addWidget(save)
        layout.addLayout(buttons)
        save_key = self.prefs.keys["save"]
        if save_key:
            QShortcut(QKeySequence(save_key, PORTABLE), dialog, activated=dialog.accept)
        if dialog.exec() == QDialog.DialogCode.Accepted:
            self._save()
        dialog.deleteLater()

    def _compact(self):
        compact = self.width() < 1230
        self.preview_btn.setText("报告预览" if self.width() >= 990 else "")
        self.kind_label.setVisible(self.width() >= 990)
        self.title.setVisible(not compact)
        for name in GROUPS:
            self.buttons[name].setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonIconOnly if compact or name == "more"
                                                   else Qt.ToolButtonStyle.ToolButtonTextBesideIcon)

        self.bar.setMaximumWidth(540 if compact else 830)
        self.bar.setMinimumWidth(475)
        self._sync()

    def showEvent(self, event):
        super().showEvent(event)
        if self.auto_fit:
            QTimer.singleShot(0, self, self.fit_to_window)

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self._compact()
        if self.auto_fit:
            self.fit_to_window()

    def fit_to_window(self):
        self.auto_fit = True
        self.canvas.fit_to(self.scroll.viewport().size())

    def set_zoom(self, scale):
        self.auto_fit = False
        self.canvas.set_scale(scale)

    def _save(self):
        try:
            self.result_path = self.canvas.save_to()
        except Exception as exc:
            QMessageBox.critical(self, "保存失败", str(exc))
            return
        self.accept()
