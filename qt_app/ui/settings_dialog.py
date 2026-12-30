from __future__ import annotations

from dataclasses import replace
from pathlib import Path

from PySide6.QtCore import Qt
from PySide6.QtGui import QColor, QKeySequence, QPainter
from PySide6.QtWidgets import (
    QCheckBox, QComboBox, QDialog, QFileDialog, QFrame, QHBoxLayout, QKeySequenceEdit,
    QLabel, QPushButton, QScrollArea, QSlider, QSpinBox, QTabWidget, QVBoxLayout, QWidget,
)

from qt_app.ui.folder_button import FolderButton
from qt_app.ui.preferences import ACTIONS, DEFAULT_KEYS, PORTABLE, TOOLS, Preferences, default_styles


class Switch(QCheckBox):
    """Keep QCheckBox keyboard and accessibility semantics."""

    def __init__(self):
        super().__init__()
        self.setFixedSize(48, 32)

    def hitButton(self, pos):
        return self.rect().contains(pos)

    def paintEvent(self, event):
        with QPainter(self) as painter:
            painter.setRenderHint(QPainter.RenderHint.Antialiasing)
            painter.setPen(Qt.PenStyle.NoPen)
            if self.hasFocus():
                painter.setBrush(QColor("#98caff"))
                painter.drawRoundedRect(0, 1, 48, 30, 15, 15)
            color = QColor("#16864b" if self.isChecked() else "#969ca5")
            painter.setBrush(color.darker(115) if self.isDown() else color)
            painter.drawRoundedRect(3, 4, 42, 24, 12, 12)
            painter.setBrush(Qt.GlobalColor.white)
            painter.drawEllipse(23 if self.isChecked() else 5, 6, 20, 20)


def group(layout, title, action=None):
    label = QLabel(title)
    label.setObjectName("GroupTitle")
    header = QHBoxLayout()
    header.addWidget(label)
    header.addStretch()
    if action is not None:
        header.addWidget(action)
    layout.addLayout(header)
    frame = QFrame()
    frame.setObjectName("Group")
    rows = QVBoxLayout(frame)
    rows.setContentsMargins(1, 1, 1, 1)
    rows.setSpacing(0)
    layout.addWidget(frame)
    return rows


def add_row(rows, name, control):
    if rows.count():
        separator = QFrame()
        separator.setObjectName("Separator")
        separator.setFixedHeight(1)
        rows.addWidget(separator)
    if not name:
        rows.addWidget(control)
        return
    row = QHBoxLayout()
    row.setContentsMargins(16, 6, 16, 6)
    label = QLabel(name)
    label.setBuddy(control)
    control.setAccessibleName(name)
    row.addWidget(label)
    row.addStretch()
    row.addWidget(control)
    rows.addLayout(row)


class SettingsDialog(QDialog):
    def __init__(self, prefs: Preferences, path: Path, parent=None, shortcuts=False):
        super().__init__(parent)
        self.setWindowTitle("设置")
        self.setObjectName("Settings")
        self.resize(610, min(570, self.screen().availableGeometry().height() - 72))
        self.setMinimumSize(470, 380)
        self.prefs, self.path = prefs, path
        self.reset_styles = False
        root = QVBoxLayout(self)
        root.setContentsMargins(24, 20, 24, 18)
        root.setSpacing(10)
        self.tabs = QTabWidget()
        self.tabs.tabBar().setExpanding(False)
        root.addWidget(self.tabs, 1)
        general = self._page("通用")
        self.reset_folders = QPushButton("恢复默认目录")
        self.reset_folders.setObjectName("ResetFolders")
        self.reset_folders.clicked.connect(self._reset_folders)
        folders = group(general, "文件夹", self.reset_folders)
        self.input_btn = FolderButton(choose=True)
        self.output_btn = FolderButton(output=True, choose=True)
        self.input_btn.clicked.connect(lambda: self.choose_folder(False))
        self.output_btn.clicked.connect(lambda: self.choose_folder(True))
        add_row(folders, "", self.input_btn)
        add_row(folders, "", self.output_btn)
        form = group(general, "执行与标注")
        self.tool = QComboBox()
        for name, (title, _) in TOOLS.items():
            self.tool.addItem(title, name)
        self.start = QSpinBox()
        self.start.setRange(1, 9999)
        self.opacity = QSpinBox()
        self.opacity.setRange(60, 100)
        self.opacity.setSuffix("%")
        self.remember = Switch()
        self.tool.setFixedWidth(154)
        add_row(form, "默认标注工具", self.tool)
        self.start.setButtonSymbols(QSpinBox.ButtonSymbols.NoButtons)
        self.start.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.start.setAccessibleName("每张图的起始编号")
        number = QWidget()
        steps = QHBoxLayout(number)
        steps.setContentsMargins(0, 0, 0, 0)
        number.setFixedWidth(154)
        for sign, hint, callback in (("−", "减小编号", self.start.stepDown), ("+", "增大编号", self.start.stepUp)):
            button = QPushButton(sign)
            button.setObjectName("Step")
            button.setAutoRepeat(True)
            button.setAccessibleName(hint)
            button.setFixedSize(33, 33)
            button.clicked.connect(callback)
            steps.addWidget(button)
        steps.insertWidget(1, self.start)
        add_row(form, "每张图的起始编号", number)
        opacity = QWidget()
        controls = QHBoxLayout(opacity)
        controls.setContentsMargins(0, 0, 0, 0)
        slider = QSlider(Qt.Orientation.Horizontal)
        slider.setAccessibleName("悬浮面板不透明度")
        slider.setRange(self.opacity.minimum(), self.opacity.maximum())
        slider.setFixedWidth(128)
        self.opacity.setButtonSymbols(QSpinBox.ButtonSymbols.NoButtons)
        self.opacity.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.opacity.setAccessibleName("悬浮面板不透明度")
        self.opacity.setFixedWidth(76)
        slider.valueChanged.connect(self.opacity.setValue)
        self.opacity.valueChanged.connect(slider.setValue)
        controls.addWidget(slider)
        controls.addWidget(self.opacity)
        add_row(form, "悬浮面板不透明度", opacity)
        add_row(form, "记住各工具上次使用的样式", self.remember)
        general.addStretch()

        keys = self._page("快捷键")
        hint = QLabel("点选后按下新的快捷键，清空即可解绑。")
        hint.setObjectName("Caption")
        keys.addWidget(hint)
        self.editors = {}
        sections = {"capture": "执行面板", "select": "标注工具", "delete": "编辑与保存"}
        for name, (title, _) in ACTIONS.items():
            if name in sections:
                rows = group(keys, sections[name])
            editor = QKeySequenceEdit()
            editor.setMaximumSequenceLength(1)
            editor.setClearButtonEnabled(True)
            editor.setFixedWidth(170)
            editor.keySequenceChanged.connect(self.check)
            self.editors[name] = editor
            add_row(rows, title, editor)
        self.tabs.setCurrentIndex(int(shortcuts))
        self.error = QLabel()
        self.error.setObjectName("Error")
        self.error.setTextFormat(Qt.TextFormat.PlainText)
        self.error.setWordWrap(True)
        self.error.setMinimumWidth(1)
        root.addWidget(self.error)
        buttons = QHBoxLayout()
        reset = QPushButton("恢复本页默认值")
        reset.setObjectName("TextButton")
        reset.clicked.connect(self.reset_page)
        cancel = QPushButton("取消")
        cancel.clicked.connect(self.reject)
        self.apply_btn = QPushButton("保存")
        self.apply_btn.setObjectName("PrimaryButton")
        self.apply_btn.clicked.connect(self.accept)
        self.apply_btn.setDefault(True)
        buttons.addWidget(reset)
        buttons.addStretch()
        buttons.addWidget(cancel)
        buttons.addWidget(self.apply_btn)
        root.addLayout(buttons)
        for button in self.findChildren(QPushButton):
            button.setAutoDefault(False)
        self.populate(prefs)

    def _page(self, title):
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        inner = QWidget()
        inner.setObjectName("SettingsPage")
        layout = QVBoxLayout(inner)
        layout.setContentsMargins(2, 12, 12, 8)
        layout.setSpacing(8)
        scroll.setWidget(inner)
        self.tabs.addTab(scroll, title)
        return layout

    def choose_folder(self, output):
        index = int(output)
        current = self.draft().folders(self.path.parent)[index]
        folder = QFileDialog.getExistingDirectory(
            self, "选择 Word 输出文件夹" if output else "选择 Excel 输入文件夹",
            str(current if current.is_dir() else self.path.parent),
        )
        if folder:
            self.folders[index] = str(Path(folder))
            self._show_folders()
            self.check()

    def _reset_folders(self):
        self.folders = ["", ""]
        self._show_folders()
        self.check()

    def _show_folders(self):
        self.reset_folders.setVisible(any(self.folders))
        source, target = self.draft().folders(self.path.parent)
        self.input_btn.set_path(source)
        self.output_btn.set_path(target)

    def populate(self, prefs, page=None):
        if page in (None, 0):
            self.folders = [prefs.input_dir, prefs.output_dir]
            self.tool.setCurrentIndex(self.tool.findData(prefs.initial_tool))
            self.start.setValue(prefs.number_start)
            self.opacity.setValue(prefs.opacity)
            self.remember.setChecked(prefs.remember)
            self._show_folders()
        if page in (None, 1):
            for name, editor in self.editors.items():
                editor.blockSignals(True)
                editor.setKeySequence(QKeySequence(prefs.keys[name], PORTABLE))
                editor.blockSignals(False)
        self.check()

    def reset_page(self):
        if not self.tabs.currentIndex():
            self.reset_styles = True
        self.populate(Preferences(), self.tabs.currentIndex())

    def draft(self):
        return replace(
            self.prefs, initial_tool=self.tool.currentData(), number_start=self.start.value(),
            input_dir=self.folders[0], output_dir=self.folders[1],
            opacity=self.opacity.value(), remember=self.remember.isChecked(),
            styles=default_styles() if self.reset_styles or not self.remember.isChecked() else self.prefs.styles,
            keys={key: self.editors[key].keySequence().toString(PORTABLE) for key in DEFAULT_KEYS},
        )

    def check(self):
        try:
            self.draft().validate()
        except ValueError as exc:
            self.error.setText(str(exc))
            self.error.show()
            self.apply_btn.setEnabled(False)
            return
        self.error.hide()
        self.error.clear()
        self.apply_btn.setEnabled(True)

    def accept(self):
        draft = self.draft()
        try:
            draft.validate()
            if draft.input_dir or draft.output_dir:
                draft.check_folders(self.path.parent)
            draft.save(self.path)
        except (OSError, ValueError) as exc:
            self.error.setText(str(exc))
            self.error.show()
            return
        self.prefs = draft
        super().accept()
