from __future__ import annotations

from dataclasses import replace
from pathlib import Path

from PySide6.QtGui import QKeySequence
from PySide6.QtWidgets import (
    QCheckBox, QComboBox, QDialog, QFormLayout, QHBoxLayout, QKeySequenceEdit,
    QLabel, QPushButton, QScrollArea, QSpinBox, QTabWidget, QVBoxLayout, QWidget,
)

from qt_app.ui.preferences import ACTIONS, DEFAULT_KEYS, PORTABLE, TOOLS, Preferences, default_styles


class SettingsDialog(QDialog):
    def __init__(self, prefs: Preferences, path: Path, parent=None, shortcuts=False):
        super().__init__(parent)
        self.setWindowTitle("设置")
        self.resize(580, 570)
        self.prefs, self.path = prefs, path
        self.reset_styles = False
        root = QVBoxLayout(self)
        root.setContentsMargins(24, 20, 24, 20)
        self.tabs = QTabWidget()
        root.addWidget(self.tabs)
        general = QWidget()
        form = QFormLayout(general)
        form.setContentsMargins(26, 32, 26, 32)
        form.setSpacing(20)
        self.tool = QComboBox()
        for name, (title, _) in TOOLS.items():
            self.tool.addItem(title, name)
        self.start = QSpinBox()
        self.start.setRange(1, 9999)
        self.opacity = QSpinBox()
        self.opacity.setRange(60, 100)
        self.opacity.setSuffix("%")
        self.remember = QCheckBox("记住各工具上次使用的样式")
        form.addRow("默认标注工具", self.tool)
        form.addRow("每张图的起始编号", self.start)
        form.addRow("悬浮面板不透明度", self.opacity)
        form.addRow("", self.remember)
        self.tabs.addTab(general, "执行与标注")

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        inner = QWidget()
        keys = QFormLayout(inner)
        keys.setContentsMargins(24, 12, 24, 12)
        keys.setSpacing(8)
        self.editors = {}
        for name, (title, _) in ACTIONS.items():
            if name in ("capture", "select", "delete"):
                heading = QLabel({"capture": "执行面板", "select": "标注工具", "delete": "编辑与保存"}[name])
                heading.setObjectName("SectionTitle")
                keys.addRow(heading)
            editor = QKeySequenceEdit()
            editor.setAccessibleName(title)
            editor.setMaximumSequenceLength(1)
            editor.setClearButtonEnabled(True)
            editor.keySequenceChanged.connect(self.check)
            self.editors[name] = editor
            keys.addRow(title, editor)
        scroll.setWidget(inner)
        self.tabs.addTab(scroll, "快捷键")
        self.tabs.setCurrentIndex(int(shortcuts))
        self.error = QLabel()
        self.error.setObjectName("Error")
        self.error.setWordWrap(True)
        root.addWidget(self.error)
        buttons = QHBoxLayout()
        reset = QPushButton("恢复本页默认值")
        reset.clicked.connect(self.reset_page)
        cancel = QPushButton("取消")
        cancel.clicked.connect(self.reject)
        self.apply_btn = QPushButton("保存")
        self.apply_btn.setObjectName("PrimaryButton")
        self.apply_btn.clicked.connect(self.accept)
        buttons.addWidget(reset)
        buttons.addStretch()
        buttons.addWidget(cancel)
        buttons.addWidget(self.apply_btn)
        root.addLayout(buttons)
        self.populate(prefs)

    def populate(self, prefs, page=None):
        if page in (None, 0):
            self.tool.setCurrentIndex(self.tool.findData(prefs.initial_tool))
            self.start.setValue(prefs.number_start)
            self.opacity.setValue(prefs.opacity)
            self.remember.setChecked(prefs.remember)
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
            opacity=self.opacity.value(), remember=self.remember.isChecked(),
            styles=default_styles() if self.reset_styles or not self.remember.isChecked() else self.prefs.styles,
            keys={key: self.editors[key].keySequence().toString(PORTABLE) for key in DEFAULT_KEYS},
        )

    def check(self):
        try:
            self.draft().validate()
        except ValueError as exc:
            self.error.setText(str(exc))
            self.apply_btn.setEnabled(False)
            return
        self.error.clear()
        self.apply_btn.setEnabled(True)

    def accept(self):
        draft = self.draft()
        try:
            draft.save(self.path)
        except (OSError, ValueError) as exc:
            self.error.setText(str(exc))
            return
        self.prefs = draft
        super().accept()
