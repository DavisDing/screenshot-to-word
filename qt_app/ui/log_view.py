from __future__ import annotations

import re

from PySide6.QtCore import Qt, Signal, Slot
from PySide6.QtGui import QColor, QKeySequence, QShortcut
from PySide6.QtWidgets import (
    QApplication, QComboBox, QDialog, QFrame, QHBoxLayout, QHeaderView, QLabel, QSizePolicy,
    QLineEdit, QPlainTextEdit, QPushButton, QTableWidget, QTableWidgetItem, QVBoxLayout,
)

from qt_app.ui.icons import symbol

_PREFIX = re.compile(r"^\[\d{4}-\d\d-\d\d (\d\d:\d\d:\d\d)\] (?:\[([^\]]+)\]\s*)?")
_MAX_ROWS = 1000


def parse_line(line):
    match = _PREFIX.match(line)
    time, tag = match.groups() if match else ("", "")
    message = line[match.end():] if match else line
    if tag == "警告":
        color = "#a45700"
    elif tag in ("错误", "未处理异常") or (not tag and message.startswith(("截图失败", "截图保存失败"))):
        tag, color = "错误", "#c52d37"
    elif tag == "完成":
        color = "#087a50"
    else:
        tag = tag or ("Excel" if message.startswith("Excel") else "信息")
        color = "#1464cf"
    return time, tag, color, message


class LogView(QFrame):
    received = Signal(str)
    expanded = Signal(bool)
    open_folder = Signal()

    def __init__(self):
        super().__init__()
        self.setObjectName("Log")
        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 12, 16, 10)
        layout.setSpacing(8)
        toolbar = QHBoxLayout()
        toolbar.setSpacing(6)
        self.toggle = QPushButton(symbol("down", "#687184"), " 运行日志")
        self.toggle.setObjectName("LogTitle")
        self.toggle.setCheckable(True)
        self.toggle.setChecked(True)
        self.toggle.setToolTip("折叠日志")
        self.toggle.toggled.connect(self._toggle)
        toolbar.addWidget(self.toggle)
        self.count = QLabel()
        self.count.setObjectName("Caption")
        self.count.setToolTip(f"显示本次运行最近 {_MAX_ROWS} 条记录")
        toolbar.addWidget(self.count)
        toolbar.addStretch()
        self.search = QLineEdit()
        self.search.setAccessibleName("搜索日志")
        self.search.setPlaceholderText("搜索日志")
        self.search.addAction(symbol("search", "#6b7380"), QLineEdit.ActionPosition.LeadingPosition)
        self.search.setClearButtonEnabled(True)
        self.search.setMaximumWidth(210)
        self.search.textChanged.connect(self._filter)
        toolbar.addWidget(self.search)
        self.level = QComboBox()
        self.level.setAccessibleName("筛选日志")
        self.level.addItems(["全部", "警告", "错误"])
        self.level.currentIndexChanged.connect(self._filter)
        toolbar.addWidget(self.level)

        def action(icon, text, callback):
            button = QPushButton(symbol(icon, "#474e59"), "")
            button.setObjectName("IconButton")
            button.setFixedSize(34, 34)
            button.setAccessibleName(text)
            button.setToolTip(text)
            if callback is not None:
                button.clicked.connect(callback)
            toolbar.addWidget(button)
            return button

        self.copy_btn = action("copy", "复制选中记录，未选择时复制全部可见记录", self.copy)
        action("folder", "打开日志文件夹", self.open_folder.emit)
        self.expand_btn = action("expand", "展开日志", None)
        self.expand_btn.setCheckable(True)
        self.expand_btn.toggled.connect(self._expand)
        layout.addLayout(toolbar)
        self.rule = QFrame()
        self.rule.setObjectName("Separator")
        self.rule.setFixedHeight(1)
        layout.addWidget(self.rule)
        self.table = QTableWidget(0, 3)
        self.table.setAccessibleName("运行日志，双击或按回车查看详情")
        self.table.setShowGrid(False)
        self.table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.table.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        self.table.setWordWrap(False)
        self.table.verticalHeader().hide()
        self.table.verticalHeader().setDefaultSectionSize(33)
        header = self.table.horizontalHeader()
        header.hide()
        header.setSectionResizeMode(QHeaderView.ResizeMode.Fixed)
        header.setStretchLastSection(True)
        self.table.setColumnWidth(0, 86)
        self.table.setColumnWidth(1, 70)
        self.table.cellActivated.connect(self._details)
        layout.addWidget(self.table, 1)
        self.empty = QLabel("没有匹配的日志")
        self.empty.setObjectName("MutedLabel")
        self.empty.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(self.empty, 1)
        self.empty.hide()
        QShortcut(QKeySequence.StandardKey.Copy, self.table, activated=self.copy,
                  context=Qt.ShortcutContext.WidgetShortcut)
        QShortcut(QKeySequence.StandardKey.Find, self, activated=self._find)
        self.received.connect(self.append)

    def _find(self):
        self.toggle.setChecked(True)
        self.search.setFocus()
        self.search.selectAll()

    def _toggle(self, opened):
        self.toggle.setIcon(symbol("down" if opened else "chevron", "#687184"))
        self.toggle.setToolTip("折叠日志" if opened else "显示日志")
        if not opened:
            self.expand_btn.setChecked(False)
        for widget in (self.search, self.level, self.copy_btn, self.rule):
            widget.setVisible(opened)
        self.setSizePolicy(QSizePolicy.Policy.Preferred,
                           QSizePolicy.Policy.Expanding if opened else QSizePolicy.Policy.Fixed)
        self._update_count()

    def _expand(self, checked):
        if checked:
            self.toggle.setChecked(True)
        self.expand_btn.setIcon(symbol("collapse" if checked else "expand", "#474e59"))
        text = "收起日志" if checked else "展开日志"
        self.expand_btn.setToolTip(text)
        self.expand_btn.setAccessibleName(text)
        self.expanded.emit(checked)

    @Slot(str)
    def append(self, line):
        table = self.table
        bar = table.verticalScrollBar()
        follow = bar.value() == bar.maximum()
        if table.rowCount() == _MAX_ROWS:
            table.removeRow(0)
        row = table.rowCount()
        table.insertRow(row)
        time, tag, color, message = parse_line(line)
        for col, (value, ink) in enumerate(((time, "#666e7b"), (tag, color), (" ".join(message.splitlines()), "#242830"))):
            item = QTableWidgetItem(value)
            item.setForeground(QColor(ink))
            table.setItem(row, col, item)
        table.item(row, 0).setData(Qt.ItemDataRole.UserRole, line)
        self._filter_row(row)
        self._update_count()
        if follow:
            table.scrollToBottom()

    def _line(self, row):
        return self.table.item(row, 0).data(Qt.ItemDataRole.UserRole)

    def _filter_row(self, row):
        tag = self.table.item(row, 1).text()
        matches = (not self.level.currentIndex() or tag == self.level.currentText())
        matches = matches and self.search.text().casefold() in self._line(row).casefold()
        self.table.setRowHidden(row, not matches)

    def _filter(self):
        self.table.clearSelection()
        for row in range(self.table.rowCount()):
            self._filter_row(row)
        self._update_count()
        self.table.scrollToBottom()

    def _update_count(self):
        total = self.table.rowCount()
        visible = total - self.table.verticalHeader().hiddenSectionCount()
        self.count.setText(f"{visible} / {total}" if total != visible else str(total))
        self.table.setVisible(self.toggle.isChecked() and bool(visible))
        self.empty.setVisible(self.toggle.isChecked() and not visible)
        self.copy_btn.setEnabled(bool(visible))

    def toPlainText(self):
        return "\n".join(self._line(i) for i in range(self.table.rowCount()) if not self.table.isRowHidden(i))

    def copy(self):
        selected = sorted(i.row() for i in self.table.selectionModel().selectedRows())
        text = "\n".join(self._line(row) for row in selected) if selected else self.toPlainText()
        if text:
            QApplication.clipboard().setText(text)

    def _details(self, row, _column):
        dialog = QDialog(self)
        dialog.setWindowTitle("日志详情")
        dialog.resize(600, 300)
        layout = QVBoxLayout(dialog)
        text = QPlainTextEdit()
        text.setReadOnly(True)
        text.setPlainText(self._line(row))
        layout.addWidget(text)
        dialog.exec()
        dialog.deleteLater()
