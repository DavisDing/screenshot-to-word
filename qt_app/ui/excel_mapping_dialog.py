from __future__ import annotations

from openpyxl.utils import get_column_letter
from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QComboBox, QDialog, QDialogButtonBox, QGridLayout, QLabel, QMessageBox,
    QScrollArea, QSizePolicy, QVBoxLayout, QWidget,
)

from qt_app.services.excel_service import ExcelPreview, REQUIRED_ROLES
from qt_app.ui.icons import app_icon
from utils.excel_schema import FIELD_SPECS, validate_column_mapping


class ExcelMappingDialog(QDialog):
    def __init__(self, preview: ExcelPreview, parent=None):
        super().__init__(parent)
        self.preview = preview
        self.combos = {}
        self.samples = {}
        self.setWindowIcon(app_icon())
        self.setWindowTitle("确认 Excel 列含义")
        self.resize(960, 590)
        root = QVBoxLayout(self)
        root.setContentsMargins(30, 25, 30, 25)
        root.setSpacing(14)
        title = QLabel("确认 Excel 列含义")
        title.setObjectName("PageTitle")
        root.addWidget(title)
        subtitle = QLabel()
        subtitle.setTextFormat(Qt.TextFormat.PlainText)
        subtitle.setText(f"{preview.file_path.name}   ›   {preview.sheet_name}      表头行  {preview.header_row}")
        subtitle.setObjectName("MutedLabel")
        subtitle.setWordWrap(True)
        root.addWidget(subtitle)
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        card = QWidget()
        card.setObjectName("Paper")
        grid = QGridLayout(card)
        grid.setContentsMargins(20, 16, 20, 16)
        grid.setHorizontalSpacing(28)
        grid.setVerticalSpacing(3)
        grid.setColumnStretch(1, 2)
        grid.setColumnStretch(2, 3)
        for col, text in enumerate(("用例字段  * 必填", "Excel 列", "样例值")):
            heading = QLabel(text)
            heading.setObjectName("MutedLabel")
            grid.addWidget(heading, 0, col)

        for i, role in enumerate(sorted(FIELD_SPECS, key=lambda k: k not in REQUIRED_ROLES), 1):
            spec = FIELD_SPECS[role]
            label = QLabel(spec.label + (" *" if spec.required else ""))
            hint = (spec.help_text + "\n" + preview.reasons.get(role, "")).strip()
            label.setToolTip(hint)
            combo = QComboBox()
            combo.setToolTip(hint)
            combo.setAccessibleName(spec.label)
            combo.setMinimumWidth(190)
            combo.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
            combo.addItem("不使用", None)
            for column in preview.columns:
                combo.addItem(f"{get_column_letter(column.index)}    {column.header}", column.header)
                combo.setItemData(combo.count() - 1, " / ".join(column.samples) or "暂无样例", Qt.ItemDataRole.ToolTipRole)
                if column.header == preview.suggested_mapping.get(role):
                    combo.setCurrentIndex(combo.count() - 1)
            sample = QLabel()
            sample.setWordWrap(True)
            sample.setTextFormat(Qt.TextFormat.PlainText)
            sample.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
            sample.setMinimumWidth(160)
            sample.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
            self.combos[role], self.samples[role] = combo, sample
            combo.currentIndexChanged.connect(lambda index, key=role: self._show_sample(key, index))
            self._show_sample(role, combo.currentIndex())
            grid.addWidget(label, i, 0)
            grid.addWidget(combo, i, 1)
            grid.addWidget(sample, i, 2)
            grid.setRowMinimumHeight(i, 51)
        scroll.setWidget(card)
        root.addWidget(scroll, 1)
        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        buttons.button(QDialogButtonBox.StandardButton.Ok).setText("确认")
        buttons.button(QDialogButtonBox.StandardButton.Ok).setObjectName("PrimaryButton")
        buttons.button(QDialogButtonBox.StandardButton.Cancel).setText("取消")
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        root.addWidget(buttons)

    def _show_sample(self, role, index):
        text = (" / ".join(self.preview.columns[index - 1].samples) or "暂无样例") if index > 0 else "—"
        self.samples[role].setText(text if len(text) < 90 else text[:89] + "…")
        self.samples[role].setToolTip(text)

    def mapping(self):
        return {role: combo.currentData() for role, combo in self.combos.items()}

    def accept(self):
        mapping = self.mapping()
        missing = [role for role in REQUIRED_ROLES if not mapping.get(role)]
        if missing:
            QMessageBox.warning(self, "缺少必要列", f"请确认这些必要列：{'、'.join(missing)}")
            return
        try:
            validate_column_mapping(mapping)
        except ValueError as exc:
            QMessageBox.warning(self, "列映射冲突", str(exc))
            return
        super().accept()
