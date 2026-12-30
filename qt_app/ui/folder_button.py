from pathlib import Path

from PySide6.QtCore import Qt
from PySide6.QtWidgets import QHBoxLayout, QLabel, QPushButton, QSizePolicy, QVBoxLayout

from qt_app.ui.icons import symbol


class FolderButton(QPushButton):
    """Shared path display for opening a folder or choosing a new one in Settings."""

    def __init__(self, *, output=False, choose=False):
        super().__init__()
        self.title = "Word 输出" if output else "Excel 输入"
        self.setObjectName("FolderChoice" if choose else "FolderLink")
        self.setAccessibleName(("更改" if choose else "打开") + self.title + "文件夹")
        self.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Fixed)
        self.setFixedHeight(68 if choose else 82)
        layout = QHBoxLayout(self)
        layout.setContentsMargins(16, 0, 16, 0)
        layout.setSpacing(12)
        icon = QLabel()
        icon.setAlignment(Qt.AlignmentFlag.AlignCenter)
        icon.setObjectName("Document" if output else "Spreadsheet")
        icon.setFixedSize(36, 36)
        icon.setPixmap(symbol("preview" if output else "sheet", "#1165d9" if output else "#087a50").pixmap(21, 21))
        layout.addWidget(icon)
        labels = QVBoxLayout()
        labels.setSpacing(3)
        labels.setAlignment(Qt.AlignmentFlag.AlignVCenter)
        title = QLabel(self.title)
        title.setObjectName("FolderTitle")
        labels.addWidget(title)
        self.caption = QLabel()
        self.caption.setObjectName("Caption")
        self.caption.setTextFormat(Qt.TextFormat.PlainText)
        self.caption.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
        labels.addWidget(self.caption)
        layout.addLayout(labels, 1)
        end = QLabel()
        if choose:
            end.setText("更改…")
            end.setObjectName("Link")
        else:
            end.setPixmap(symbol("chevron", "#80858f").pixmap(15, 15))
        layout.addWidget(end)
        for label in self.findChildren(QLabel):
            label.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents)

    def set_path(self, path: Path):
        self.path = path
        self.setToolTip(str(path))
        self.setAccessibleDescription(str(path))
        self._elide()

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self._elide()

    def _elide(self):
        self.caption.setText(self.caption.fontMetrics().elidedText(
            self.toolTip(), Qt.TextElideMode.ElideMiddle, self.caption.width()
        ))
