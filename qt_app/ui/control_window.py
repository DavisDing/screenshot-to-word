from __future__ import annotations

from pathlib import Path
from dataclasses import replace
from typing import TYPE_CHECKING, Dict, List, Optional, Tuple
from uuid import uuid4

from PySide6.QtCore import Qt, QTimer
from PySide6.QtGui import QKeySequence, QShortcut
from PySide6.QtWidgets import (
    QDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QMessageBox,
    QProgressBar,
    QScrollArea,
    QApplication,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from qt_app.models.test_case import TestItem
from qt_app.services.screenshot_service import CaptureCancelled
from qt_app.ui.annotator_window import AnnotatorWindow
from qt_app.ui.icons import app_icon, symbol
from qt_app.ui.preferences import PORTABLE, Preferences, shortcut_text

if TYPE_CHECKING:
    from qt_app.services.excel_service import ExcelService
    from qt_app.services.screenshot_service import ScreenshotService
    from qt_app.services.word_service import WordService


class ControlWindow(QDialog):
    """Small floating execution panel shown near the bottom-right corner."""

    def __init__(
        self,
        items: List[TestItem],
        excel_service: ExcelService,
        screenshot_service: ScreenshotService,
        word_service: WordService,
        logger,
        parent=None,
        owner_window: Optional[QWidget] = None,
        prefs: Optional[Preferences] = None, settings_path: Optional[Path] = None,
    ):
        super().__init__(parent)
        self.prefs = prefs or Preferences()
        self.settings_path = settings_path
        self.setObjectName("Execution")
        self.items = items
        self.excel_service = excel_service
        self.screenshot_service = screenshot_service
        self.word_service = word_service
        self.logger = logger
        self.owner_window = owner_window
        self.index = 0
        self.last_image: Optional[Path] = None
        self._retry_operation_id: Optional[str] = None
        self.current_saved = False
        self._image_pending_cleanup = False
        self.field_rows: Dict[str, Tuple[QWidget, QLabel, QLabel]] = {}
        icon = app_icon()
        if not icon.isNull():
            self.setWindowIcon(icon)
        self.setWindowTitle("执行控制")
        self.resize(420, 440)
        self.setMinimumSize(380, 360)
        self.setWindowFlag(Qt.WindowType.WindowStaysOnTopHint, True)
        self.setWindowOpacity(self.prefs.opacity / 100)
        self._build_ui()
        self._refresh()
        self._move_to_bottom_right()
        if self.prefs.keys["capture"]:
            shortcut = QShortcut(QKeySequence(self.prefs.keys["capture"], PORTABLE), self,
                                 activated=self.capture_and_annotate)
            shortcut.setAutoRepeat(False)

    def showEvent(self, event):  # noqa: N802 - Qt API
        super().showEvent(event)
        self._move_to_bottom_right()

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(12, 12, 12, 12)
        root.setSpacing(9)

        header = QFrame()
        header.setObjectName("FloatingCard")
        header_layout = QVBoxLayout(header)
        header_layout.setContentsMargins(12, 10, 12, 10)
        header_layout.setSpacing(7)
        title_row = QHBoxLayout()
        self.sheet_label = title = QLabel("执行控制")
        title.setTextFormat(Qt.TextFormat.PlainText)
        title.setObjectName("PanelTitle")
        self.progress_label = QLabel("-")
        self.progress_label.setObjectName("MutedLabel")
        title_row.addWidget(title)
        title_row.addStretch(1)
        title_row.addWidget(self.progress_label)
        self.progress = QProgressBar()
        self.progress.setTextVisible(False)
        self.progress.setFixedHeight(5)
        header_layout.addLayout(title_row)
        header_layout.addWidget(self.progress)
        root.addWidget(header)

        card = QFrame()
        card.setObjectName("FloatingCard")
        self.fields_layout = QVBoxLayout(card)
        self.fields_layout.setContentsMargins(16, 16, 16, 16)
        self.fields_layout.setSpacing(12)
        self.fields_layout.setAlignment(Qt.AlignmentFlag.AlignTop)
        for key, name in [
            ("case", "用例"),
            ("checkpoint", "验证点"),
            ("step", "步骤"),
            ("desc", "描述"),
            ("expected", "预期"),
        ]:
            self._add_field_row(key, name)
        self.fields_scroll = QScrollArea()
        self.fields_scroll.setObjectName("Fields")
        self.fields_scroll.setWidgetResizable(True)
        self.fields_scroll.setWidget(card)
        self.fields_scroll.setMinimumHeight(160)
        root.addWidget(self.fields_scroll, stretch=1)

        buttons1 = QHBoxLayout()
        buttons1.setSpacing(8)
        capture_key = shortcut_text(self.prefs.keys["capture"])
        self.capture_btn = QPushButton(symbol("camera"), f"截图并标注   {capture_key}".rstrip())
        self.capture_btn.setObjectName("PrimaryButton")
        self.capture_btn.clicked.connect(self.capture_and_annotate)
        self.finish_btn = QPushButton("下一条")
        self.finish_btn.clicked.connect(self.finish_current)
        self.finish_btn.setMinimumHeight(self.capture_btn.sizeHint().height())
        buttons1.addWidget(self.capture_btn, stretch=2)
        buttons1.addWidget(self.finish_btn, stretch=1)
        root.addLayout(buttons1)

        buttons2 = QHBoxLayout()
        self.skip_btn = QPushButton("跳过")
        self.skip_btn.setObjectName("Skip")
        self.skip_btn.clicked.connect(self.skip_current)
        self.close_btn = QPushButton("结束")
        self.close_btn.setObjectName("DangerButton")
        self.close_btn.clicked.connect(self.reject)
        buttons2.addWidget(self.close_btn)
        buttons2.addStretch()
        buttons2.addWidget(self.skip_btn)
        root.addLayout(buttons2)
        for btn in self.findChildren(QPushButton):
            btn.setAutoDefault(False)

    def _add_field_row(self, key: str, name: str) -> None:
        row = QFrame()
        layout = QHBoxLayout(row)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(8)
        key_label = QLabel(name)
        key_label.setObjectName("PanelKey")
        key_label.setFixedWidth(62)
        key_label.setVisible(key != "case")
        key_label.setAlignment(Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft)
        value_label = QLabel("-")
        value_label.setTextFormat(Qt.TextFormat.PlainText)
        value_label.setObjectName("PageTitle" if key == "case" else "PanelValue")
        value_label.setWordWrap(True)
        value_label.setAlignment(Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft)
        value_label.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        layout.addWidget(key_label)
        layout.addWidget(value_label, stretch=1)
        self.fields_layout.addWidget(row)
        self.field_rows[key] = (row, key_label, value_label)

    def _set_field(self, key: str, value: str, required: bool = False) -> None:
        row, _key_label, value_label = self.field_rows[key]
        text = value.strip() if value else ""
        row.setVisible(required or bool(text))
        value_label.setText(text or "-")

    def _move_to_bottom_right(self) -> None:
        screen = self.screen()
        if not screen:
            return
        geo = screen.availableGeometry()
        self.move(geo.right() - self.width() - 24, geo.bottom() - self.height() - 36)

    def _keep_owner_hidden(self) -> None:
        # 执行期间主窗口不再露出，避免进入截图画面；只在整个执行面板结束后由 MainWindow 恢复。
        if self.owner_window is not None:
            self.owner_window.hide()

    def _restore_panel(self) -> None:
        self._keep_owner_hidden()
        self.setWindowOpacity(self.prefs.opacity / 100)
        self.showNormal()
        self.show()
        self.adjustSize()
        self._move_to_bottom_right()
        self.raise_()
        self.activateWindow()

    def _current(self) -> Optional[TestItem]:
        if 0 <= self.index < len(self.items):
            return self.items[self.index]
        return None

    def _refresh(self) -> None:
        self._retry_operation_id = None
        # A successfully persisted screenshot can be removed once moving on.
        # Failed saves keep it available for a retry.
        if self._image_pending_cleanup:
            self._cleanup_current_image()
        if self.last_image is not None and self.last_image.parent == self.screenshot_service.temp_dir:
            try:
                self.last_image.unlink(missing_ok=True)
            except OSError as exc:
                self.logger.log(f"[警告] 清理未保存临时截图失败：{self.last_image}：{exc}")
            else:
                self.last_image = None
        total = len(self.items)
        item = self._current()
        self.progress.setRange(0, max(total, 1))
        self.progress.setValue(min(self.index, total))
        self.progress_label.setText(f"{min(self.index + 1, total)}/{total}" if item else f"{total}/{total}")
        if item is None:
            self._finish_all()
            return
        self.last_image = None
        self.current_saved = False
        self._set_field("case", item.case_name, required=True)
        self.sheet_label.setText(item.sheet_name or "执行控制")
        self.setWindowTitle(f"执行控制 — {item.sheet_name}" if item.sheet_name else "执行控制")
        self._set_field("checkpoint", item.checkpoint, required=True)
        self._set_field("step", item.step_name)
        self._set_field("desc", item.step_description)
        self._set_field("expected", item.expected_result)
        self.fields_scroll.verticalScrollBar().setValue(0)
        self.fields_scroll.setMinimumHeight(min(320, max(155, self.fields_layout.heightForWidth(340))))
        self.finish_btn.setText("下一条")
        self.finish_btn.setEnabled(False)
        self.adjustSize()
        self._move_to_bottom_right()

    def capture_and_annotate(self) -> None:
        item = self._current()
        if not item:
            return
        app = QApplication.instance()
        if app is not None:
            app.setQuitOnLastWindowClosed(False)
        self.logger.log(f"[截图] 开始截图：{item.display_title}")
        self._keep_owner_hidden()
        self.hide()
        # 给系统一点时间真正隐藏窗口，避免主程序或执行面板进入截图。
        QTimer.singleShot(450, lambda: self._do_capture(item))

    def _do_capture(self, item: TestItem) -> None:
        self._keep_owner_hidden()
        try:
            image_path = self.screenshot_service.capture_fullscreen(item.case_name)
        except CaptureCancelled:
            self.logger.log("[截图] 已取消系统截图")
            self._restore_panel()
            return
        except Exception as exc:
            self.logger.log(f"[错误] 截图失败：{exc}")
            self._restore_panel()
            QMessageBox.critical(self, "截图失败", f"无法完成截图：{exc}")
            return
        self._keep_owner_hidden()
        if not image_path:
            self._restore_panel()
            QMessageBox.warning(self, "截图失败", "无法完成截图，请检查系统截图权限。")
            return

        annotator = None
        try:
            annotator = AnnotatorWindow(image_path, None, item=item, prefs=self.prefs)
            result = annotator.exec()
            if result == QDialog.DialogCode.Accepted and annotator.result_path:
                if self.last_image and self.last_image != annotator.result_path:
                    self._discard_capture(self.last_image)
                self._image_pending_cleanup = False
                self.last_image = annotator.result_path
                if self.prefs.remember and annotator.canvas.styles != self.prefs.styles:
                    updated = replace(self.prefs, styles=annotator.canvas.styles.copy())
                    try:
                        if self.settings_path:
                            updated.save(self.settings_path)
                    except (OSError, ValueError) as exc:
                        self.logger.log(f"[错误] 无法保存标注偏好：{exc}")
                    self.prefs.styles = updated.styles
                self.logger.log(f"[标注] 标注完成：{self.last_image}")
                self._save_current_result(item, self.last_image)
            else:
                self.logger.log("[标注] 用户取消标注")
                self._discard_capture(image_path)
        except Exception as exc:
            if self.last_image != image_path:
                self._discard_capture(image_path)
            self.logger.log(f"[错误] 标注失败：{exc}")
            self._restore_panel()
            QMessageBox.critical(self, "标注失败", str(exc))
            return
        finally:
            if annotator is not None:
                annotator.deleteLater()
        # 标注窗口关闭后，下一轮事件循环再恢复执行面板，避免 exec() 收尾阶段抢焦点失败。
        QTimer.singleShot(0, self._restore_panel)

    def _discard_capture(self, path):
        if path.parent == self.screenshot_service.temp_dir:
            try:
                path.unlink(missing_ok=True)
            except OSError as exc:
                self.logger.log(f"[警告] 清理临时截图失败：{exc}")

    def _save_current_result(
        self, item: TestItem, image_path: Path, *, operation_id: Optional[str] = None,
    ) -> bool:
        self.last_image = image_path
        # Identical screenshots are valid new evidence. Only an explicit retry
        # resumes the same Word insertion after a partial save.
        operation_id = operation_id or uuid4().hex
        report_path = None
        try:
            with self.excel_service.save_guard():
                self.excel_service.validate_for_save()
                report_path = self.word_service.add_image(
                    item.case_name, item.checkpoint, image_path, item.step_note(),
                    sheet_name=item.sheet_name, operation_id=operation_id,
                )
                self.excel_service.mark_executed([item.row_index], sheet_name=item.sheet_name or None)
        except Exception as exc:
            self._retry_operation_id = operation_id
            message = str(exc)
            if report_path is not None:
                message = f"Word 报告已保存：{report_path}\nExcel 回写失败，请修复问题后重试。\n\n{exc}"
            QMessageBox.critical(self, "保存失败", message)
            self.logger.log(f"[错误] 保存当前用例失败：{message}")
            self.current_saved = False
            self.finish_btn.setText("重试保存")
            self.finish_btn.setEnabled(self.last_image is not None)
            return False
        self._retry_operation_id = None
        self.current_saved = True
        self._image_pending_cleanup = image_path.parent == self.screenshot_service.temp_dir
        self.finish_btn.setText("下一条")
        self.finish_btn.setEnabled(True)
        self.logger.log(f"[完成] 当前用例已自动写入 Word 并回写 Excel：{item.display_title}")
        return True

    def finish_current(self) -> None:
        item = self._current()
        if not item or not self.last_image:
            QMessageBox.information(self, "提示", "请先截图并保存标注。")
            return
        if not self.current_saved:
            if not self._save_current_result(item, self.last_image, operation_id=self._retry_operation_id):
                return
        self._cleanup_current_image()
        self.index += 1
        self._refresh()

    def skip_current(self) -> None:
        item = self._current()
        if item:
            self.logger.log(f"[跳过] {item.display_title}")
        self._cleanup_current_image()
        self.index += 1
        self._refresh()

    def _cleanup_current_image(self) -> None:
        if self._image_pending_cleanup and self.last_image is not None:
            try:
                self.last_image.unlink(missing_ok=True)
            except OSError as exc:
                self.logger.log(f"[警告] 清理临时截图失败：{self.last_image}：{exc}")
            else:
                self._image_pending_cleanup = False
                self.last_image = None

    def reject(self) -> None:
        self._cleanup_current_image()
        if self.last_image is not None and self.last_image.parent == self.screenshot_service.temp_dir:
            try:
                self.last_image.unlink(missing_ok=True)
            except OSError as exc:
                self.logger.log(f"[警告] 清理临时截图失败：{self.last_image}：{exc}")
        super().reject()

    def _finish_all(self) -> None:
        self.progress.setValue(len(self.items))
        self.capture_btn.setEnabled(False)
        self.finish_btn.setEnabled(False)
        self.skip_btn.setEnabled(False)
        QMessageBox.information(self, "完成", "所有待执行用例已处理完毕。")
        self.accept()
