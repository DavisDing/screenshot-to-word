from __future__ import annotations

from pathlib import Path
from typing import Any, Optional
import html

from PySide6.QtCore import QTimer, Qt, QUrl
from PySide6.QtGui import QDesktopServices, QPixmap
from PySide6.QtWidgets import (
    QDialog,
    QFileDialog,
    QFrame,
    QMenu,
    QHBoxLayout,
    QLabel,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)

from qt_app.services.logger import AppLogger
from qt_app.services.paths import ensure_app_dirs, get_temp_dir, get_resource_path
from qt_app.ui.icons import app_icon, symbol
from qt_app.ui.preferences import Preferences
from qt_app.ui.settings_dialog import SettingsDialog
from qt_app.version import VERSION_LABEL

GITHUB_URL = "https://github.com/DavisDing/screenshot-to-word"


class MainWindow(QMainWindow):
    def __init__(self, base_path: Path, logger: AppLogger):
        super().__init__()
        self.base_path = Path(base_path)
        ensure_app_dirs(self.base_path)
        self.logger = logger
        self.excel_service: Optional[Any] = None
        self.screenshot_service: Optional[Any] = None
        self.word_service: Optional[Any] = None
        self.control_panel: Optional[Any] = None
        icon = app_icon()
        if not icon.isNull():
            self.setWindowIcon(icon)
        self.setWindowTitle(f"Screenshot To Word {VERSION_LABEL}")
        self.settings_path = self.base_path / "settings.json"
        self.resize(1100, 720)
        self.setMinimumSize(860, 560)
        self._build_ui()
        self.logger.set_sink(self._append_log)
        try:
            self.prefs = Preferences.load(self.settings_path)
        except (ValueError, OSError) as exc:
            self.prefs = Preferences()
            self.logger.log(f"[错误] 读取设置失败，已使用默认值。{exc}")
        self.logger.log(f"[启动] 已就绪 · {VERSION_LABEL}")

    def _build_ui(self) -> None:
        root = QWidget()
        root.setObjectName("AppRoot")
        self.setCentralWidget(root)
        main = QHBoxLayout(root)
        main.setContentsMargins(0, 0, 0, 0)
        main.setSpacing(0)

        sidebar = QFrame()
        sidebar.setObjectName("Sidebar")
        sidebar.setFixedWidth(232)
        side = QVBoxLayout(sidebar)
        side.setContentsMargins(14, 26, 14, 18)
        side.setSpacing(8)

        def section(name):
            label = QLabel(name)
            label.setObjectName("SidebarSection")
            side.addWidget(label)

        def navigation(name, icon, callback, active=False):
            button = QPushButton(symbol(icon, "#ffffff" if active else "#136dea"), "  " + name)
            button.setObjectName("ActiveNav" if active else "GhostButton")
            button.clicked.connect(callback)
            side.addWidget(button)
            return button

        section("工作区")
        navigation("开始执行", "camera", self.select_and_run, True)
        side.addSpacing(18)
        section("文件夹")
        for name, folder in (("Excel 输入", "excel_input"), ("Word 输出", "word_output")):
            path = self.base_path / folder
            btn = navigation(name, "folder", lambda checked=False, target=path: self.open_dir(target))
            btn.setToolTip(str(path))
        side.addStretch()
        navigation("GitHub", "github", lambda: QDesktopServices.openUrl(QUrl(GITHUB_URL)))
        self.settings_btn = QPushButton(symbol("settings", "#136dea"), "  设置")
        self.settings_btn.setObjectName("GhostButton")
        menu = QMenu(self.settings_btn)
        menu.addAction("执行与标注…", self.open_settings)
        menu.addAction("快捷键…", lambda: self.open_settings(True))
        self.settings_btn.setMenu(menu)
        side.addWidget(self.settings_btn)
        section(VERSION_LABEL)
        main.addWidget(sidebar)

        content = QVBoxLayout()
        content.setContentsMargins(38, 22, 38, 22)
        content.setSpacing(10)
        main.addLayout(content, stretch=1)
        title = QLabel("Screenshot To Word")
        title.setObjectName("SectionTitle")
        content.addWidget(title)
        content.addStretch(1)
        center = Qt.AlignmentFlag.AlignHCenter
        hero = QLabel()
        hero.setPixmap(QPixmap(str(get_resource_path("assets/hero.png"))).scaledToHeight(
            176, Qt.TransformationMode.SmoothTransformation))
        content.addWidget(hero, alignment=center)
        heading = QLabel("生成测试截图报告")
        heading.setObjectName("HeroTitle")
        content.addWidget(heading, alignment=center)
        description = QLabel("逐步截图并标注，自动写入 Word 并更新 Excel 执行状态。")
        description.setObjectName("MutedLabel")
        content.addWidget(description, alignment=center)
        content.addSpacing(12)
        self.start_btn = QPushButton(symbol("folder"), "选择 Excel")
        self.start_btn.setObjectName("PrimaryButton")
        self.start_btn.setFixedSize(196, 48)
        self.start_btn.clicked.connect(self.select_and_run)
        content.addWidget(self.start_btn, alignment=center)
        formats = QLabel("支持 .xlsx 和 .xlsm")
        formats.setObjectName("MutedLabel")
        content.addWidget(formats, alignment=center)
        content.addStretch(2)
        log_toggle = QPushButton("运行日志   ⌄")
        log_toggle.setObjectName("LogToggle")
        log_toggle.setCheckable(True)
        log_toggle.setChecked(True)
        content.addWidget(log_toggle)
        self.log_view = QTextEdit()
        self.log_view.setReadOnly(True)
        self.log_view.setMinimumHeight(80)
        self.log_view.setMaximumHeight(142)
        content.addWidget(self.log_view, 1)
        log_toggle.toggled.connect(self.log_view.setVisible)
        log_toggle.toggled.connect(lambda on: log_toggle.setText("运行日志   ⌄" if on else "运行日志   ›"))

    def open_settings(self, shortcuts=False):
        dialog = SettingsDialog(self.prefs, self.settings_path, self, shortcuts)
        if dialog.exec() == QDialog.DialogCode.Accepted:
            self.prefs = dialog.prefs
            self.logger.log("[设置] 已更新偏好设置")
        dialog.deleteLater()

    def _append_log(self, line: str) -> None:
        color = self._log_color(line)
        safe = html.escape(line)
        self.log_view.append(f'<div style="margin:2px 0; color:{color};">{safe}</div>')

    def _log_color(self, line: str) -> str:
        if any(k in line for k in ("失败", "异常", "错误", "[错误]")):
            return "#dc2626"
        if any(k in line for k in ("截图", "标注", "Excel", "Word", "完成", "保存")):
            return "#1e40af"
        return "#475569"

    def _ensure_runtime_services(self) -> None:
        """Lazy-load heavy runtime dependencies after the first user action.

        openpyxl/python-docx/PySide screenshot modules noticeably slow down frozen app startup;
        delaying them keeps the main window responsive sooner.
        """
        if self.excel_service is not None:
            return
        self.start_btn.setEnabled(False)
        self.start_btn.setText("正在准备...")
        try:
            from qt_app.services.excel_service import ExcelService
            from qt_app.services.screenshot_service import ScreenshotService
            from qt_app.services.word_service import WordService

            self.excel_service = ExcelService(self.logger)
            self.screenshot_service = ScreenshotService(get_temp_dir(self.base_path), self.logger)
            self.word_service = WordService(self.base_path / "word_output", self.logger)
        finally:
            self.start_btn.setEnabled(True)
            self.start_btn.setText("选择 Excel")

    def select_and_run(self) -> None:
        try:
            self._ensure_runtime_services()
        except Exception as exc:
            QMessageBox.critical(self, "启动执行失败", f"准备运行环境失败：{exc}")
            self.logger.log(f"[错误] 准备运行环境失败：{exc}")
            return
        assert self.excel_service is not None
        assert self.screenshot_service is not None
        assert self.word_service is not None
        excel_dir = self.base_path / "excel_input"
        file_name, _ = QFileDialog.getOpenFileName(
            self,
            "选择 Excel 用例文件",
            str(excel_dir),
            "Excel 文件 (*.xlsx *.xlsm);;所有文件 (*.*)",
        )
        if not file_name:
            self.logger.log("用户取消选择 Excel")
            return
        try:
            previews = self.excel_service.preview_all(Path(file_name))
        except Exception as exc:
            QMessageBox.critical(self, "读取失败", f"读取 Excel 失败：{exc}")
            self.logger.log(f"[错误] 读取 Excel 失败：{exc}")
            return

        from qt_app.ui.excel_mapping_dialog import ExcelMappingDialog

        mappings = {}
        for preview in previews:
            dialog = ExcelMappingDialog(preview, self)
            try:
                if dialog.exec() != QDialog.DialogCode.Accepted:
                    self.logger.log("用户取消 Excel 列映射")
                    return
                mappings[preview.sheet_name] = dialog.mapping()
            finally:
                dialog.deleteLater()
        try:
            items = self.excel_service.load_all(Path(file_name), mappings)
        except Exception as exc:
            QMessageBox.critical(self, "加载失败", str(exc))
            self.logger.log(f"[错误] 加载 Excel 失败：{exc}")
            return
        if not items:
            QMessageBox.information(self, "无需执行", "所有用例均已执行，或 Excel 中没有待执行数据。")
            self.logger.log("[完成] 没有待执行用例")
            return

        from PySide6.QtWidgets import QApplication
        from qt_app.ui.control_window import ControlWindow

        # 执行期间会出现“主窗口隐藏 + 标注窗口刚关闭”的瞬间；禁止 Qt 因最后窗口关闭而退出。
        app = QApplication.instance()
        if app is not None:
            app.setQuitOnLastWindowClosed(False)

        # 执行期间主窗口保持隐藏，避免在截图时进入画面；测试结束后再恢复。
        self.hide()
        self.control_panel = ControlWindow(
            items,
            self.excel_service,
            self.screenshot_service,
            self.word_service,
            self.logger,
            parent=None,
            owner_window=self,
            prefs=self.prefs, settings_path=self.settings_path,
        )
        self.control_panel.finished.connect(self._restore_after_control_panel)
        self.control_panel.show()

    def _restore_after_control_panel(self, *_args) -> None:
        from PySide6.QtWidgets import QApplication

        self.control_panel = None
        self.setWindowOpacity(1.0)
        self.show()
        self.raise_()
        self.activateWindow()
        app = QApplication.instance()
        if app is not None:
            QTimer.singleShot(0, lambda: app.setQuitOnLastWindowClosed(True))

    def open_dir(self, path: Path) -> None:
        path.mkdir(parents=True, exist_ok=True)
        QDesktopServices.openUrl(QUrl.fromLocalFile(str(path)))
