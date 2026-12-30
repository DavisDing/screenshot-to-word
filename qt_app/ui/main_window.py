from __future__ import annotations

from pathlib import Path
import sys
from typing import Any, Optional

from PySide6.QtCore import QTimer, Qt, QUrl
from PySide6.QtGui import QAction, QDesktopServices, QKeySequence, QPixmap
from PySide6.QtWidgets import (
    QApplication,
    QDialog,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from qt_app.services.logger import AppLogger
from qt_app.services.paths import ensure_app_dirs, get_temp_dir, get_resource_path
from qt_app.ui.folder_button import FolderButton
from qt_app.ui.log_view import LogView
from qt_app.ui.icons import app_icon, symbol
from qt_app.ui.preferences import Preferences
from qt_app.ui.settings_dialog import SettingsDialog
from qt_app.ui.style import APP_QSS, DARK_QSS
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
        available = self.screen().availableGeometry()
        self.resize(min(1000, available.width() - 48), min(704, available.height() - 72))
        self.setMinimumSize(780, 560)
        self._build_ui()
        self.logger.set_sink(self.log_view.received.emit)
        try:
            self.prefs = Preferences.load(self.settings_path)
        except (ValueError, OSError) as exc:
            self.prefs = Preferences()
            self.logger.log(f"[错误] 读取设置失败，已使用默认值。{exc}")
        self._refresh_folders()
        self.logger.log(f"[启动] 已就绪 · {VERSION_LABEL}")

    def _build_ui(self) -> None:
        root = QWidget()
        root.setObjectName("AppRoot")
        self.setCentralWidget(root)
        main = QVBoxLayout(root)
        main.setContentsMargins(28, 16, 28, 24)
        main.setSpacing(16)
        header = QHBoxLayout()
        header.setSpacing(10)
        logo = QLabel()
        logo.setObjectName("Mark")
        logo.setFixedSize(32, 32)
        logo.setAlignment(Qt.AlignmentFlag.AlignCenter)
        logo.setPixmap(symbol("camera").pixmap(20, 20))
        header.addWidget(logo)
        title = QLabel("Screenshot To Word")
        title.setObjectName("Brand")
        header.addWidget(title)
        version = QLabel(VERSION_LABEL)
        version.setObjectName("Caption")
        header.addWidget(version)
        header.addStretch()
        self.github_btn = github = QPushButton(symbol("github", "#4c5564"), " GitHub")
        github.setObjectName("ToolbarButton")
        github.clicked.connect(lambda: QDesktopServices.openUrl(QUrl(GITHUB_URL)))
        header.addWidget(github)
        self.settings_btn = QPushButton(symbol("settings", "#303846"), " 设置")
        self.settings_btn.setObjectName("ToolbarButton")
        self.settings_btn.clicked.connect(self.open_settings)
        header.addWidget(self.settings_btn)
        if sys.platform == "darwin":
            # Let Cocoa place Settings in the application menu. Qt maps Ctrl to Command.
            settings = QAction("设置…", self)
            settings.setMenuRole(QAction.MenuRole.PreferencesRole)
            settings.setShortcut(QKeySequence("Ctrl+,"))
            settings.triggered.connect(self.open_settings)
            if QApplication.platformName() == "cocoa":
                self.menuBar().addMenu("应用").addAction(settings)
            else:
                self.addAction(settings)
            self.settings_btn.setToolTip("设置  ⌘,")
        main.addLayout(header)

        self.workspace = QWidget()
        work = QVBoxLayout(self.workspace)
        work.setContentsMargins(0, 0, 0, 0)
        work.setSpacing(16)
        banner = QFrame()
        banner.setObjectName("Banner")
        hero = QHBoxLayout(banner)
        hero.setContentsMargins(34, 18, 34, 18)
        content = QVBoxLayout()
        content.setSpacing(10)
        content.addStretch()
        heading = QLabel("生成测试截图报告")
        heading.setObjectName("HeroTitle")
        content.addWidget(heading)
        description = QLabel("逐项截图并标注，自动生成 Word 报告并回写 Excel。")
        description.setObjectName("Subtitle")
        description.setWordWrap(True)
        content.addWidget(description)
        content.addSpacing(10)
        actions = QHBoxLayout()
        actions.setSpacing(14)
        self.start_btn = QPushButton(symbol("folder"), " 选择 Excel")
        self.start_btn.setObjectName("PrimaryButton")
        self.start_btn.setFixedSize(158, 44)
        self.start_btn.clicked.connect(self.select_and_run)
        actions.addWidget(self.start_btn)
        formats = QLabel("支持 .xlsx 和 .xlsm")
        formats.setObjectName("Caption")
        actions.addWidget(formats)
        actions.addStretch()
        content.addLayout(actions)
        content.addStretch()
        hero.addLayout(content, 1)
        art = QLabel()
        pixmap = QPixmap(str(get_resource_path("assets/hero.png"))).scaledToHeight(
            368, Qt.TransformationMode.SmoothTransformation)
        pixmap.setDevicePixelRatio(2)
        art.setPixmap(pixmap)
        hero.addWidget(art)
        work.addWidget(banner)

        shortcuts = QHBoxLayout()
        shortcuts.setSpacing(16)
        self.input_btn = FolderButton()
        self.output_btn = FolderButton(output=True)
        for button in (self.input_btn, self.output_btn):
            button.clicked.connect(lambda checked=False, link=button: self.open_dir(link.path))
            shortcuts.addWidget(button, 1)
        work.addLayout(shortcuts)
        main.addWidget(self.workspace)
        self.log_view = LogView()
        self.log_view.open_folder.connect(lambda: self.open_dir(self.logger.log_file.parent))
        self.log_view.expanded.connect(self.workspace.setHidden)
        main.addWidget(self.log_view, 1)
        self.start_btn.setFocus()

    def apply_appearance(self, scheme):
        dark = scheme == Qt.ColorScheme.Dark
        QApplication.instance().setStyleSheet(DARK_QSS if dark else APP_QSS)
        ink = "#d5d9e3" if dark else "#303846"
        self.settings_btn.setIcon(symbol("settings", ink))
        self.github_btn.setIcon(symbol("github", ink))
        self.log_view.set_dark(dark)

    def _refresh_folders(self):
        source, target = self.prefs.folders(self.base_path)
        self.input_btn.set_path(source)
        self.output_btn.set_path(target)
        if self.word_service is not None:
            self.word_service.output_dir = target

    def open_settings(self):
        if self.control_panel is not None:
            return
        dialog = SettingsDialog(self.prefs, self.settings_path, self)
        if sys.platform == "darwin":
            dialog.setWindowModality(Qt.WindowModality.WindowModal)
        if dialog.exec() == QDialog.DialogCode.Accepted:
            self.prefs = dialog.prefs
            self._refresh_folders()
            self.logger.log("[设置] 已更新偏好设置")
        dialog.deleteLater()

    def _ensure_runtime_services(self) -> None:
        """Lazy-load heavy runtime dependencies after the first user action.

        openpyxl/python-docx/PySide screenshot modules noticeably slow down frozen app startup;
        delaying them keeps the main window responsive sooner.
        """
        self.prefs.check_folders(self.base_path)
        if self.excel_service is not None:
            return
        self.start_btn.setEnabled(False)
        self.start_btn.setText("正在准备...")
        try:
            from qt_app.services.excel_service import ExcelService
            from qt_app.services.screenshot_service import ScreenshotService
            from qt_app.services.word_service import WordService

            _, output_dir = self.prefs.folders(self.base_path)
            screenshots = ScreenshotService(get_temp_dir(self.base_path), self.logger)
            reports = WordService(output_dir, self.logger)
            self.excel_service = ExcelService(self.logger)
            self.screenshot_service = screenshots
            self.word_service = reports
        finally:
            self.start_btn.setEnabled(True)
            self.start_btn.setText(" 选择 Excel")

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
        excel_dir, _ = self.prefs.folders(self.base_path)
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

        self.control_panel = None
        self.setWindowOpacity(1.0)
        self.show()
        self.raise_()
        self.activateWindow()
        app = QApplication.instance()
        if app is not None:
            QTimer.singleShot(0, lambda: app.setQuitOnLastWindowClosed(True))

    def open_dir(self, path: Path) -> None:
        if not path.is_dir() or not QDesktopServices.openUrl(QUrl.fromLocalFile(str(path))):
            self.logger.log(f"[错误] 无法打开文件夹：{path}")
            QMessageBox.warning(self, "无法打开文件夹", f"请检查文件夹是否存在且可以访问。\n{path}")
