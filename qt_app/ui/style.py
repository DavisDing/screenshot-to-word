from qt_app.services.paths import get_resource_path

_ARROW_ICON = get_resource_path("assets/chevron-down.svg").as_posix()

APP_QSS = """
QWidget { font-size:14px; color:#1d2026; }
QMainWindow, QDialog, QScrollArea, QWidget#AppRoot, QWidget#SettingsPage { background:#f5f6f8; }
QWidget#Paper { background:white; border-radius:12px; }
QLabel#Mark { background:#0767dc; border-radius:9px; }
QLabel#Brand { font-size:18px; font-weight:600; }
QFrame#Banner {
    background:qlineargradient(x1:0,y1:0,x2:1,y2:0.4,stop:0 #eaf3ff,stop:0.65 #e1edff,stop:1 #dce5ff);
    border-radius:20px;
}
QLabel#HeroTitle { font-size:32px; font-weight:700; color:#15233c; }
QLabel#Subtitle { font-size:15px; color:#46566d; }
QLabel#PageTitle { font-size:23px; font-weight:700; }
QLabel#PanelTitle { font-size:17px; font-weight:600; }
QLabel#MutedLabel, QLabel#PanelKey { color:#606975; }
QLabel#PanelValue { font-size:15px; }
QLabel#Caption { font-size:13px; color:#616b7c; }
QLabel#Error { color:#b51e27; }
QLabel#GroupTitle { color:#535d6d; font-size:13px; font-weight:600; padding:6px 3px 0; }
QLabel#FolderTitle { font-size:15px; font-weight:600; }
QLabel#Document { background:#e8f1ff; border-radius:10px; }
QLabel#Spreadsheet { background:#def6ea; border-radius:10px; }
QLabel#Link { color:#065dcb; }
QFrame#Log, QFrame#Group, QFrame#FloatingCard, QPushButton#FolderLink {
    background:white; border:1px solid #e3e5e9; border-radius:14px;
}
QFrame#Separator { background:#ebedf1; }
QPushButton, QToolButton {
    border:1px solid transparent; border-radius:9px; background:#e6e9ee;
    color:#212632; padding:8px 16px; font-weight:500;
}
QPushButton:hover, QToolButton:hover { background:#dbe1e9; }
QPushButton:pressed, QToolButton:pressed { background:#cbd4df; }
QPushButton#ToolbarButton, QPushButton#IconButton, QPushButton#TextButton {
    background:transparent; padding:7px 10px;
}
QPushButton#IconButton { padding:0; }
QPushButton#LogTitle { padding:4px; background:transparent; font-size:17px; font-weight:600; }
QPushButton#LogTitle:hover { background:#f1f3f6; }
QPushButton#LogTitle:pressed { background:#dfe9f8; }
QPushButton#TextButton { color:#065dcb; }
QPushButton#FolderChoice { background:transparent; padding:0; border-radius:11px; }
QPushButton#FolderLink { padding:0; }
QPushButton#FolderChoice:hover, QPushButton#FolderLink:hover { background:#f8fbff; border-color:#c3d7f4; }
QPushButton#ToolbarButton:hover, QPushButton#IconButton:hover, QPushButton#TextButton:hover { background:#e8ecf1; }
QPushButton#FolderChoice:pressed, QPushButton#FolderLink:pressed, QPushButton#ToolbarButton:pressed,
QPushButton#IconButton:pressed, QPushButton#TextButton:pressed { background:#dfe9f8; }
QPushButton#PrimaryButton { color:white; font-weight:600; background:#0767dc; }
QFrame#Banner QPushButton#PrimaryButton { font-size:16px; border-radius:12px; }
QPushButton#PrimaryButton:hover { background:#035dcc; }
QPushButton#PrimaryButton:pressed { background:#004ba8; }
QPushButton#DangerButton { color:#c42b36; background:transparent; }
QPushButton#DangerButton:hover { background:#ffdfe3; }
QPushButton:disabled, QPushButton#PrimaryButton:disabled { color:#808795; background:#e5e9ef; }
QScrollArea { border:none; }
QScrollArea#Fields, QScrollArea#Fields > QWidget { background:transparent; }
QPushButton#Skip { background:transparent; color:#0866d9; }
QPushButton#Skip:hover { background:#dceaff; }
QDialog#Execution QPushButton#PrimaryButton { padding:10px; border-radius:10px; }
QComboBox, QSpinBox, QLineEdit {
    color:#171c25; background:#f1f3f6; border:1px solid transparent;
    border-radius:8px; padding:5px 10px; min-height:21px; selection-background-color:#1672e8;
}
QComboBox { padding-right:32px; }
QComboBox::drop-down { width:28px; border:none; }
QComboBox::down-arrow { image:url("ARROW_ICON"); width:12px; height:8px; }
QComboBox QAbstractItemView, QMenu {
    color:#202834; background:white; selection-background-color:#1474ed; selection-color:white;
    padding:5px; border:1px solid #d8dfea;
}
QMenu::item { padding:7px 22px; border-radius:7px; }
QMenu::item:selected { background:#1474ed; color:white; }
QToolTip { background:white; color:#202630; border:1px solid #d1d7e2; padding:4px; }
QFrame#Log QTableWidget, QPlainTextEdit {
    border:none; background:white; selection-background-color:#dcecff; selection-color:#123d7a;
}
QFrame#Log QTableWidget::item { padding:0 5px; border:none; }
QFrame#Log QTableWidget::item:hover:!selected { background:#f5f8fc; }
QTabWidget::pane { border:0; }
QTabWidget::tab-bar { alignment:center; }
QTabBar::tab { min-width:90px; padding:7px 15px; border:1px solid transparent; background:#e6e9ee; }
QTabBar::tab:first { border-top-left-radius:9px; border-bottom-left-radius:9px; }
QTabBar::tab:last { border-top-right-radius:9px; border-bottom-right-radius:9px; }
QTabBar::tab:hover { background:#dce2eb; }
QTabBar::tab:selected { background:white; font-weight:600; border:1px solid #dce0e7; border-radius:9px; }
QTabBar::tab:pressed { background:#d2dfef; }
QPushButton#ResetFolders { color:#065dcb; font-size:13px; padding:3px 7px; background:transparent; }
QPushButton#ResetFolders:hover { background:#e8ecf1; }
QPushButton#ResetFolders:pressed { background:#dfe9f8; }
QPushButton#Step { font-size:18px; padding:0; }
QSlider::groove:horizontal { height:5px; border-radius:2px; background:#dfe3e9; }
QSlider::sub-page:horizontal { background:#1672e8; border-radius:2px; }
QSlider::handle:horizontal {
    width:18px; margin:-7px 0; border-radius:9px; background:white; border:1px solid #b8c3cf;
}
QSlider::handle:horizontal:pressed, QSlider::handle:horizontal:focus { border-color:#1672e8; }
QScrollBar:vertical { width:10px; margin:0; background:transparent; }
QScrollBar::handle:vertical { background:#b9c1cd; min-height:30px; border-radius:4px; }
QScrollBar::handle:vertical:hover { background:#969fae; }
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical { height:0; }
QScrollBar::add-page:vertical, QScrollBar::sub-page:vertical { background:none; }
QProgressBar { background:#e6ebf1; border:none; border-radius:2px; }
QProgressBar::chunk { background:#0879ff; border-radius:2px; }
QDialog#Editor, QScrollArea#Workspace, QScrollArea#Workspace > QWidget { background:#202126; }
QLabel#EditorTitle { color:white; font-weight:600; font-size:17px; }
QFrame#Tools { background:#303137; border:1px solid #44464e; border-radius:12px; }
QFrame#Tools QLabel { color:#f8faff; }
QDialog#Editor QToolButton, QDialog#Editor QPushButton {
    color:white; background:#393b44; border-radius:8px; padding:7px 9px;
}
QDialog#Editor QToolButton { background:transparent; padding:6px 7px; }
QDialog#Editor QToolButton:hover, QDialog#Editor QPushButton:hover { background:#575965; }
QDialog#Editor QToolButton:checked, QDialog#Editor QPushButton#PrimaryButton { background:#087aff; }
QDialog#Editor QToolButton:pressed, QDialog#Editor QPushButton#PrimaryButton:pressed { background:#005cc7; }
QDialog#Editor QToolButton::menu-button { border:none; width:15px; }
QDialog#Editor QToolButton::menu-arrow { image:url("ARROW_ICON"); width:10px; height:6px; }
QDialog#Editor QToolButton:disabled { color:#828998; }
QDialog#Editor QSpinBox { padding:4px 7px; background:#2d2f37; color:white; border-color:#5a5d67; }
QDialog#Editor QLineEdit#InlineText { color:#162238; background:white; border:2px solid #087aff; }
QPushButton#LogTitle:focus, QPushButton#ResetFolders:focus, QPushButton#FolderLink:focus, QPushButton#FolderChoice:focus, QPushButton#PrimaryButton:focus,
QPushButton#ToolbarButton:focus, QPushButton#IconButton:focus, QPushButton#TextButton:focus,
QPushButton:focus, QTabBar::tab:selected:focus, QToolButton:focus, QComboBox:focus, QSpinBox:focus, QLineEdit:focus { border:1px solid #4b9eff; }
""".replace("ARROW_ICON", _ARROW_ICON)

# Keep the editor canvas and annotation colours independent of the desktop theme.
DARK_QSS = APP_QSS + """
QWidget { color:#f3f4f8; }
QMainWindow, QDialog, QScrollArea, QWidget#AppRoot, QWidget#SettingsPage { background:#1c1d20; }
QWidget#Paper, QFrame#Log, QFrame#Group, QFrame#FloatingCard, QPushButton#FolderLink {
    background:#292a2f; border-color:#3a3c42;
}
QFrame#Banner {
    background:qlineargradient(x1:0,y1:0,x2:1,y2:0.45,stop:0 #213047,stop:1 #293e65);
}
QLabel#HeroTitle { color:#f6f9ff; }
QLabel#Subtitle { color:#d6e1f2; }
QLabel#Caption, QLabel#PanelKey, QLabel#MutedLabel, QLabel#GroupTitle { color:#b8bfcc; }
QLabel#Link, QPushButton#ResetFolders, QPushButton#TextButton, QPushButton#Skip { color:#78b9ff; }
QLabel#Error, QPushButton#DangerButton { color:#ff858e; }
QFrame#Separator { background:#404147; }
QPushButton, QToolButton { background:#393a41; color:#f5f6fa; }
QPushButton:hover, QToolButton:hover { background:#45474e; }
QPushButton:pressed, QToolButton:pressed { background:#51545e; }
QPushButton#FolderChoice:hover, QPushButton#FolderLink:hover { background:#323641; border-color:#536b89; }
QPushButton#LogTitle:hover, QPushButton#ToolbarButton:hover, QPushButton#IconButton:hover,
QPushButton#TextButton:hover, QPushButton#Skip:hover, QPushButton#ResetFolders:hover { background:#383b44; }
QPushButton#DangerButton:hover { background:#49292e; }
QPushButton#LogTitle:pressed, QPushButton#ToolbarButton:pressed, QPushButton#IconButton:pressed,
QPushButton#TextButton:pressed, QPushButton#ResetFolders:pressed, QPushButton#FolderChoice:pressed,
QPushButton#FolderLink:pressed { background:#41536b; }
QPushButton:disabled, QPushButton#PrimaryButton:disabled { background:#303138; color:#969aa5; }
QComboBox, QSpinBox, QLineEdit { background:#393b42; color:#f7f8fa; }
QComboBox QAbstractItemView, QMenu, QToolTip { color:#f2f3f6; background:#313339; border-color:#494c53; }
QFrame#Log QTableWidget, QPlainTextEdit {
    background:#292a2f; selection-background-color:#304f79; selection-color:white;
}
QFrame#Log QTableWidget::item:hover:!selected { background:#35373e; }
QTabBar::tab, QProgressBar, QSlider::groove:horizontal { background:#34363c; }
QTabBar::tab:hover { background:#44474f; }
QTabBar::tab:selected { background:#52555f; border-color:#626671; }
QScrollBar::handle:vertical { background:#686b75; }
"""
