from qt_app.services.paths import get_resource_path

_ARROW_ICON = get_resource_path("assets/chevron-down.svg").as_posix()

APP_QSS = """
QWidget { font-size: 14px; color: #1c2028; }
QMainWindow, QDialog, QScrollArea { background: #f5f6fa; }
QWidget#AppRoot, QWidget#Paper { background: #fefeff; }
QFrame#Sidebar, QDialog#Execution {
    background: qlineargradient(x1:0,y1:0,x2:0.2,y2:1,stop:0 #e9f1ff,stop:0.55 #e4f4ff,stop:1 #dbe8fa);
}
QLabel#SidebarSection { color:#596d86; font-size:13px; font-weight:600; padding:6px 12px; }
QLabel#HeroTitle { font-size:32px; font-weight:700; }
QLabel#PageTitle { font-size:23px; font-weight:700; }
QLabel#SectionTitle, QLabel#PanelTitle { font-size:17px; font-weight:600; }
QLabel#MutedLabel, QLabel#PanelKey { color:#596574; }
QLabel#PanelValue { font-size:15px; }
QLabel#Error { color:#b51e27; }
QPushButton, QToolButton {
    border:1px solid transparent; border-radius:16px; background:#e5e9f0;
    color:#212632; padding:8px 16px; font-weight:500;
}
QPushButton:hover, QToolButton:hover { background:#d6e1f0; }
QPushButton:pressed, QToolButton:pressed { background:#c2d5ec; }
QPushButton#GhostButton, QPushButton#ActiveNav { text-align:left; padding:11px 12px; border-radius:13px; }
QPushButton#GhostButton { background:transparent; }
QPushButton#GhostButton:hover { background:rgba(0,64,139,22); }
QPushButton#PrimaryButton, QPushButton#ActiveNav {
    color:white; font-weight:600; background:qlineargradient(x1:0,y1:0,x2:0,y2:1,stop:0 #1182ff,stop:1 #0566ef);
}
QWidget#AppRoot QPushButton#PrimaryButton { font-size:17px; border-radius:23px; }
QPushButton#PrimaryButton:hover, QPushButton#ActiveNav:hover { background:#005edd; }
QPushButton#PrimaryButton:pressed, QPushButton#ActiveNav:pressed { background:#004eba; }
QPushButton#DangerButton { color:#c42b36; background:transparent; }
QPushButton#DangerButton:hover { background:#ffdfe3; }
QPushButton:disabled, QPushButton#PrimaryButton:disabled { color:#8894a7; background:#e5e9ef; }
QPushButton#LogToggle {
    background:transparent; text-align:left; padding:16px 0 2px; border-radius:0;
    border-top:1px solid #dbe3ed; font-size:16px; font-weight:600;
}
QTextEdit { border:none; background:transparent; padding:1px; }
QScrollArea { border:none; }
QScrollArea#Fields, QScrollArea#Fields > QWidget, QFrame#FloatingCard { background:transparent; }
QPushButton#Skip { background:transparent; color:#0866d9; }
QPushButton#Skip:hover { background:#dceaff; }
QDialog#Execution QPushButton#PrimaryButton { padding:10px; border-radius:19px; }
QComboBox, QSpinBox, QLineEdit {
    color:#171c25; background:#eef1f6; border:1px solid #dfe6ef;
    border-radius:8px; padding:6px 10px; min-height:21px; selection-background-color:#1672e8;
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
QTabWidget::pane { background:white; border:none; }
QTabBar::tab { padding:9px 18px; background:#e8edf4; }
QTabBar::tab:selected { color:#0762d9; background:white; }
QProgressBar { background:#cddbec; border:none; border-radius:2px; }
QProgressBar::chunk { background:#0879ff; border-radius:2px; }
QDialog#Editor, QScrollArea#Workspace, QScrollArea#Workspace > QWidget { background:#202126; }
QLabel#EditorTitle { color:white; font-weight:600; font-size:17px; }
QFrame#Tools { background:#3e4049; border:1px solid #51545d; border-radius:20px; }
QFrame#Tools QLabel { color:#f8faff; }
QDialog#Editor QToolButton, QDialog#Editor QPushButton {
    color:white; background:#393b44; border-radius:14px; padding:7px 9px;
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
QPushButton:focus, QToolButton:focus, QComboBox:focus, QSpinBox:focus, QLineEdit:focus { border:1px solid #4b9eff; }
""".replace("ARROW_ICON", _ARROW_ICON)
