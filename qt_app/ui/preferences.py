"""User preferences shared by the launcher, execution panel and editor."""
from __future__ import annotations

from dataclasses import asdict, dataclass, field
import json
import os
from pathlib import Path
from tempfile import NamedTemporaryFile

from PySide6.QtCore import QIODevice, QSaveFile, Qt
from PySide6.QtGui import QColor, QKeySequence

TOOLS = {
    "select": ("选择", "V"), "arrow": ("箭头", "A"), "line": ("直线", "L"),
    "rect": ("矩形", "R"), "ellipse": ("椭圆", "O"), "text": ("文字", "T"),
    "number": ("序号", "N"), "pen": ("画笔", "P"), "highlighter": ("荧光笔", "H"),
    "redact": ("实色遮挡", "M"), "pixelate": ("马赛克", ""), "blur": ("模糊", ""),
    "crop": ("裁剪", "C"), "loupe": ("放大镜", ""), "spotlight": ("聚光灯", ""),
    "bubble": ("气泡", ""), "stamp": ("印章", ""), "picker": ("取色器", ""),
}
ACTIONS = {
    "capture": ("截图并标注", "F8"),
    **TOOLS,
    "delete": ("删除选中标注", "Del"), "undo": ("撤销", "Ctrl+Z"),
    "redo": ("重做", "Ctrl+Shift+Z"), "save": ("保存到报告", "Ctrl+S"),
    "preview": ("报告预览", "Ctrl+P"),
}
DEFAULT_KEYS = {name: spec[1] for name, spec in ACTIONS.items()}
COLORS = ("#ef4444", "#ff9328", "#facc15", "#16b978", "#2563eb", "#a855f7", "#ffffff", "#16181c")
PORTABLE = QKeySequence.SequenceFormat.PortableText


def shortcut_text(value: str) -> str:
    return QKeySequence(value, PORTABLE).toString(QKeySequence.SequenceFormat.NativeText)


def validate_keys(keys: dict[str, str]) -> dict[str, str]:
    seen = {}
    result = {}
    for name, default in DEFAULT_KEYS.items():
        value = keys.get(name, default)
        label = ACTIONS[name][0]
        if not isinstance(value, str):
            raise ValueError(f"{label}的快捷键格式无效")
        if not value:
            result[name] = ""
            continue
        seq = QKeySequence(value, PORTABLE)
        key = seq.toString(PORTABLE)
        if seq.count() != 1 or not key or seq[0].key() in (
            Qt.Key.Key_unknown, Qt.Key.Key_Escape, Qt.Key.Key_Return, Qt.Key.Key_Enter,
            Qt.Key.Key_Tab, Qt.Key.Key_Backtab, Qt.Key.Key_Space,
        ):
            raise ValueError(f"请为「{label}」选择其他按键，保留退出、确认和导航键")
        if key in seen:
            raise ValueError(f"「{label}」与「{seen[key]}」都使用了 {shortcut_text(key)}")
        if name != "capture":  # Different active windows.
            seen[key] = label
        result[name] = key
    return result


@dataclass(frozen=True)
class Style:
    color: str = COLORS[0]
    width: int = 4
    size: int = 24
    opacity: int = 40
    fill: bool = False
    rounded: bool = False
    dashed: bool = False
    double: bool = False
    stamp: str = "✓"

    def validate(self):
        if not isinstance(self.color, str) or not QColor.isValidColorName(self.color):
            raise ValueError("颜色无效")
        for value, low, high in ((self.width, 1, 96), (self.size, 8, 200), (self.opacity, 5, 95)):
            if type(value) is not int or not low <= value <= high:
                raise ValueError("标注样式超出范围")
        if self.stamp not in ("✓", "✕", "!") or any(
            type(v) is not bool for v in (self.fill, self.rounded, self.dashed, self.double)
        ):
            raise ValueError("标注样式无效")


def default_styles():
    return {
        "highlighter": Style(color=COLORS[2], width=18),
        "arrow": Style(width=6), "text": Style(color=COLORS[4]),
        "redact": Style(color=COLORS[-1]), "stamp": Style(color=COLORS[3], size=40),
        "number": Style(size=28), "spotlight": Style(opacity=55),
    }


@dataclass
class Preferences:
    keys: dict[str, str] = field(default_factory=DEFAULT_KEYS.copy)
    styles: dict[str, Style] = field(default_factory=default_styles)
    remember: bool = True
    initial_tool: str = "rect"
    number_start: int = 1
    opacity: int = 96
    input_dir: str = ""
    output_dir: str = ""

    def folders(self, base: Path) -> tuple[Path, Path]:
        return (Path(self.input_dir) if self.input_dir else base / "excel_input",
                Path(self.output_dir) if self.output_dir else base / "word_output")

    def check_folders(self, base: Path) -> None:
        """Check at save/run time so an offline drive never resets preferences on load."""
        source, target = self.folders(base)
        for title, path, custom in (("Excel 输入", source, self.input_dir),
                                    ("Word 输出", target, self.output_dir)):
            if not custom:
                path.mkdir(parents=True, exist_ok=True)
            if not path.is_dir() or not os.access(path, os.R_OK | os.X_OK):
                raise OSError(f"{title}文件夹不存在或无法访问，请在设置中重新选择。\n{path}")
        try:
            with NamedTemporaryFile(dir=target, prefix=".s2w-check-"):
                pass
        except OSError as exc:
            raise OSError(f"Word 输出文件夹不可写，请在设置中重新选择。\n{target}") from exc

    @classmethod
    def load(cls, path: Path) -> Preferences:
        if not path.exists():
            return cls()
        try:
            data = json.loads(path.read_text(encoding="utf-8"))
            styles = default_styles()
            styles.update({k: Style(**v) for k, v in data.get("styles", {}).items() if k in TOOLS})
            data["styles"] = styles if data.get("remember", True) else default_styles()
            prefs = cls(**data)
            prefs.validate()
            return prefs
        except (TypeError, AttributeError, ValueError) as exc:
            raise ValueError(f"设置文件格式有误，已使用默认值。{exc}") from exc

    def validate(self):
        for value in (self.input_dir, self.output_dir):
            if not isinstance(value, str) or "\x00" in value or (value and not Path(value).is_absolute()):
                raise ValueError("请选择有效的文件夹绝对路径")
        self.keys = validate_keys(self.keys)
        if self.initial_tool not in TOOLS or type(self.remember) is not bool:
            raise ValueError("默认工具设置无效")
        if type(self.number_start) is not int or not 1 <= self.number_start <= 9999:
            raise ValueError("起始编号应为 1 至 9999")
        if type(self.opacity) is not int or not 60 <= self.opacity <= 100:
            raise ValueError("悬浮面板不透明度应为 60% 至 100%")
        for style in self.styles.values():
            style.validate()

    def save(self, path: Path):
        self.validate()
        raw = json.dumps(asdict(self), ensure_ascii=False, indent=2).encode("utf-8")
        out = QSaveFile(str(path))
        if not out.open(QIODevice.OpenModeFlag.WriteOnly) or out.write(raw) != len(raw) or not out.commit():
            raise OSError(f"无法保存设置到 {path}。{out.errorString()}")
