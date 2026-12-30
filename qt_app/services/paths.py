from __future__ import annotations

import os
import sys
from pathlib import Path

APP_DIRECTORY = "Screenshot To Word"


def _is_frozen_macos() -> bool:
    return sys.platform == "darwin" and getattr(sys, "frozen", False)


def _linux_directory(variable: str, default: str) -> Path:
    root = Path(os.environ.get(variable, ""))
    return (root if root.is_absolute() else Path.home() / default) / "screenshot-to-word"


def get_base_path() -> Path:
    """Installed applications can live in read-only system directories."""
    if sys.platform == "linux":
        return _linux_directory("XDG_DATA_HOME", ".local/share")
    if _is_frozen_macos():
        return Path.home() / "Documents" / APP_DIRECTORY
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parents[2]


def get_log_dir(base_path: Path) -> Path:
    if sys.platform == "linux" and base_path == get_base_path():
        return _linux_directory("XDG_STATE_HOME", ".local/state") / "logs"
    if _is_frozen_macos():
        return Path.home() / "Library" / "Logs" / APP_DIRECTORY
    return Path(base_path) / "logs"


def get_temp_dir(base_path: Path) -> Path:
    if sys.platform == "linux" and base_path == get_base_path():
        return _linux_directory("XDG_CACHE_HOME", ".cache") / "Temp"
    if _is_frozen_macos():
        return Path.home() / "Library" / "Caches" / APP_DIRECTORY / "Temp"
    return Path(base_path) / "Temp"


def ensure_app_dirs(base_path: Path) -> None:
    for path in (
        Path(base_path) / "excel_input",
        Path(base_path) / "word_output",
        get_log_dir(base_path),
        get_temp_dir(base_path),
    ):
        path.mkdir(mode=0o700, parents=True, exist_ok=True)


def get_resource_path(relative_path: str) -> Path:
    """Return a bundled resource path in source and PyInstaller builds."""
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        return Path(sys._MEIPASS) / relative_path
    return Path(__file__).resolve().parents[2] / relative_path
