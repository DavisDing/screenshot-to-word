from __future__ import annotations

import os
from pathlib import Path
import sys
from tempfile import NamedTemporaryFile
import time
from typing import Optional


class CaptureCancelled(Exception):
    """The user dismissed the desktop screenshot request."""


def use_portal(platform_name: str) -> bool:
    # An XWayland client can only see X windows, not the whole desktop.
    return sys.platform == "linux" and (
        platform_name.startswith("wayland")
        or (platform_name == "xcb" and os.environ.get("XDG_SESSION_TYPE", "").lower() == "wayland")
    )


class ScreenshotService:
    def __init__(self, temp_dir: Path, logger):
        self.temp_dir = Path(temp_dir)
        self.temp_dir.mkdir(parents=True, exist_ok=True)
        self.logger = logger
        self.cleanup_stale_files()

    def cleanup_stale_files(self, *, max_age_days: int = 7) -> int:
        """Remove only old PNGs directly in the application's managed Temp folder."""
        threshold = time.time() - max_age_days * 24 * 60 * 60
        removed = 0
        for path in self.temp_dir.glob("*.png"):
            try:
                if path.is_file() and path.stat().st_mtime < threshold:
                    path.unlink()
                    removed += 1
            except OSError as exc:
                self.logger.log(f"[警告] 清理过期临时截图失败：{path}：{exc}")
        if removed:
            self.logger.log(f"已清理 {removed} 张过期临时截图")
        return removed

    def capture_fullscreen(self, stem: str = "screenshot") -> Optional[Path]:
        from PySide6.QtGui import QGuiApplication

        screen = QGuiApplication.primaryScreen()
        if screen is None:
            self.logger.log("截图失败：未检测到屏幕")
            return None
        if use_portal(QGuiApplication.platformName()):
            from qt_app.services.portal import capture_desktop
            pixmap = capture_desktop()
        else:
            pixmap = screen.grabWindow(0)
        if pixmap.isNull():
            self.logger.log("截图失败：系统返回空图像，请检查屏幕录制/截图权限")
            return None
        safe_stem = "".join(ch if ch.isalnum() or ch in "-_" else "_" for ch in stem)[:50] or "screenshot"
        # Reserve a unique path across instances and close the handle before Qt opens it on Windows.
        with NamedTemporaryFile(dir=self.temp_dir, prefix=f"{safe_stem}_", suffix=".png", delete=False) as temp:
            path = Path(temp.name)
        saved = False
        try:
            saved = pixmap.save(str(path), "PNG")
            if not saved:
                self.logger.log(f"截图保存失败：{path}")
                return None
        finally:
            if not saved:
                path.unlink(missing_ok=True)
        self.logger.log(f"截图保存：{path}")
        return path
