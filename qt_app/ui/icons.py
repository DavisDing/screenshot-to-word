from __future__ import annotations

from PySide6.QtGui import QIcon

from qt_app.services.paths import get_resource_path


def app_icon() -> QIcon:
    """Load the bundled app icon for every top-level window/dialog."""
    icon = QIcon()
    for name in ("icon.ico", "assets/icon.png"):
        path = get_resource_path(name)
        if path.exists():
            icon.addFile(str(path))
    return icon


# Shared 24-point outline icons, rendered by the same SVG plugin as the combo arrows.
_PATHS = {
    "folder": "M2 7V5Q2 4 4 4H9L11 7H20Q22 7 22 9V18Q22 20 20 20H4Q2 20 2 18V7ZM2 10H22",
    "sheet": "M4 3H20V21H4ZM4 9H20M4 15H20M10 9V21",
    "down": "M5 9L12 16L19 9",
    "chevron": "M9 5L16 12L9 19",
    "search": "M17 10A7 7 0 1 1 3 10A7 7 0 1 1 17 10M15 15L21 21",
    "copy": "M8 8H20V21H8ZM4 16V3H15",
    "expand": "M4 10V4H10M14 4H20V10M20 14V20H14M10 20H4V14",
    "collapse": "M4 10H10V4M14 4V10H20M20 14H14V20M10 20V14H4",
    "camera": "M5 7H8L10 4H14L16 7H20Q22 7 22 9V18Q22 20 20 20H4Q2 20 2 18V9Q2 7 5 7ZM16 13A4 4 0 1 0 8 13A4 4 0 1 0 16 13",
    "settings": "M3 6H8M14 6H21M3 17H13M19 17H21M14 6A3 3 0 1 0 8 6A3 3 0 1 0 14 6M19 17A3 3 0 1 0 13 17A3 3 0 1 0 19 17",
    "github": "M7 7L2 12L7 17M17 7L22 12L17 17M14 4L10 20",
    "select": "M5 3L21 13L13 14L10 21Z",
    "arrow": "M4 20L19 5M8 5H19V16",
    "line": "M4 20L20 4",
    "rect": "M3 5H21V19H3Z",
    "ellipse": "M21 12A9 9 0 1 0 3 12A9 9 0 1 0 21 12",
    "text": "M4 8V5H20V8M12 5V20M8 20H16",
    "number": "M21 12A9 9 0 1 0 3 12A9 9 0 1 0 21 12M10 10L12 8V16",
    "pen": "M4 16L16 4Q19 1 22 6L9 19L3 21ZM14 6L19 11",
    "highlighter": "M3 21H21M6 15L16 3L21 8L10 18ZM5 19L7 16",
    "redact": "M3 5H21V19H3ZM7 9H17M7 12H17M7 15H17",
    "pixelate": "M3 3H21V21H3ZM9 3V21M15 3V21M3 9H21M3 15H21",
    "blur": "M12 2Q-3 20 12 22Q27 20 12 2ZM9 15L11 17",
    "crop": "M6 2V18H22M2 6H18V22",
    "more": "M5 12H6M12 12H13M19 12H20",
    "undo": "M8 4L2 10L8 16M3 10H15Q22 10 22 20",
    "redo": "M16 4L22 10L16 16M21 10H9Q2 10 2 20",
    "preview": "M5 2H14L20 8V22H5ZM14 2V8H20M9 12H16M9 16H16",
    "delete": "M3 6H21M9 6V3H15V6M6 6L7 21H17L18 6M10 10V17M14 10V17",
}


def symbol(name, color="#ffffff"):
    from PySide6.QtGui import QPixmap
    path = _PATHS[name]
    svg = (f'<svg xmlns="http://www.w3.org/2000/svg" width="48" height="48" viewBox="0 0 24 24">'
           f'<path d="{path}" fill="none" stroke="{color}" stroke-width="2" '
           'stroke-linejoin="round" stroke-linecap="round"/></svg>')
    pix = QPixmap()
    pix.loadFromData(svg.encode(), "SVG")
    return QIcon(pix)
