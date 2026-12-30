"""Wayland capture through the user's desktop screenshot permission dialog."""
from uuid import uuid4

from PySide6.QtCore import QEventLoop, QObject, SLOT, Slot, QTimer, QUrl
from PySide6.QtDBus import QDBus, QDBusConnection, QDBusMessage
from PySide6.QtGui import QPixmap

from qt_app.services.screenshot_service import CaptureCancelled

_SERVICE = "org.freedesktop.portal.Desktop"
_DESKTOP = "/org/freedesktop/portal/desktop"
_REQUEST = "org.freedesktop.portal.Request"
_UNAVAILABLE = "系统截图服务不可用，请检查桌面截图权限和 xdg-desktop-portal，或使用 X11 会话。"


class _Response(QObject):
    def __init__(self):
        super().__init__()
        self.loop = QEventLoop(self)
        self.result = None

    @Slot("uint", "QVariantMap")
    def received(self, status, data):
        self.result = status, data
        self.loop.quit()


def _request(bus, timeout_ms=90000):
    if not bus.isConnected():
        raise RuntimeError(_UNAVAILABLE)
    token = "s2w_" + uuid4().hex
    sender = bus.baseService().lstrip(":").replace(".", "_")
    handle = f"{_DESKTOP}/request/{sender}/{token}"
    receiver = _Response()
    slot = SLOT("received(uint,QVariantMap)")

    def subscription(path):
        return _SERVICE, path, _REQUEST, "Response", receiver, slot

    # Subscribe before the call so an immediate response cannot be missed.
    if not bus.connect(*subscription(handle)):
        raise RuntimeError(_UNAVAILABLE)
    try:
        message = QDBusMessage.createMethodCall(_SERVICE, _DESKTOP, "org.freedesktop.portal.Screenshot", "Screenshot")
        message.setArguments(["", {"handle_token": token, "interactive": False}])
        reply = bus.call(message, QDBus.CallMode.BlockWithGui, 10000)
        if reply.type() != QDBusMessage.MessageType.ReplyMessage or reply.signature() != "o":
            raise RuntimeError(_UNAVAILABLE)
        actual = reply.arguments()[0].path()
        if actual != handle:
            bus.disconnect(*subscription(handle))
            handle = actual
            if not bus.connect(*subscription(handle)):
                raise RuntimeError(_UNAVAILABLE)
        if receiver.result is None:
            timer = QTimer(receiver)
            timer.setSingleShot(True)
            timer.timeout.connect(receiver.loop.quit)
            timer.start(timeout_ms)
            receiver.loop.exec()
            timer.stop()
        if receiver.result is None:
            bus.send(QDBusMessage.createMethodCall(_SERVICE, handle, _REQUEST, "Close"))
            raise RuntimeError("等待系统截图授权超时，请重试。")
        return receiver.result
    finally:
        bus.disconnect(*subscription(handle))


def capture_desktop() -> QPixmap:
    status, data = _request(QDBusConnection.sessionBus())
    if status == 1:
        raise CaptureCancelled
    if status != 0:
        raise RuntimeError(_UNAVAILABLE)
    uri = QUrl(data.get("uri", ""))
    if not uri.isLocalFile() or uri.host() or not uri.path().startswith("/"):
        raise RuntimeError("系统未返回本地截图。")
    # Only read the portal's file. Annotation and cleanup operate on our own copy.
    image = QPixmap(uri.toLocalFile(), "PNG")
    if image.isNull():
        raise RuntimeError("无法读取系统返回的截图。")
    return image
