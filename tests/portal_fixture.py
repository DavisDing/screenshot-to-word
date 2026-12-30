"""Private Linux CI session only. Return the Xvfb test image via the portal protocol."""
import sys

import dbus
import dbus.service
from dbus.mainloop.glib import DBusGMainLoop
from gi.repository import GLib


class Request(dbus.service.Object):
    @dbus.service.signal("org.freedesktop.portal.Request", signature="ua{sv}")
    def Response(self, status, data):
        pass


class Desktop(dbus.service.Object):
    @dbus.service.method("org.freedesktop.portal.Screenshot", in_signature="sa{sv}", out_signature="o",
                         sender_keyword="sender")
    def Screenshot(self, parent_window, options, sender):
        client = sender.lstrip(":").replace(".", "_")
        handle = f"/org/freedesktop/portal/desktop/request/{client}/{options['handle_token']}"
        self.request = Request(self.connection, handle)
        GLib.idle_add(self.request.Response, 0, {"uri": sys.argv[1]})
        return dbus.ObjectPath(handle)


if __name__ == "__main__":
    DBusGMainLoop(set_as_default=True)
    bus = dbus.SessionBus()
    name = dbus.service.BusName("org.freedesktop.portal.Desktop", bus=bus, do_not_queue=True)
    desktop = Desktop(bus, "/org/freedesktop/portal/desktop")
    print("ready", flush=True)
    GLib.MainLoop().run()
