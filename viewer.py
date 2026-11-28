"""view-pptx-viewer URI TITLE: a bare SPICE window for a view-pptx VM.

Only the guest's display: no menu, tool or status bar. The window is an ordinary toplevel that
the compositor or window manager sizes freely; spice-vdagent resizes the guest to match. There is
no keyboard or mouse grab, so the desktop's own shortcuts keep working and never reach the guest.
The process exits when the window is closed or the VM goes away; view-pptx then kills QEMU.
"""
import sys

import gi

gi.require_version("Gdk", "3.0")
gi.require_version("Gtk", "3.0")
gi.require_version("SpiceClientGLib", "2.0")
gi.require_version("SpiceClientGtk", "3.0")
from gi.repository import Gdk, GLib, GObject, Gtk, SpiceClientGLib, SpiceClientGtk  # noqa: E402

# SpiceSession.connect() and SpiceChannel.connect() open connections and shadow GObject's
# signal connect, so signal handlers are attached through GObject.Object.connect.
on = GObject.Object.connect

uri, title = sys.argv[1], sys.argv[2]
GLib.set_prgname("view-pptx")  # Wayland app-id / WM_CLASS, for window rules
GLib.set_application_name(title)

win = Gtk.Window(title=title)
win.connect("destroy", lambda *_: Gtk.main_quit())

# F5 toggles fullscreen. The key is swallowed, so the guest never sees it.
fullscreen = False


def on_state(w, event):
    global fullscreen
    fullscreen = bool(event.new_window_state & Gdk.WindowState.FULLSCREEN)


def on_key(w, event):
    if event.keyval == Gdk.KEY_F5:
        if event.type == Gdk.EventType.KEY_PRESS:
            (w.unfullscreen if fullscreen else w.fullscreen)()
        return True  # press and release both stay on the host
    return False


win.connect("window-state-event", on_state)
win.connect("key-press-event", on_key)
win.connect("key-release-event", on_key)

session = SpiceClientGLib.Session(uri=uri, enable_usbredir=False, enable_audio=False)
SpiceClientGtk.GtkSession.get(session).set_property("auto-clipboard", False)
displays = {}


def on_main_event(channel, event):
    if event in (SpiceClientGLib.ChannelEvent.CLOSED, SpiceClientGLib.ChannelEvent.ERROR_CONNECT,
                 SpiceClientGLib.ChannelEvent.ERROR_IO, SpiceClientGLib.ChannelEvent.ERROR_LINK,
                 SpiceClientGLib.ChannelEvent.ERROR_AUTH, SpiceClientGLib.ChannelEvent.ERROR_TLS):
        Gtk.main_quit()


def on_channel_new(session, channel):
    if isinstance(channel, SpiceClientGLib.MainChannel):
        on(channel, "channel-event", on_main_event)
    elif isinstance(channel, SpiceClientGLib.DisplayChannel):
        cid = channel.get_property("channel-id")
        if cid != 0 or cid in displays:
            return
        d = SpiceClientGtk.Display(session=session, channel_id=cid)
        d.set_property("grab-keyboard", False)
        d.set_property("grab-mouse", False)
        d.set_property("resize-guest", True)  # guest follows the window (spice-vdagent)
        d.set_property("scaling", True)       # until it does, scale the picture to fit
        displays[cid] = d
        win.add(d)
        d.show()
        d.grab_focus()


on(session, "channel-new", on_channel_new)
win.show()
if not session.connect():
    sys.exit("view-pptx-viewer: cannot connect to " + uri)
Gtk.main()
