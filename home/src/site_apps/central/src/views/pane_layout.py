"""Persist a user-dragged two-pane divider in the active profile's tab config."""
import tkinter as tk
from tkinter import ttk


def remember_divider(app, pane, key, *, vertical, default=None):
    classic = not isinstance(pane, ttk.Panedwindow)
    axis = 1 if vertical else 0
    size = pane.winfo_height if vertical else pane.winfo_width
    pressed = None

    def position():
        return pane.sash_coord(0)[axis] if classic else pane.sashpos(0)

    def ready():
        return pane.winfo_ismapped() and size() > 1 and len(pane.panes()) == 2

    def restore():
        if not ready():
            return
        ratio = getattr(app, "tab_config", {}).get(key)
        if type(ratio) in (int, float) and 0 < ratio < 1:
            target = round(size() * ratio)
        elif default is not None:
            target = default(size())
        else:
            return
        if 0 < target < size():
            if classic:
                coords = list(pane.sash_coord(0))
                coords[axis] = target
                pane.sash_place(0, *coords)
            else:
                pane.sashpos(0, target)

    def press(event):
        nonlocal pressed
        pressed = None
        if ready() and str(pane.identify(event.x, event.y)) not in ("", "None", "()"):
            pressed = position()

    def release(_event):
        nonlocal pressed
        if pressed is not None:
            start, pressed = pressed, None
            pane.after_idle(save_drag, start)

    def save_drag(start):
        if not ready():
            return
        current = position()
        if current != start and 0 < current < size():
            if not isinstance(getattr(app, "tab_config", None), dict):
                app.tab_config = {}
            app.tab_config[key] = current / size()
            app.save_tab_config(force=True)

    def restore_when_mapped(_event=None):
        pane.after_idle(restore)

    pane.bind("<Map>", restore_when_mapped, add="+")
    pane.bind("<ButtonPress-1>", press, add="+")
    pane.bind("<ButtonRelease-1>", release, add="+")
    if pane.winfo_ismapped():
        restore_when_mapped()
