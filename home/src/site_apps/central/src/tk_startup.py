"""Start a Central Tk window, tolerating a transient Tcl script lookup failure."""
import logging
from pathlib import Path
import re
import tkinter as tk
from time import sleep


def create_root():
    try:
        return tk.Tk()
    except tk.TclError as error:
        message = str(error)
        match = re.search(r'''couldn't read file "([^"]+\.tcl)": (?:no such file or directory|No error)''', message)
        if not (message.startswith(("Can't find a usable tk.tcl", "Can't find a usable init.tcl")) and match
                and Path(match[1]).is_file()):
            raise
        logging.getLogger(__name__).warning("Retrying Tk initialization after lookup failure: %s", match[1])
    sleep(0.1)
    return tk.Tk()
