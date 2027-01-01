"""Tk display stays on the main thread while a worker writes the output."""
import os
from queue import Empty, Queue
from threading import Thread
from time import monotonic
import tkinter as tk
from tkinter import messagebox, ttk

from site_apps.central.src.services.report_output import error_detail, publish


def export_with_progress(parent, title, path, writer, *, pdf=False, show_folder=False):
    owner = parent.winfo_toplevel()
    previous = owner.grab_current()
    win = tk.Toplevel(owner)
    win.title(title)
    win.transient(owner)
    win.resizable(False, False)
    win.protocol('WM_DELETE_WINDOW', lambda: None)
    frame = ttk.Frame(win, padding=18)
    frame.pack(fill='both', expand=True)
    ttk.Label(frame, text=title, font=('맑은 고딕', 12, 'bold')).pack(anchor='w')
    ttk.Label(frame, text=os.path.basename(path), wraplength=420).pack(anchor='w', pady=6)
    bar = ttk.Progressbar(frame, mode='indeterminate', length=420)
    bar.pack(fill='x', pady=6)
    label = ttk.Label(frame, text='출력 준비 중')
    label.pack(anchor='w')
    win.grab_set()
    bar.start(15)
    messages = Queue()
    started = monotonic()
    stage = '출력 준비'

    def worker():
        try:
            messages.put(('stage', '엑셀 작성'))
            publish(path, writer, lambda value: messages.put(('stage', value)), pdf=pdf)
        except Exception as exc:
            messages.put(('error', exc))
        else:
            messages.put(('done', None))

    def poll():
        nonlocal stage
        while True:
            try:
                kind, value = messages.get_nowait()
            except Empty:
                label.configure(text=f'{stage} 중  ·  {int(monotonic()-started)}초 경과')
                win.after(100, poll)
                return
            if kind == 'stage':
                stage = value
                continue
            bar.stop()
            win.destroy()
            if previous is not None and previous.winfo_exists():
                previous.grab_set()
            if kind == 'error':
                messagebox.showerror(title + ' 실패', error_detail(value, stage, path), parent=owner)
            else:
                messagebox.showinfo(title + ' 완료', f'파일을 저장했습니다.\n{path}', parent=owner)
                if show_folder:
                    try:
                        os.startfile(os.path.dirname(path))
                    except OSError as exc:
                        messagebox.showwarning('폴더 열기', f'저장은 완료했지만 폴더를 열지 못했습니다.\n{exc}', parent=owner)
            return

    try:
        Thread(target=worker, name='central-export', daemon=False).start()
    except RuntimeError as exc:
        messages.put(('error', exc))
    win.after(50, poll)
    return win
