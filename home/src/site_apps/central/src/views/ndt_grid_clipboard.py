"""Rectangular selection and Excel-compatible clipboard for the SMB grid."""
import csv
import io
import tkinter as tk
from tkinter import messagebox


class NDTGridClipboard:
    def __init__(self, tab):
        self.tab = tab
        self.tree = tab.ndt_tree
        self.anchor = self.end = None
        self.drag_start = None
        self.dragging = False
        self.outline = [tk.Frame(self.tree, bg="#2563eb", takefocus=False) for _ in range(4)]
        self.tree.bind("<B1-Motion>", self.drag, add="+")
        self.tree.bind("<Configure>", lambda _e: self.clear_outline(), add="+")
        for widget in (self.tree, tab._cell_entry, tab._cell_combo):
            for key, command in (("c", self.copy), ("v", self.paste), ("d", self.fill_down)):
                widget.bind(f"<Control-{key}>", command, add="+")
                widget.bind(f"<Control-{key.upper()}>", command, add="+")

    def start(self, row, col, event):
        self.tab._hide_active_cell_editor()
        self.anchor = self.end = (row, col)
        self.drag_start = (event.x, event.y)
        self.dragging = False
        self.clear_outline()
        self.tree.focus_set()

    def clear_outline(self):
        for line in self.outline:
            line.place_forget()

    def reset(self):
        self.anchor = self.end = self.drag_start = None
        self.dragging = False
        self.clear_outline()

    def select_context_cell(self, row, col):
        if self.dragging and self.anchor is not None:
            r0, c0, r1, c1 = self.bounds()
            if r0 <= row <= r1 and c0 <= col <= c1:
                return
        self.reset()
        self.anchor = self.end = (row, col)

    def drag(self, event):
        if self.drag_start is None:
            return
        if not self.dragging and max(abs(event.x - self.drag_start[0]), abs(event.y - self.drag_start[1])) < 4:
            return
        iid = self.tree.identify_row(event.y)
        col_id = self.tree.identify_column(event.x)
        if not iid or not col_id:
            return
        row = int(iid.split("_", 1)[1]) - 1
        col = max(0, int(col_id[1:]) - 2)
        self.end = (row, col)
        self.dragging = True
        self.draw()
        return "break"

    def release(self):
        if self.drag_start is None:
            return
        self.drag_start = None
        if not self.dragging:
            row, col = self.anchor
            self.tab._open_cell_editor(row, self.tab.ndt_cols[col])
        else:
            self.tree.after_idle(self.tree.focus_set)
        return "break"

    def bounds(self):
        r0, c0 = self.anchor
        r1, c1 = self.end
        return min(r0, r1), min(c0, c1), max(r0, r1), max(c0, c1)

    def draw(self):
        self.clear_outline()
        r0, c0, r1, c1 = self.bounds()
        first = self.tree.bbox(self.tab.ndt_grid_entries[r0]._iid, f"#{c0 + 2}")
        last = self.tree.bbox(self.tab.ndt_grid_entries[r1]._iid, f"#{c1 + 2}")
        if not first or not last:
            return
        x, y, _, _ = first
        right, bottom = last[0] + last[2], last[1] + last[3]
        for line, box in zip(self.outline, (
            (x, y, right - x, 2), (x, bottom - 2, right - x, 2),
            (x, y, 2, bottom - y), (right - 2, y, 2, bottom - y),
        )):
            line.place(x=box[0], y=box[1], width=box[2], height=box[3])
            line.lift()

    def _origin(self):
        editor = self.tab._active_editor_state
        if editor:
            return editor["row"], self.tab.ndt_cols.index(editor["col"])
        return self.bounds()[:2] if self.anchor is not None else None

    def copy(self, event=None):
        editor = self.tab._active_editor_state
        if editor is not None and not self.dragging:
            if event is not None and editor["col"] != "결과" and event.widget.selection_present():
                return
            self.tab._commit_active_cell_editor()
            r0 = r1 = editor["row"]
            c0 = c1 = self.tab.ndt_cols.index(editor["col"])
        elif self.anchor is not None:
            r0, c0, r1, c1 = self.bounds()
        else:
            return
        buffer = io.StringIO()
        writer = csv.writer(buffer, delimiter="\t", lineterminator="\r\n")
        for row in self.tab.ndt_grid_entries[r0:r1 + 1]:
            writer.writerow(row[col].get() for col in self.tab.ndt_cols[c0:c1 + 1])
        self.tree.clipboard_clear()
        self.tree.clipboard_append(buffer.getvalue())
        return "break"

    def paste(self, event=None):
        origin = self._origin()
        if origin is None:
            return
        try:
            value = self.tree.clipboard_get()
            rows = list(csv.reader(io.StringIO(value, newline=""), delimiter="\t"))
        except (tk.TclError, csv.Error):
            messagebox.showinfo("붙여넣기", "복사한 셀 또는 텍스트가 없습니다.", parent=self.tab)
            return "break"
        single_text = len(rows) == 1 and len(rows[0]) == 1 and "\n" not in value
        if event is not None and event.widget is not self.tree and single_text and self.tab.ndt_cols[origin[1]] != "결과":
            return
        if rows:
            if self.dragging and self.anchor is not None and len(rows) == 1 and len(rows[0]) == 1:
                r0, c0, r1, c1 = self.bounds()
                origin = (r0, c0)
                rows = [[rows[0][0]] * (c1 - c0 + 1) for _ in range(r1 - r0 + 1)]
            self.apply(*origin, rows)
        return "break"

    def fill_down(self, _event=None):
        if self.anchor is None or not self.dragging:
            if _event is None:
                messagebox.showinfo("아래로 채우기", "맨 위 값과 채울 셀을 함께 드래그해 선택하세요.", parent=self.tab)
            return
        r0, c0, r1, c1 = self.bounds()
        if r0 < r1:
            values = [self.tab.ndt_grid_entries[r0][col].get() for col in self.tab.ndt_cols[c0:c1 + 1]]
            self.apply(r0 + 1, c0, [values] * (r1 - r0))
        return "break"

    def apply(self, row0, col0, values):
        tab = self.tab
        if col0 + max(map(len, values)) > len(tab.ndt_cols):
            messagebox.showwarning("붙여넣기 범위", "붙여넣을 범위가 표의 마지막 열을 넘어갑니다.", parent=tab)
            return
        tab._commit_active_cell_editor()
        tab._hide_active_cell_editor()
        old_count = len(tab.ndt_grid_entries)
        changes = []
        for row_index, cells in enumerate(values, row0):
            for col, value in zip(tab.ndt_cols[col0:], cells):
                prior = tab.ndt_grid_entries[row_index][col].get() if row_index < old_count else ""
                if prior != value:
                    changes.append((row_index, col, prior, value))
        replacing = sum(bool(prior.strip()) for _, _, prior, _ in changes)
        if replacing and not messagebox.askyesno(
            "기존 값 변경", f"기존 값이 있는 {replacing}개 셀을 변경할까요?",
            default="no", parent=tab,
        ):
            return
        if not changes:
            return
        extra = max(row for row, _, _, _ in changes) + 1 - old_count
        if extra > 0:
            tab._append_ndt_rows(extra)
        edited = {}
        for row_index, col, _, value in changes:
            edited.setdefault(row_index, []).append((col, value))
        for row_index, cells in edited.items():
            row = tab.ndt_grid_entries[row_index]
            previous_method = row["검사방법"].get() if any(col == "검사방법" for col, _ in cells) else None
            row.begin_batch()
            try:
                for col, value in cells:
                    row[col].set(value)
                if previous_method is not None and not any(col == "분류" for col, _ in cells):
                    tab._default_mt_class_for_new_method(row, previous_method)
            finally:
                row.end_batch()
        self.tree.focus_set()
