"""To-do list desktop app: bullet-point tasks grouped in lists, with due dates, reminders, priorities,
tags, notes, pinned tasks, one level of sub-bullets, undo/redo, an archive and a compact always-on-top
reminder view.

Run with `python todo_list.py`. Uses only the Python standard library (Tkinter, json, csv).
Data is saved to todos.json next to this file. A copy is kept each day in the backups folder.
Global hotkeys (Windows only): Ctrl+Alt+T shows/hides the window, Ctrl+Alt+P toggles always-on-top.
"""

import calendar
import copy
import csv
import ctypes
import json
import os
import re
import shutil
import tkinter as tk
import uuid
from datetime import date, datetime, time, timedelta
from pathlib import Path
from tkinter import filedialog, messagebox, simpledialog

DATA_PATH = Path(__file__).resolve().parent / "todos.json"
BACKUP_DIR_NAME = "backups"
BACKUP_KEEP = 30
UNDO_LIMIT = 50
OLD_AGE_DAYS = 7
REMIND_FORMAT = "%Y-%m-%d %H:%M"
REMINDER_CHECK_MS = 30_000
HOTKEY_POLL_MS = 100
BULLET_STYLES = ["\u2022", "\u25e6", "\u2013", "\u25aa", "\u2605"]
IMPORT_LINE = re.compile(r"^(\s*)[-*]\s+(?:\[([ xX])\]\s+)?(.+?)\s*$")
EXPORT_DETAILS = re.compile(r"\s+\(added \d{4}-\d{2}-\d{2}.*\)$")

PRIORITY_LABELS = {"": "None", "high": "High", "medium": "Medium", "low": "Low"}
PRIORITY_COLOURS = {"high": "#d32f2f", "medium": "#f57c00", "low": "#388e3c"}
PRIORITY_RANK = {"high": 0, "medium": 1, "low": 2, "": 3}
REPEAT_LABELS = {"": "Never", "daily": "Daily", "weekly": "Weekly", "monthly": "Monthly"}
SORT_OPTIONS = ["Manual order", "Date added", "Alphabetical", "Due date", "Priority", "Tag"]
SHOW_OPTIONS = ["All", "To do", "Finished"]
ALL_TAGS = "All tags"
TAG_COLOURS = ["#1e88e5", "#8e24aa", "#00897b", "#d81b60", "#7cb342"]
FONT_SIZES = {"Small": 9, "Medium": 11, "Large": 13}
THEMES = {
    "light": {"bg": "#f4f6f9", "fg": "#1f2937", "entry": "#ffffff", "select": "#e8f0fe", "accent": "#c9d6e8",
              "primary": "#1a73e8"},
    "dark": {"bg": "#1f2127", "fg": "#e5e7eb", "entry": "#2b2e36", "select": "#2c3e5a", "accent": "#3d4656",
             "primary": "#3b82f6"},
}
# Foreground values meaning "normal text"; these follow the theme. Other colours are kept.
TEXT_COLOURS = {"black", "#1f2937", "#e6e6e6", "SystemWindowText", "SystemButtonText"}


def make_icon(size=64):
    """Draw a checklist icon pixel by pixel, so the app needs no image file."""
    blue, white = "#1a73e8", "#ffffff"
    grid = [[None] * size for _ in range(size)]
    radius = 14
    for y in range(size):
        for x in range(size):
            cx = min(max(x, radius), size - 1 - radius)
            cy = min(max(y, radius), size - 1 - radius)
            if (x - cx) ** 2 + (y - cy) ** 2 <= radius ** 2:
                grid[y][x] = blue

    def fill(x1, y1, x2, y2):
        for y in range(y1, y2):
            for x in range(x1, x2):
                grid[y][x] = white

    def tick(points):
        for (x1, y1), (x2, y2) in zip(points, points[1:]):
            steps = max(abs(x2 - x1), abs(y2 - y1))
            for i in range(steps + 1):
                x = round(x1 + (x2 - x1) * i / steps)
                y = round(y1 + (y2 - y1) * i / steps)
                fill(x - 1, y - 1, x + 2, y + 2)

    for index, top in enumerate((14, 28, 42)):
        fill(10, top, 22, top + 2)
        fill(10, top + 10, 22, top + 12)
        fill(10, top, 12, top + 12)
        fill(20, top, 22, top + 12)
        if index < 2:
            tick([(13, top + 6), (16, top + 9), (20, top + 3)])
        fill(28, top + 4, 28 + (24 if index < 2 else 16), top + 8)

    image = tk.PhotoImage(width=size, height=size)
    rows = " ".join("{" + " ".join(pixel or "#000000" for pixel in row) + "}" for row in grid)
    image.put(rows)
    for y in range(size):
        for x in range(size):
            if grid[y][x] is None:
                image.transparency_set(x, y, True)
    return image


def set_windows_app_id():
    """Stop Windows grouping the window under Python's icon on the taskbar."""
    try:
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("Branz.TodoList")
    except (AttributeError, OSError):
        pass


def new_todo(text, today=None):
    return {
        "id": uuid.uuid4().hex,
        "text": text.strip(),
        "done": False,
        "added": (today or date.today()).isoformat(),
        "due": None,
        "priority": "",
        "tags": [],
        "notes": "",
        "repeat": "",
        "done_on": None,
        "parent": None,
        "remind_at": None,
        "reminded": False,
        "pinned": False,
        "bullet": BULLET_STYLES[0],
        "attachments": [],
    }


def load_data(path=DATA_PATH):
    data = {"lists": {"Main": []}, "archive": [], "settings": {}}
    if not path.exists():
        return data
    raw = json.loads(path.read_text(encoding="utf-8"))
    if isinstance(raw, list):  # the first version saved a plain list of tasks
        data["lists"]["Main"] = raw
    else:
        data.update(raw)
    if not data["lists"]:
        data["lists"]["Main"] = []
    defaults = {key: value for key, value in new_todo("").items() if key != "id"}
    for items in [*data["lists"].values(), data["archive"]]:
        for todo in items:
            for key, value in defaults.items():
                todo.setdefault(key, copy.deepcopy(value))
    return data


def save_data(data, path=DATA_PATH):
    path.write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")


def backup_daily(path=DATA_PATH):
    if not path.exists():
        return
    folder = path.parent / BACKUP_DIR_NAME
    folder.mkdir(exist_ok=True)
    target = folder / f"todos-{date.today().isoformat()}.json"
    if not target.exists():
        shutil.copy2(path, target)
    for old in sorted(folder.glob("todos-*.json"))[:-BACKUP_KEEP]:
        old.unlink()


def next_due(due_iso, repeat, today):
    base = date.fromisoformat(due_iso) if due_iso else today
    if repeat == "daily":
        return base + timedelta(days=1)
    if repeat == "weekly":
        return base + timedelta(weeks=1)
    month = base.month % 12 + 1
    year = base.year + base.month // 12
    return date(year, month, min(base.day, calendar.monthrange(year, month)[1]))


def parse_import(text):
    """Return (indent, done, text) for each bullet line of an exported or hand-written list."""
    items = []
    for line in text.splitlines():
        match = IMPORT_LINE.match(line)
        if not match:
            continue
        indent, box, task = match.groups()
        task = EXPORT_DETAILS.sub("", task).strip()
        if task:
            items.append((bool(indent), bool(box and box.lower() == "x"), task))
    return items


def export_todos(items, path):
    path = Path(path)
    if path.suffix.lower() == ".csv":
        with path.open("w", newline="", encoding="utf-8-sig") as f:
            writer = csv.writer(f)
            writer.writerow(["Task", "Done", "Priority", "Due", "Tags", "Added", "Done on", "Notes"])
            for t in items:
                writer.writerow([
                    t["text"], "yes" if t["done"] else "no", PRIORITY_LABELS[t["priority"]], t["due"] or "",
                    ", ".join(t["tags"]), t["added"], t["done_on"] or "", t["notes"],
                ])
        return
    lines = []
    for t in items:
        details = [f"added {t['added']}"]
        if t["priority"]:
            details.append(f"{PRIORITY_LABELS[t['priority']].lower()} priority")
        if t["due"]:
            details.append(f"due {t['due']}")
        if t["tags"]:
            details.append("tags: " + ", ".join(t["tags"]))
        indent = "    " if t["parent"] else ""
        box = "x" if t["done"] else " "
        lines.append(f"{indent}- [{box}] {t['text']} ({'; '.join(details)})")
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")


def _bind_all_children(widget, sequence, handler):
    widget.bind(sequence, handler)
    for child in widget.winfo_children():
        _bind_all_children(child, sequence, handler)


class DatePicker(tk.Toplevel):
    """Calendar pop-up. After it closes, `result` is an ISO date (or "YYYY-MM-DD HH:MM" with with_time),
    "" to clear, or None if cancelled."""

    def __init__(self, master, current=None, title="Due date", with_time=False):
        super().__init__(master)
        self.title(title)
        self.resizable(False, False)
        self.transient(master)
        self.result = None
        self.with_time = with_time
        start = current or date.today()
        self.year, self.month = start.year, start.month
        self.selected = start.date() if isinstance(start, datetime) else start

        nav = tk.Frame(self, padx=8, pady=6)
        nav.pack(fill="x")
        tk.Button(nav, text="<", width=3, command=lambda: self.shift(-1)).pack(side="left")
        self.heading = tk.Label(nav, width=18, font=("Segoe UI", 11, "bold"))
        self.heading.pack(side="left", expand=True)
        tk.Button(nav, text=">", width=3, command=lambda: self.shift(1)).pack(side="right")
        self.grid_frame = tk.Frame(self, padx=8)
        self.grid_frame.pack()
        if with_time:
            now = start if isinstance(start, datetime) else datetime.now()
            timebar = tk.Frame(self, padx=8, pady=4)
            timebar.pack(fill="x")
            tk.Label(timebar, text="Time").pack(side="left")
            self.hour = tk.Spinbox(timebar, values=[f"{h:02d}" for h in range(24)], width=4, wrap=True,
                                   justify="center")
            self.minute = tk.Spinbox(timebar, values=[f"{m:02d}" for m in range(60)], width=4, wrap=True,
                                     justify="center")
            self.hour.delete(0, "end")
            self.hour.insert(0, f"{now.hour:02d}")
            self.minute.delete(0, "end")
            self.minute.insert(0, f"{now.minute:02d}")
            self.hour.configure(state="readonly")
            self.minute.configure(state="readonly")
            self.hour.pack(side="left", padx=(8, 2))
            tk.Label(timebar, text=":").pack(side="left")
            self.minute.pack(side="left", padx=(2, 0))
        bottom = tk.Frame(self, padx=8, pady=8)
        bottom.pack(fill="x")
        tk.Button(bottom, text="Today", command=lambda: self.pick(date.today())).pack(side="left")
        tk.Button(bottom, text="Clear", command=lambda: self.choose("")).pack(side="left", padx=6)
        tk.Button(bottom, text="Cancel", command=self.destroy).pack(side="right")
        if with_time:
            tk.Button(bottom, text="OK", width=6, command=self.confirm).pack(side="right", padx=(0, 6))
        self.draw()
        self.wait_visibility()
        self.grab_set()

    def shift(self, step):
        index = self.year * 12 + (self.month - 1) + step
        self.year, month0 = divmod(index, 12)
        self.month = month0 + 1
        self.draw()

    def draw(self):
        for widget in self.grid_frame.winfo_children():
            widget.destroy()
        self.heading.config(text=f"{calendar.month_name[self.month]} {self.year}")
        for col, name in enumerate(("Mo", "Tu", "We", "Th", "Fr", "Sa", "Su")):
            tk.Label(self.grid_frame, text=name, width=4, fg="gray").grid(row=0, column=col)
        for row, week in enumerate(calendar.monthcalendar(self.year, self.month), start=1):
            for col, day in enumerate(week):
                if day:
                    day_date = date(self.year, self.month, day)
                    chosen = self.with_time and day_date == self.selected
                    tk.Button(
                        self.grid_frame, text=str(day), width=4,
                        bg="#1976d2" if chosen else None, fg="white" if chosen else None,
                        command=lambda d=day_date: self.pick(d),
                    ).grid(row=row, column=col, pady=1)

    def pick(self, value):
        if self.with_time:
            self.selected = value
            self.draw()
        else:
            self.choose(value)

    def confirm(self):
        if self.selected is None:
            return
        moment = datetime.combine(self.selected, time(int(self.hour.get()), int(self.minute.get())))
        self.choose(moment)

    def choose(self, value):
        if isinstance(value, datetime):
            self.result = value.strftime(REMIND_FORMAT)
        elif isinstance(value, date):
            self.result = value.isoformat()
        else:
            self.result = value
        self.destroy()


class TagPicker(tk.Toplevel):
    """Tag pop-up with checkboxes for existing tags and a box for new ones. `result` is the chosen tag list,
    or None if cancelled."""

    def __init__(self, master, existing, selected):
        super().__init__(master)
        self.title("Tags")
        self.resizable(False, False)
        self.transient(master)
        self.result = None
        self.vars = {}

        box = tk.Frame(self, padx=10, pady=8)
        box.pack(fill="both")
        tk.Label(box, text="Existing tags", anchor="w").pack(fill="x")
        if existing:
            for tag in existing:
                var = tk.BooleanVar(value=tag in selected)
                tk.Checkbutton(box, text=f"#{tag}", variable=var, anchor="w").pack(fill="x")
                self.vars[tag] = var
        else:
            tk.Label(box, text="(no tags yet)", fg="gray", anchor="w").pack(fill="x")
        tk.Label(box, text="New tags (comma-separated)", anchor="w").pack(fill="x", pady=(8, 0))
        self.new_entry = tk.Entry(box, width=32)
        self.new_entry.pack(fill="x")

        bottom = tk.Frame(self, padx=10, pady=8)
        bottom.pack(fill="x")
        tk.Button(bottom, text="OK", width=8, command=self.confirm).pack(side="right")
        tk.Button(bottom, text="Cancel", command=self.destroy).pack(side="right", padx=(0, 6))
        self.bind("<Return>", lambda e: self.confirm())
        self.bind("<Escape>", lambda e: self.destroy())
        self.wait_visibility()
        self.grab_set()
        self.new_entry.focus_set()

    def confirm(self):
        tags = [tag for tag, var in self.vars.items() if var.get()]
        for part in self.new_entry.get().split(","):
            tag = part.strip().lstrip("#")
            if tag and tag not in tags:
                tags.append(tag)
        self.result = tags
        self.destroy()


class TodoApp(tk.Tk):
    REMINDER_WIDTH = 340

    def __init__(self, path=DATA_PATH):
        set_windows_app_id()
        super().__init__()
        self.title("To-Do List")
        self._icon = make_icon()
        self.iconphoto(True, self._icon)
        self.path = path
        self.data = load_data(path)
        backup_daily(path)
        settings = self.data["settings"]
        self.geometry(settings.get("geometry", "560x560"))
        self.current = settings.get("current_list", "")
        if self.current not in self.data["lists"]:
            self.current = next(iter(self.data["lists"]))
        self.theme_name = settings.get("theme", "light")
        self.theme = THEMES[self.theme_name]
        self.font_name = settings.get("font_size", "Medium")
        self.undo_stack = []
        self.redo_stack = []
        self.hotkey_held = {}
        self._active_edit = None
        self._ignore_click = None
        self.text_labels = {}
        self.selected = None
        self.notes_open = set()
        self.row_items = []
        self.row_frames = []
        self.press_todo = None
        self.drag_todo = None
        self.drag_moved = False
        self.normal_geometry = None
        self.protocol("WM_DELETE_WINDOW", self.on_close)
        self.build_ui(settings)
        self.bind_all("<MouseWheel>", lambda e: self.canvas.yview_scroll(int(-e.delta / 120), "units"))
        self.bind_all("<Delete>", self.on_delete_key)
        self.bind_all("<Button-1>", self.on_global_click, add="+")
        self.bind_all("<Up>", lambda e: self.move_selection(-1))
        self.bind_all("<Down>", lambda e: self.move_selection(1))
        self.bind_all("<Control-z>", self.undo)
        self.bind_all("<Control-y>", self.redo)
        self.bind_all("<Control-Z>", self.redo)
        self.bind_all("<Control-n>", lambda e: self.entry.focus_set())
        self.bind_all("<Control-f>", lambda e: self.search_entry.focus_set())
        self.refresh()
        self.after_idle(self._enable_file_drop)
        if settings.get("always_on_top"):
            self.update()
            self.topmost_var.set(True)
            self.toggle_topmost()
        self.after(REMINDER_CHECK_MS, self.check_reminders)
        if os.name == "nt":
            self.after(HOTKEY_POLL_MS, self.poll_hotkeys)

    # ----- data helpers -----

    @property
    def todos(self):
        return self.data["lists"][self.current]

    def _pos(self, todo):
        return next(i for i, t in enumerate(self.todos) if t is todo)

    def save_setting(self, key, value):
        self.data["settings"][key] = value
        save_data(self.data, self.path)

    def save_and_refresh(self):
        self.data["settings"]["current_list"] = self.current
        save_data(self.data, self.path)
        self.refresh()

    def checkpoint(self):
        self.undo_stack.append(copy.deepcopy(self.data))
        del self.undo_stack[:-UNDO_LIMIT]
        self.redo_stack.clear()

    def undo(self, _event=None):
        if self._editing_text() or not self.undo_stack:
            return
        self.redo_stack.append(copy.deepcopy(self.data))
        self._restore(self.undo_stack.pop())

    def redo(self, _event=None):
        if self._editing_text() or not self.redo_stack:
            return
        self.undo_stack.append(copy.deepcopy(self.data))
        self._restore(self.redo_stack.pop())

    def _restore(self, snapshot):
        self.data = snapshot
        self.selected = None
        if self.current not in self.data["lists"]:
            self.current = next(iter(self.data["lists"]))
        self.save_and_refresh()

    def _editing_text(self):
        try:
            return isinstance(self.focus_get(), (tk.Entry, tk.Text, tk.Listbox))
        except KeyError:
            return False

    def _archive(self, items):
        today = date.today().isoformat()
        ids = {id(t) for t in items}
        self.todos[:] = [t for t in self.todos if id(t) not in ids]
        remaining = {t["id"] for t in self.todos}
        for t in self.todos:
            if t["parent"] not in remaining:
                t["parent"] = None
        for t in items:
            self.data["archive"].append(dict(t, list=self.current, archived_on=today))
        if self.selected is not None and id(self.selected) in ids:
            self.selected = None

    def set_done(self, todo, done):
        todo["done"] = done
        todo["done_on"] = date.today().isoformat() if done else None
        if not done:
            return
        index = self._pos(todo)
        group = [todo] + [t for t in self.todos if t["parent"] == todo["id"]]
        for child in group[1:]:
            if not child["done"]:
                child["done"] = True
                child["done_on"] = todo["done_on"]
        ids = {id(t) for t in group}
        self.todos[:] = [t for t in self.todos if id(t) not in ids] + group
        if todo["repeat"]:
            repeated = new_todo(todo["text"])
            repeated.update(
                priority=todo["priority"],
                tags=list(todo["tags"]),
                notes=todo["notes"],
                repeat=todo["repeat"],
                due=next_due(todo["due"], todo["repeat"], date.today()).isoformat(),
                parent=todo["parent"],
            )
            self.todos.insert(index, repeated)

    def visible_items(self):
        query = self.search_var.get().strip().lower()
        show = self.show_var.get()
        tag = self.tag_var.get()
        items = []
        for t in self.todos:
            if show == "To do" and t["done"]:
                continue
            if show == "Finished" and not t["done"]:
                continue
            if query and query not in t["text"].lower():
                continue
            if tag != ALL_TAGS and tag not in t["tags"]:
                continue
            items.append(t)
        mode = self.sort_var.get()

        def key(t):
            if mode == "Manual order":
                return (not t["pinned"],)
            return (not t["pinned"], self._sort_key(mode, t))

        return sorted(items, key=key)

    @staticmethod
    def _sort_key(mode, t):
        if mode == "Date added":
            return t["added"]
        if mode == "Alphabetical":
            return t["text"].lower()
        if mode == "Due date":
            return (t["due"] is None, t["due"] or "")
        if mode == "Tag":
            return (not t["tags"], min((tag.lower() for tag in t["tags"]), default=""))
        return PRIORITY_RANK[t["priority"]]

    # ----- changes to tasks -----

    def add(self):
        text = self.new_var.get()
        if not text.strip():
            return
        self.checkpoint()
        index = next((i for i, t in enumerate(self.todos) if t["done"]), len(self.todos))
        self.todos.insert(index, new_todo(text))
        self.new_var.set("")
        self.save_and_refresh()

    def toggle(self, todo, var):
        self.set_done_and_save(todo, var.get())

    def set_done_and_save(self, todo, done):
        self.checkpoint()
        self.set_done(todo, done)
        self.save_and_refresh()

    def update_todo(self, todo, **changes):
        self.checkpoint()
        todo.update(changes)
        self.save_and_refresh()

    def delete_confirm(self, todo):
        if not messagebox.askyesno(
            "Delete task", f"Delete '{todo['text']}'? It will be moved to the Archive.", parent=self
        ):
            return
        self.checkpoint()
        self._archive([todo])
        self.save_and_refresh()

    def delete_finished(self):
        finished = [t for t in self.todos if t["done"]]
        if not finished:
            messagebox.showinfo("Nothing to delete", "There are no finished tasks.", parent=self)
            return
        if not messagebox.askyesno(
            "Delete finished", f"Move {len(finished)} finished task(s) to the Archive?", parent=self
        ):
            return
        self.checkpoint()
        self._archive(finished)
        self.save_and_refresh()

    def move_to_top(self, todo):
        self.checkpoint()
        self.todos.insert(0, self.todos.pop(self._pos(todo)))
        self.save_and_refresh()

    def move_to_list(self, todo, target):
        self.checkpoint()
        group = [todo] + [t for t in self.todos if t["parent"] == todo["id"]]
        ids = {id(t) for t in group}
        self.todos[:] = [t for t in self.todos if id(t) not in ids]
        todo["parent"] = None
        self.data["lists"][target].extend(group)
        if self.selected is not None and id(self.selected) in ids:
            self.selected = None
        self.save_and_refresh()

    def indent(self, todo):
        i = self._pos(todo)
        if i == 0 or todo["parent"] or any(t["parent"] == todo["id"] for t in self.todos):
            return
        above = self.todos[i - 1]
        if above["parent"]:
            return
        self.update_todo(todo, parent=above["id"])

    def outdent(self, todo):
        if todo["parent"]:
            self.update_todo(todo, parent=None)

    def _attach_paths(self, todo, paths):
        new = [p for p in paths if p not in todo["attachments"]]
        if not new:
            return
        self.checkpoint()
        todo["attachments"].extend(new)
        self.save_and_refresh()

    def pick_attachments(self, todo):
        paths = filedialog.askopenfilenames(parent=self, title="Attach files")
        if paths:
            self._attach_paths(todo, list(paths))

    def show_attachments(self, anchor, todo):
        items = [(os.path.basename(p), lambda p=p: self.open_attachment(p)) for p in todo["attachments"]]
        items += [("sep",), ("Attach more...", lambda: self.pick_attachments(todo))]
        self.popup_below(anchor, items)

    def open_attachment(self, path):
        if not os.path.exists(path):
            messagebox.showerror("Attachment", f"File not found:\n{path}", parent=self)
            return
        os.startfile(path)

    def _enable_file_drop(self):
        """Accept files dragged from Explorer. Tk has no native file drop, so this hooks WM_DROPFILES directly."""
        if os.name != "nt":
            return
        WM_DROPFILES, GWLP_WNDPROC = 0x0233, -4
        user32, shell32 = ctypes.windll.user32, ctypes.windll.shell32
        hwnd = int(self.wm_frame(), 16)
        self._drop_hwnd = hwnd

        class Point(ctypes.Structure):
            _fields_ = [("x", ctypes.c_long), ("y", ctypes.c_long)]

        shell32.DragAcceptFiles(hwnd, True)
        shell32.DragQueryFileW.argtypes = [ctypes.c_void_p, ctypes.c_uint, ctypes.c_void_p, ctypes.c_uint]
        shell32.DragQueryFileW.restype = ctypes.c_uint
        shell32.DragQueryPoint.argtypes = [ctypes.c_void_p, ctypes.POINTER(Point)]
        shell32.DragQueryPoint.restype = ctypes.c_int
        shell32.DragFinish.argtypes = [ctypes.c_void_p]
        user32.ClientToScreen.argtypes = [ctypes.c_void_p, ctypes.POINTER(Point)]
        user32.CallWindowProcW.argtypes = [ctypes.c_void_p, ctypes.c_void_p, ctypes.c_uint,
                                           ctypes.c_size_t, ctypes.c_ssize_t]
        user32.CallWindowProcW.restype = ctypes.c_ssize_t
        get_long = getattr(user32, "GetWindowLongPtrW", None) or user32.GetWindowLongW
        set_long = getattr(user32, "SetWindowLongPtrW", None) or user32.SetWindowLongW
        get_long.argtypes = [ctypes.c_void_p, ctypes.c_int]
        get_long.restype = ctypes.c_ssize_t
        set_long.argtypes = [ctypes.c_void_p, ctypes.c_int, ctypes.c_ssize_t]
        set_long.restype = ctypes.c_ssize_t
        old_proc = get_long(hwnd, GWLP_WNDPROC)

        def handle_drop(hdrop):
            count = shell32.DragQueryFileW(hdrop, 0xFFFFFFFF, None, 0)
            paths = []
            for i in range(count):
                length = shell32.DragQueryFileW(hdrop, i, None, 0)
                buffer = ctypes.create_unicode_buffer(length + 1)
                shell32.DragQueryFileW(hdrop, i, buffer, length + 1)
                paths.append(buffer.value)
            point = Point()
            shell32.DragQueryPoint(hdrop, ctypes.byref(point))
            user32.ClientToScreen(hwnd, ctypes.byref(point))
            shell32.DragFinish(hdrop)
            widget = self.winfo_containing(point.x, point.y)
            while widget is not None and widget not in self.row_frames and widget is not self.list_frame:
                widget = widget.master
            if widget is None or widget not in self.row_frames:
                return
            self._attach_paths(self.row_items[self.row_frames.index(widget)], paths)

        def wndproc(h, msg, wparam, lparam):
            if msg == WM_DROPFILES:
                handle_drop(wparam)
                return 0
            return user32.CallWindowProcW(old_proc, h, msg, wparam, lparam)

        self._wndproc = ctypes.WINFUNCTYPE(ctypes.c_ssize_t, ctypes.c_void_p, ctypes.c_uint,
                                           ctypes.c_size_t, ctypes.c_ssize_t)(wndproc)
        set_long(hwnd, GWLP_WNDPROC, ctypes.cast(self._wndproc, ctypes.c_void_p).value)

    def add_sub(self, todo):
        if todo["parent"]:
            messagebox.showinfo("Sub-bullet", "Only one level of sub-bullets is allowed.", parent=self)
            return
        self.checkpoint()
        index = self._pos(todo) + 1
        while index < len(self.todos) and self.todos[index]["parent"] == todo["id"]:
            index += 1
        child = new_todo("")
        child["parent"] = todo["id"]
        self.todos.insert(index, child)
        self.save_and_refresh()
        self.after_idle(lambda: self._edit_label(child))

    def edit_tags(self, todo):
        existing = {tag for items in self.data["lists"].values() for t in items for tag in t["tags"]}
        picker = TagPicker(self, sorted(existing | set(todo["tags"])), todo["tags"])
        self._paint(picker)
        picker.wait_window()
        if picker.result is not None:
            self.update_todo(todo, tags=picker.result)

    def pick_due(self, todo):
        current = date.fromisoformat(todo["due"]) if todo["due"] else None
        picker = DatePicker(self, current)
        self._paint(picker)
        picker.wait_window()
        if picker.result is not None:
            self.update_todo(todo, due=picker.result or None)

    def toggle_notes(self, todo):
        if todo["id"] in self.notes_open:
            self.notes_open.discard(todo["id"])
        else:
            self.notes_open.add(todo["id"])
        self.refresh()

    def save_notes(self, todo, box):
        text = box.get("1.0", "end-1c").strip()
        if text != todo["notes"]:
            todo["notes"] = text
            save_data(self.data, self.path)

    def toggle_pin(self, todo):
        self.update_todo(todo, pinned=not todo["pinned"])

    def set_bullet(self, todo, glyph):
        self.update_todo(todo, bullet=glyph)

    def set_reminder(self, todo):
        current = datetime.strptime(todo["remind_at"], REMIND_FORMAT) if todo["remind_at"] else None
        picker = DatePicker(self, current, title="Reminder", with_time=True)
        self._paint(picker)
        picker.wait_window()
        if picker.result is not None:
            self.update_todo(todo, remind_at=picker.result or None, reminded=False)

    def check_reminders(self):
        now = datetime.now().strftime(REMIND_FORMAT)
        due = [
            t for items in self.data["lists"].values() for t in items
            if t["remind_at"] and not t["reminded"] and not t["done"] and t["remind_at"] <= now
        ]
        if due:
            for t in due:
                t["reminded"] = True
            save_data(self.data, self.path)
            self.deiconify()
            self.lift()
            messagebox.showinfo(
                "Reminder", "\n".join(f"\u2022 {t['text']}" for t in due), parent=self
            )
            self.refresh()
        self.after(REMINDER_CHECK_MS, self.check_reminders)

    def import_list(self):
        path = filedialog.askopenfilename(
            parent=self,
            title="Import tasks into the current list",
            filetypes=[("Markdown or text", "*.md *.txt"), ("All files", "*.*")],
        )
        if not path:
            return
        parsed = parse_import(Path(path).read_text(encoding="utf-8"))
        if not parsed:
            messagebox.showinfo("Import", "No bullet points were found in that file.", parent=self)
            return
        self.checkpoint()
        today = date.today().isoformat()
        last_top = None
        for indented, done, text in parsed:
            todo = new_todo(text)
            todo["done"] = done
            todo["done_on"] = today if done else None
            if indented and last_top is not None:
                todo["parent"] = last_top["id"]
            else:
                last_top = todo
            self.todos.append(todo)
        self.save_and_refresh()
        messagebox.showinfo("Import", f"Imported {len(parsed)} task(s) into '{self.current}'.", parent=self)

    def toggle_window(self):
        if self.winfo_viewable():
            self.withdraw()
        else:
            self.deiconify()
            self.lift()
            self.focus_force()

    def toggle_topmost_hotkey(self):
        self.topmost_var.set(not self.topmost_var.get())
        self.toggle_topmost()

    def poll_hotkeys(self):
        user32 = ctypes.windll.user32

        def down(vk):
            return bool(user32.GetAsyncKeyState(vk) & 0x8000)

        ctrl_alt = down(0x11) and down(0x12)
        for vk, action in ((0x54, self.toggle_window), (0x50, self.toggle_topmost_hotkey)):
            pressed = ctrl_alt and down(vk)
            if pressed and not self.hotkey_held.get(vk):
                action()
            self.hotkey_held[vk] = pressed
        self.after(HOTKEY_POLL_MS, self.poll_hotkeys)

    # ----- lists -----

    def switch_list(self):
        self.current = self.list_var.get()
        self.selected = None
        self.save_and_refresh()

    def show_list_picker(self):
        self.popup_below(
            self.reminder_list_btn,
            [(name, lambda n=name: self.choose_list(n), name == self.current) for name in self.data["lists"]],
        )

    def choose_list(self, name):
        self.list_var.set(name)
        self.switch_list()

    def new_list(self):
        name = (simpledialog.askstring("New list", "List name:", parent=self) or "").strip()
        if not name or name in self.data["lists"]:
            return
        self.checkpoint()
        self.data["lists"][name] = []
        self.current = name
        self.selected = None
        self.save_and_refresh()

    def rename_list(self, old):
        new = (simpledialog.askstring("Rename list", "New name:", initialvalue=old, parent=self) or "").strip()
        if not new or new == old:
            return
        if new in self.data["lists"]:
            messagebox.showerror("Rename list", f"A list called '{new}' already exists.", parent=self)
            return
        self.checkpoint()
        self.data["lists"] = {(new if k == old else k): v for k, v in self.data["lists"].items()}
        if self.current == old:
            self.current = new
        self.save_and_refresh()

    def delete_list(self, name):
        if len(self.data["lists"]) == 1:
            messagebox.showinfo("Delete list", "You need to keep at least one list.", parent=self)
            return
        if not messagebox.askyesno(
            "Delete list", f"Delete '{name}'? Its tasks will be moved to the Archive.", parent=self
        ):
            return
        self.checkpoint()
        today = date.today().isoformat()
        for item in self.data["lists"].pop(name):
            self.data["archive"].append(dict(item, list=name, archived_on=today))
        if self.current == name:
            self.current = next(iter(self.data["lists"]))
        self.selected = None
        self.save_and_refresh()

    def tab_menu(self, event, name):
        self.popup(event.x_root, event.y_root, [
            ("Rename list", lambda: self.rename_list(name)),
            ("Delete list", lambda: self.delete_list(name)),
        ])

    def popup(self, x, y, items, root=None):
        """Dropdown built from plain labels so the theme colours every item, unlike native Tk menus on Windows.
        An ("sub", label, items) entry opens a second-level dropdown beside its row on hover."""
        th = self.theme
        win = tk.Toplevel(root or self)
        win.withdraw()
        win.overrideredirect(True)
        win.attributes("-topmost", True)
        frame = tk.Frame(win, bg=th["entry"], bd=1, relief="solid")
        frame.pack(fill="both", expand=True)
        top = root or win
        sub_state = {"win": None, "row": None}

        def close(_event=None):
            if top.winfo_exists():
                top.destroy()

        def choose(fn):
            close()
            self.after_idle(fn)

        def outside_click(event):
            inside = win.winfo_containing(event.x_root, event.y_root)
            if inside is None or not (str(inside) == str(top) or str(inside).startswith(str(top) + ".")):
                close()

        def highlight(w):
            w.configure(bg=th["select"])

        def unhighlight(w):
            if sub_state["row"] is not w:
                w.configure(bg=th["entry"])

        def close_sub():
            if sub_state["win"] is not None and sub_state["win"].winfo_exists():
                sub_state["win"].destroy()
            if sub_state["row"] is not None and sub_state["row"].winfo_exists():
                sub_state["row"].configure(bg=th["entry"])
            sub_state["win"] = None
            sub_state["row"] = None

        def open_sub(row, sub_items):
            if sub_state["row"] is row:
                return
            close_sub()
            highlight(row)
            sub_state["row"] = row
            sub_state["win"] = self.popup(row.winfo_rootx() + row.winfo_width() - 2, row.winfo_rooty(),
                                          sub_items, root=top)

        for item in items:
            if item[0] == "sep":
                tk.Frame(frame, height=1, bg="gray").pack(fill="x", pady=3)
            elif item[0] == "head":
                tk.Label(frame, text=item[1], anchor="w", padx=10, pady=2, bg=th["entry"], fg="gray",
                         font=self.ui_font(-1)).pack(fill="x")
            elif item[0] == "sub":
                row = tk.Label(frame, text=f"{item[1]}   ▸", anchor="w", padx=10, pady=3, bg=th["entry"],
                               fg=th["fg"], font=self.ui_font())
                row.pack(fill="x")
                row.bind("<Enter>", lambda e, w=row, s=item[2]: open_sub(w, s))
                row.bind("<Leave>", lambda e, w=row: unhighlight(w))
            else:
                text, fn = item[0], item[1]
                checked = item[2] if len(item) > 2 else None
                if checked is not None:
                    text = ("✓ " if checked else "   ") + text
                row = tk.Label(frame, text=text, anchor="w", padx=10, pady=3, bg=th["entry"], fg=th["fg"],
                               font=self.ui_font())
                row.pack(fill="x")
                row.bind("<Enter>", lambda e, w=row: (close_sub(), highlight(w)))
                row.bind("<Leave>", lambda e, w=row: unhighlight(w))
                row.bind("<ButtonRelease-1>", lambda e, f=fn: choose(f))

        win.bind("<Escape>", close)
        win.bind("<Button-1>", outside_click)
        win.update_idletasks()
        if y + win.winfo_reqheight() > win.winfo_screenheight():
            y = max(0, win.winfo_screenheight() - win.winfo_reqheight())
        if x + win.winfo_reqwidth() > win.winfo_screenwidth():
            x = max(0, win.winfo_screenwidth() - win.winfo_reqwidth())
        win.geometry(f"+{x}+{y}")
        win.deiconify()
        if root is None:
            win.focus_force()
            try:
                win.grab_set()
            except tk.TclError:
                pass
        return win

    def popup_below(self, anchor, items):
        return self.popup(anchor.winfo_rootx(), anchor.winfo_rooty() + anchor.winfo_height(), items)

    # ----- selection and keyboard -----

    def select(self, todo):
        self.selected = todo
        self.refresh()

    def move_selection(self, step):
        items = self.row_items
        if not items or self._editing_text():
            return
        index = next((i for i, t in enumerate(items) if t is self.selected), -1)
        index = 0 if index < 0 else min(max(index + step, 0), len(items) - 1)
        self.select(items[index])

    def on_delete_key(self, _event=None):
        if self._editing_text() or self.selected is None:
            return
        if any(t is self.selected for t in self.todos):
            self.delete_confirm(self.selected)

    # ----- archive, export, backups -----

    def show_archive(self):
        win = tk.Toplevel(self)
        win.title("Archive")
        win.geometry("480x380")
        win.transient(self)
        listbox = tk.Listbox(win, font=self.ui_font(), activestyle="none")
        listbox.pack(fill="both", expand=True, padx=12, pady=(12, 6))
        for entry in self.data["archive"]:
            listbox.insert("end", f"{entry['text']}   [{entry.get('list', '')}, archived {entry.get('archived_on', '')}]")

        def restore():
            selection = listbox.curselection()
            if not selection:
                return
            self.checkpoint()
            entry = self.data["archive"].pop(selection[0])
            restored = {k: v for k, v in entry.items() if k not in ("list", "archived_on")}
            target = entry.get("list")
            if target not in self.data["lists"]:
                target = self.current
            ids = {t["id"] for t in self.data["lists"][target]}
            if restored["parent"] not in ids:
                restored["parent"] = None
            self.data["lists"][target].append(restored)
            win.destroy()
            self.save_and_refresh()
            if self.data["archive"]:
                self.show_archive()

        bar = tk.Frame(win, padx=12, pady=8)
        bar.pack(fill="x")
        tk.Button(bar, text="Restore selected", command=restore).pack(side="left")
        tk.Button(bar, text="Close", command=win.destroy).pack(side="right")
        self._paint(win)

    def export_list(self):
        path = filedialog.asksaveasfilename(
            parent=self,
            title="Export list",
            defaultextension=".md",
            initialfile=f"{self.current}.md",
            filetypes=[("Markdown", "*.md"), ("Text", "*.txt"), ("CSV spreadsheet", "*.csv")],
        )
        if path:
            export_todos(self.todos, path)

    def open_backups(self):
        folder = self.path.parent / BACKUP_DIR_NAME
        folder.mkdir(exist_ok=True)
        os.startfile(folder)

    # ----- appearance and window -----

    def ui_font(self, delta=0, overstrike=False):
        size = FONT_SIZES[self.font_name] + delta
        return ("Segoe UI", size, "overstrike") if overstrike else ("Segoe UI", size)

    def change_font(self):
        self.font_name = self.font_var.get()
        self.save_setting("font_size", self.font_name)
        self.entry.configure(font=self.ui_font())
        self.search_entry.configure(font=self.ui_font())
        self.refresh()

    def toggle_theme(self):
        self.theme_name = "dark" if self.dark_var.get() else "light"
        self.theme = THEMES[self.theme_name]
        self.save_setting("theme", self.theme_name)
        self.refresh()

    def _paint(self, widget):
        if widget is self.indicator:
            return
        self._paint_one(widget)
        for child in widget.winfo_children():
            self._paint(child)

    def _paint_one(self, widget):
        th = self.theme
        keys = widget.keys()
        is_text_input = isinstance(widget, (tk.Entry, tk.Text, tk.Listbox))
        wanted = {
            "background": th["entry"] if is_text_input else th["bg"],
            "activebackground": th["select"],
            "highlightbackground": th["bg"],
            "insertbackground": th["fg"],
        }
        if is_text_input or ("foreground" in keys and str(widget.cget("foreground")) in TEXT_COLOURS):
            wanted["foreground"] = th["fg"]
        if isinstance(widget, tk.Button):
            if widget in self._primary:
                wanted.update(background=th["primary"], foreground="white", activebackground=th["primary"],
                              activeforeground="white", highlightbackground=th["primary"])
            else:
                wanted.update(background=th["entry"], foreground=th["fg"], activebackground=th["select"],
                              activeforeground=th["fg"], highlightbackground=th["accent"])
            wanted.update(relief="flat", bd=0, highlightthickness=1)
        if is_text_input:
            wanted.update(relief="flat", highlightthickness=1, highlightbackground=th["accent"],
                          highlightcolor=th["primary"])
        if isinstance(widget, tk.Radiobutton):
            wanted["selectcolor"] = th["accent"]
        elif isinstance(widget, tk.Checkbutton):
            wanted["selectcolor"] = th["entry"]
        if isinstance(widget, (tk.Scrollbar, tk.Scale)):
            wanted["troughcolor"] = th["entry"]
        widget.configure(**{k: v for k, v in wanted.items() if k in keys})

    def _tint(self, widget, colour):
        widget.configure(background=colour)
        for child in widget.winfo_children():
            self._tint(child, colour)

    def _layout(self, reminder):
        headers = (self.tabs_bar, self.top_bar, self.filter_bar)
        for frame in (*headers, self.reminder_bar):
            frame.pack_forget()
        if reminder:
            self.reminder_bar.pack(fill="x", before=self.middle)
        else:
            for frame in headers:
                frame.pack(fill="x", before=self.middle)
        for widget in (self.status, self.progress, self.delete_btn, self.dark_check, self.topmost_check, self.alpha_scale):
            widget.pack_forget()
        self.topmost_check.pack(side="right")
        if reminder:
            self.alpha_scale.pack(side="right", padx=(0, 8))
        else:
            self.dark_check.pack(side="right", padx=(8, 0))
            self.delete_btn.pack(side="right", padx=(8, 0))
            self.progress.pack(side="left", padx=(0, 8))
            self.status.pack(side="left", fill="x", expand=True)

    def toggle_topmost(self):
        """Always-on-top switches to a faded, compact reminder view that lists only the bullet points."""
        on = self.topmost_var.get()
        if on:
            self.normal_geometry = self.geometry()
            self.minsize(1, 1)
        else:
            self.minsize(440, 320)
            self.canvas.configure(height=1)
        self.attributes("-topmost", on)
        self.attributes("-alpha", self.alpha_var.get() / 100 if on else 1.0)
        self._layout(on)
        self.save_setting("always_on_top", on)
        self.refresh()
        if not on and self.normal_geometry:
            self.geometry(self.normal_geometry)

    def on_alpha(self, _value=None):
        if self.topmost_var.get():
            self.attributes("-alpha", self.alpha_var.get() / 100)
        self.save_setting("alpha", self.alpha_var.get())

    def _fit_reminder(self):
        self.update()
        self.canvas.configure(height=self.list_frame.winfo_reqheight())
        self.update()
        self.canvas.configure(height=self.list_frame.winfo_reqheight())
        self.geometry(f"{self.REMINDER_WIDTH}x{self.winfo_reqheight()}")

    def on_close(self):
        if self.topmost_var.get() and self.normal_geometry:
            self.data["settings"]["geometry"] = self.normal_geometry
        else:
            self.data["settings"]["geometry"] = self.geometry()
        self.data["settings"]["current_list"] = self.current
        save_data(self.data, self.path)
        self.destroy()

    # ----- building the UI -----

    def build_ui(self, settings):
        self._primary = []
        menubar = tk.Frame(self)
        menubar.pack(fill="x")
        self.font_var = tk.StringVar(value=self.font_name)
        for label, items_for in (("File", self._file_items), ("View", self._view_items)):
            button = tk.Button(menubar, text=label, relief="flat", padx=8, pady=2)
            button.configure(command=lambda b=button, f=items_for: self.popup_below(b, f()))
            button.pack(side="left")

        self.minsize(440, 320)

        self.tabs_bar = tk.Frame(self, padx=12, pady=8)
        tk.Button(self.tabs_bar, text="+ List", command=self.new_list).pack(side="right")
        self.list_var = tk.StringVar(value=self.current)
        self.tab_holder = tk.Frame(self.tabs_bar)
        self.tab_holder.pack(side="left", fill="x", expand=True)

        self.top_bar = tk.Frame(self, padx=12, pady=8)
        self.new_var = tk.StringVar()
        self.entry = tk.Entry(self.top_bar, textvariable=self.new_var, font=self.ui_font())
        self.entry.pack(side="left", fill="x", expand=True, ipady=4)
        self.entry.bind("<Return>", lambda e: self.add())
        self.entry.focus_set()
        add_button = tk.Button(self.top_bar, text="Add", width=8, command=self.add)
        add_button.pack(side="left", padx=(8, 0))
        self._primary.append(add_button)

        self.filter_bar = tk.Frame(self, padx=12, pady=8)
        self.sort_var = tk.StringVar(value=SORT_OPTIONS[0])
        self.show_var = tk.StringVar(value=SHOW_OPTIONS[0])
        self.tag_var = tk.StringVar(value=ALL_TAGS)
        self.tag_menu = self._option_button(self.filter_bar, self.tag_var, self._tag_values)
        self.sort_menu = self._option_button(self.filter_bar, self.sort_var, lambda: SORT_OPTIONS)
        self.show_filter_menu = self._option_button(self.filter_bar, self.show_var, lambda: SHOW_OPTIONS)
        for option in (self.tag_menu, self.sort_menu, self.show_filter_menu):
            option.pack(side="right", padx=(4, 0))
        tk.Label(self.filter_bar, text="Search:").pack(side="left", padx=(0, 4))
        self.search_var = tk.StringVar()
        self.search_var.trace_add("write", lambda *_: self.refresh())
        self.search_entry = tk.Entry(self.filter_bar, textvariable=self.search_var, font=self.ui_font())
        self.search_entry.pack(side="left", fill="x", expand=True)

        self.reminder_bar = tk.Frame(self, padx=8, pady=4)
        self.reminder_list_btn = tk.Button(self.reminder_bar, relief="flat", padx=8, command=self.show_list_picker)
        self.reminder_list_btn.pack(side="left")

        self.bottom = tk.Frame(self, padx=12, pady=12)
        self.bottom.pack(side="bottom", fill="x")

        self.middle = tk.Frame(self, padx=12)
        self.middle.pack(fill="both", expand=True)
        self.canvas = tk.Canvas(self.middle, highlightthickness=0, height=1)
        self.scroll = tk.Scrollbar(self.middle, orient="vertical", command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=self.scroll.set)
        self.list_frame = tk.Frame(self.canvas)
        self.canvas.create_window((0, 0), window=self.list_frame, anchor="nw", tags="inner")
        self.indicator = tk.Frame(self.list_frame, height=4, bg="#1976d2")
        self.list_frame.bind("<Configure>", lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        self.canvas.bind("<Configure>", lambda e: self.canvas.itemconfigure("inner", width=e.width))
        self.scroll.pack(side="right", fill="y")
        self.canvas.pack(side="left", fill="both", expand=True)

        self.status = tk.Label(self.bottom, anchor="w")
        self.progress = tk.Canvas(self.bottom, width=120, height=10, highlightthickness=0)
        self.delete_btn = tk.Button(self.bottom, text="Delete finished", command=self.delete_finished)
        self.dark_var = tk.BooleanVar(value=self.theme_name == "dark")
        self.dark_check = tk.Checkbutton(self.bottom, text="Dark", variable=self.dark_var, command=self.toggle_theme)
        self.topmost_var = tk.BooleanVar(value=False)
        self.topmost_check = tk.Checkbutton(
            self.bottom, text="Focus mode", variable=self.topmost_var, command=self.toggle_topmost
        )
        self.alpha_var = tk.IntVar(value=settings.get("alpha", 55))
        self.alpha_scale = tk.Scale(
            self.bottom, from_=20, to=100, orient="horizontal", showvalue=False, length=110,
            highlightthickness=0, variable=self.alpha_var, command=self.on_alpha,
        )
        self._layout(False)

    def _option_button(self, parent, var, values):
        button = tk.Button(parent, padx=8)

        def show_values():
            self.popup_below(button, [(v, lambda v=v: self._choose(var, v), v == var.get()) for v in values()])

        def update_text(*_):
            button.configure(text=f"{var.get()}  ▾")

        button.configure(command=show_values)
        var.trace_add("write", update_text)
        update_text()
        return button

    def _file_items(self):
        return [
            ("Export current list...", self.export_list),
            ("Import tasks into current list...", self.import_list),
            ("View archive...", self.show_archive),
            ("Open backups folder", self.open_backups),
            ("sep",),
            ("Quit", self.on_close),
        ]

    def _view_items(self):
        return [("head", "Font size")] + [
            (name, lambda n=name: self._pick_font(n), name == self.font_name) for name in FONT_SIZES
        ]

    def _pick_font(self, name):
        self.font_var.set(name)
        self.change_font()

    def _choose(self, var, value):
        var.set(value)
        self.after_idle(self.refresh)

    def _refresh_tabs(self):
        for widget in self.tab_holder.winfo_children():
            widget.destroy()
        self.list_var.set(self.current)
        for name in self.data["lists"]:
            tab = tk.Radiobutton(
                self.tab_holder, text=name, value=name, variable=self.list_var,
                indicatoron=0, command=self.switch_list, padx=8,
            )
            tab.pack(side="left", padx=(0, 4))
            tab.bind("<Button-3>", lambda e, n=name: self.tab_menu(e, n))

    def _refresh_tag_menu(self):
        tags = sorted({tag for t in self.todos for tag in t["tags"]})
        if self.tag_var.get() not in [ALL_TAGS] + tags:
            self.tag_var.set(ALL_TAGS)

    def _tag_values(self):
        return [ALL_TAGS] + sorted({tag for t in self.todos for tag in t["tags"]})

    # ----- drawing the task list -----

    def refresh(self):
        for widget in self.list_frame.winfo_children():
            if widget is not self.indicator:
                widget.destroy()
        self.row_frames = []
        self.row_items = []
        self.text_labels = {}
        self._refresh_tabs()
        self.reminder_list_btn.configure(text=f"{self.current}  ▾")
        self._refresh_tag_menu()
        items = self.visible_items()

        remaining = sum(not t["done"] for t in self.todos)
        finished = len(self.todos) - remaining
        recent = (date.today() - timedelta(days=6)).isoformat()
        this_week = sum(1 for t in self.todos if t["done_on"] and t["done_on"] >= recent)
        self.status.config(
            text=f"{remaining} to do, {finished} finished ({this_week} in the last 7 days)", fg="black"
        )
        self._draw_progress(finished, len(self.todos))

        if self.topmost_var.get():
            self._show_reminder(items)
            self._paint(self)
            self._fit_reminder()
            return
        if not self.todos:
            self._note("No tasks yet. Type one above and press Add.")
        elif not items:
            self._note("No tasks match the current filter.")
        for todo in items:
            self._build_row(todo)
        self.row_items = items
        self._paint(self)
        for row, todo in zip(self.row_frames, items):
            if todo is self.selected:
                self._tint(row, self.theme["select"])

    def _note(self, text):
        tk.Label(self.list_frame, text=text, fg="gray", font=self.ui_font()).pack(anchor="w", pady=8)

    def _draw_progress(self, done, total):
        self.progress.delete("all")
        width = int(self.progress.cget("width"))
        self.progress.create_rectangle(0, 0, width, 10, fill=self.theme["entry"], outline="")
        if total:
            self.progress.create_rectangle(0, 0, round(width * done / total), 10, fill="#43a047", outline="")

    def _show_reminder(self, items):
        for todo in items:
            done = todo["done"]
            tk.Label(
                self.list_frame,
                text=f"{todo['bullet']} {todo['text']}",
                font=self.ui_font(overstrike=done),
                fg="gray" if done else "black",
                anchor="w",
                justify="left",
                wraplength=280,
            ).pack(fill="x", pady=2, padx=(28 if todo["parent"] else 0, 0))

    def _build_row(self, todo):
        indent = 28 if todo["parent"] else 0
        row = tk.Frame(self.list_frame)
        row.pack(fill="x", pady=3, padx=(indent, 0))
        self.row_frames.append(row)

        handle = tk.Label(row, text="\u2261", cursor="fleur", fg="gray", font=self.ui_font(1))
        handle.pack(side="left", padx=(0, 4))
        handle.bind("<ButtonPress-1>", lambda e, t=todo, r=row: self.drag_start(t, r))
        handle.bind("<B1-Motion>", self.drag_motion)
        handle.bind("<ButtonRelease-1>", self.drag_drop)

        var = tk.BooleanVar(value=todo["done"])
        tk.Checkbutton(row, variable=var, command=lambda t=todo, v=var: self.toggle(t, v)).pack(side="left")

        body = tk.Frame(row)
        body.pack(side="left", fill="x", expand=True)
        line = tk.Frame(body)
        line.pack(fill="x")
        tk.Label(line, text=todo["bullet"], fg=PRIORITY_COLOURS.get(todo["priority"], "black"), font=self.ui_font()).pack(
            side="left"
        )
        text_label = tk.Label(
            line,
            text=todo["text"],
            font=self.ui_font(overstrike=todo["done"]),
            fg="gray" if todo["done"] else "black",
            anchor="w",
            justify="left",
            wraplength=300,
        )
        text_label.pack(side="left", fill="x", expand=True)
        self.text_labels[id(todo)] = text_label
        text_label.bind("<Button-1>", lambda e, t=todo, lbl=text_label: self.start_edit(t, lbl, e))
        self._meta_bar(body, todo)

        tk.Button(row, text="X", width=3, command=lambda t=todo: self.delete_confirm(t)).pack(side="right")
        tk.Button(row, text="Notes", command=lambda t=todo: self.toggle_notes(t)).pack(side="right", padx=(0, 4))
        tk.Button(row, text="Sub", command=lambda t=todo: self.add_sub(t)).pack(side="right", padx=(0, 4))
        tk.Button(row, text="Attach", command=lambda t=todo: self.pick_attachments(t)).pack(side="right", padx=(0, 4))
        if todo["attachments"]:
            clip = tk.Button(row, text=f"\U0001F4CE {len(todo['attachments'])}", relief="flat")
            clip.configure(command=lambda t=todo, b=clip: self.show_attachments(b, t))
            clip.pack(side="right", padx=(0, 4))
        _bind_all_children(row, "<Button-3>", lambda e, t=todo, lbl=text_label: self.show_menu(e, t, lbl))

        if todo["id"] in self.notes_open:
            self._build_notes(todo)

    def _meta_bar(self, parent, todo):
        today = date.today()
        age = (today - date.fromisoformat(todo["added"])).days
        parts = []
        if todo["done"] and todo["done_on"]:
            parts.append((f"Done {todo['done_on']}", "gray"))
        old = not todo["done"] and age > OLD_AGE_DAYS
        parts.append((f"Added {todo['added']} \u00b7 {age} days ago", "#e65100" if old else "gray"))
        if todo["due"]:
            due = date.fromisoformat(todo["due"])
            if todo["done"]:
                parts.append((f"Due {todo['due']}", "gray"))
            elif due < today:
                parts.append((f"Overdue: due {todo['due']}", "#d32f2f"))
            elif due == today:
                parts.append(("Due today", "#f57c00"))
            else:
                parts.append((f"Due {todo['due']}", "gray"))
        if todo["repeat"]:
            parts.append((f"Repeats {REPEAT_LABELS[todo['repeat']].lower()}", "gray"))
        if todo["pinned"]:
            parts.append(("Pinned", "#1976d2"))
        if todo["remind_at"] and not todo["done"]:
            parts.append(("Reminder sent" if todo["reminded"] else f"Remind at {todo['remind_at']}", "#1976d2"))
        for tag in todo["tags"]:
            parts.append((f"#{tag}", TAG_COLOURS[sum(map(ord, tag)) % len(TAG_COLOURS)]))
        meta = tk.Frame(parent)
        meta.pack(fill="x", anchor="w")
        for text, colour in parts:
            tk.Label(meta, text=text, fg=colour, font=self.ui_font(-2)).pack(side="left", padx=(0, 8))

    def _build_notes(self, todo):
        box = tk.Text(self.list_frame, height=3, wrap="word", font=self.ui_font())
        box.insert("1.0", todo["notes"])
        box.pack(fill="x", pady=(0, 6), padx=(44 + (28 if todo["parent"] else 0), 0))
        box.bind("<FocusOut>", lambda e, t=todo, w=box: self.save_notes(t, w))

    def show_menu(self, event, todo, label):
        items = [
            ("Tags...", lambda: self.edit_tags(todo)),
            ("Due date...", lambda: self.pick_due(todo)),
            ("Reminder...", lambda: self.set_reminder(todo)),
            ("sub", "Priority", [(name, lambda k=key: self.update_todo(todo, priority=k))
                                 for key, name in PRIORITY_LABELS.items()]),
            ("sub", "Repeat", [(name, lambda k=key: self.update_todo(todo, repeat=k))
                               for key, name in REPEAT_LABELS.items()]),
            ("Show/hide notes", lambda: self.toggle_notes(todo)),
            ("Unpin from top" if todo["pinned"] else "Pin to top", lambda: self.toggle_pin(todo)),
            ("sep",),
            ("sub", "Bullet style", [(glyph, lambda g=glyph: self.set_bullet(todo, g)) for glyph in BULLET_STYLES]),
            ("sep",),
            ("Make sub-bullet", lambda: self.indent(todo)),
            ("Move back to top level", lambda: self.outdent(todo)),
            ("Move to top", lambda: self.move_to_top(todo)),
        ]
        other_lists = [name for name in self.data["lists"] if name != self.current]
        if other_lists:
            items += [("sep",), ("sub", "Move to list", [(name, lambda n=name: self.move_to_list(todo, n))
                                                         for name in other_lists])]
        self.popup(event.x_root, event.y_root, items)

    def start_edit(self, todo, label, click=None):
        if self._active_edit is not None:
            self._active_edit[1](True)
            self.after_idle(lambda: self._edit_label(todo))
            return
        if click is not None:
            self._ignore_click = click.serial
        row = label.master
        entry = tk.Entry(row, font=self.ui_font())
        entry.insert(0, todo["text"])
        entry.pack(side="left", fill="x", expand=True, before=label)
        self._paint_one(entry)
        label.pack_forget()
        entry.focus_set()
        entry.select_range(0, "end")

        finished = {"value": False}

        def finish(save):
            if finished["value"]:
                return
            finished["value"] = True
            self._active_edit = None
            new_text = entry.get().strip()
            if not new_text and not todo["text"]:
                self.checkpoint()
                self.todos[:] = [t for t in self.todos if t is not todo]
                save_data(self.data, self.path)
            elif save and new_text and new_text != todo["text"]:
                self.checkpoint()
                todo["text"] = new_text
                save_data(self.data, self.path)
            self.refresh()

        self._active_edit = (entry, finish)
        entry.bind("<Return>", lambda e: finish(True))
        entry.bind("<Escape>", lambda e: finish(False))
        entry.bind("<FocusOut>", lambda e: finish(True))

    def _edit_label(self, todo):
        label = self.text_labels.get(id(todo))
        if label is not None and self._active_edit is None:
            self.start_edit(todo, label)

    def on_global_click(self, event):
        if self._active_edit is None or event.serial == self._ignore_click:
            return
        entry, finish = self._active_edit
        if event.widget is not entry:
            finish(True)

    # ----- drag to reorder -----

    def drag_start(self, todo, row):
        self.press_todo = todo
        self.drag_moved = False
        movable = self.sort_var.get() == "Manual order" and not todo["pinned"]
        self.drag_todo = todo if movable else None
        if self.drag_todo is not None:
            self._tint(row, self.theme["select"])

    def _drop_index(self):
        pointer_y = self.list_frame.winfo_pointery() - self.list_frame.winfo_rooty()
        index = sum(1 for row in self.row_frames if row.winfo_y() + row.winfo_height() / 2 < pointer_y)
        return max(index, sum(1 for t in self.row_items if t["pinned"]))

    def drag_motion(self, _event):
        if self.drag_todo is None:
            return
        self.drag_moved = True
        index = self._drop_index()
        if index < len(self.row_frames):
            y = self.row_frames[index].winfo_y()
        elif self.row_frames:
            last = self.row_frames[-1]
            y = last.winfo_y() + last.winfo_height()
        else:
            y = 0
        self.indicator.place(x=0, y=y, relwidth=1, height=4)
        self.indicator.lift()
        old = self.row_items.index(self.drag_todo)
        final = index - 1 if index > old else index
        self.status.config(
            text=f"Moving '{self.drag_todo['text']}' to position {final + 1} of {len(self.row_items)} (release to drop)",
            fg="#1976d2",
        )

    def drag_drop(self, _event=None):
        todo, self.press_todo = self.press_todo, None
        dragging, self.drag_todo = self.drag_todo, None
        self.indicator.place_forget()
        if todo is None:
            return
        if dragging is None or not self.drag_moved:
            self.select(todo)
            return
        old = self.row_items.index(todo)
        target = self._drop_index()
        if target > old:
            target -= 1
        if target == old:
            self.refresh()
            return
        self.checkpoint()
        rest = [t for t in self.row_items if t is not todo]
        self.todos[:] = [t for t in self.todos if t is not todo]
        if target < len(rest):
            self.todos.insert(self._pos(rest[target]), todo)
        elif rest:
            self.todos.insert(self._pos(rest[-1]) + 1, todo)
        else:
            self.todos.append(todo)
        self.save_and_refresh()


if __name__ == "__main__":
    TodoApp().mainloop()
