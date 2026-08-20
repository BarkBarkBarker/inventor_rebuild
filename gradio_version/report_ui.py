# report_ui.py
import queue
import threading
import traceback
import tkinter as tk
from tkinter import ttk
from tkinter import font as tkfont

_ui_queue = queue.Queue()
_ui_thread = None


def _create_table_window(root, title, headers, rows, row_colors=None):
    win = tk.Toplevel(root)
    win.title(title)
    win.geometry("1100x480")

    vsb = tk.Scrollbar(win, orient="vertical")
    hsb = tk.Scrollbar(win, orient="horizontal")

    tree = ttk.Treeview(
        win,
        columns=[str(i) for i in range(len(headers))],
        show="headings",
        yscrollcommand=vsb.set,
        xscrollcommand=hsb.set,
    )

    vsb.config(command=tree.yview)
    hsb.config(command=tree.xview)

    try:
        font = tkfont.nametofont("TkDefaultFont")
    except Exception:
        font = None

    for col, header in enumerate(headers):
        max_chars = len(str(header))
        for row in rows:
            if col < len(row):
                max_chars = max(max_chars, len(str(row[col])))

        chars = min(max_chars, 70)

        if font:
            width = font.measure("M") * (chars + 2)
        else:
            width = chars * 8

        width = max(80, width)
        width = min(560, width)

        tree.column(str(col), width=int(width), anchor="w")
        tree.heading(str(col), text=str(header))

    for idx, row in enumerate(rows):
        tag = f"row_{idx}"
        tree.insert("", "end", values=[str(x) for x in row], tags=(tag,))

        color = None
        if row_colors and idx < len(row_colors):
            color = row_colors[idx]

        if not color:
            continue

        if isinstance(color, (tuple, list)) and len(color) >= 2:
            tree.tag_configure(tag, background=str(color[0]), foreground=str(color[1]))
        else:
            tree.tag_configure(tag, background=str(color))

    tree.grid(row=0, column=0, sticky="nsew")
    vsb.grid(row=0, column=1, sticky="ns")
    hsb.grid(row=1, column=0, sticky="ew")

    win.grid_rowconfigure(0, weight=1)
    win.grid_columnconfigure(0, weight=1)

    win.lift()


def _ui_worker():
    root = tk.Tk()
    root.withdraw()

    def poll():
        stop = False

        try:
            while True:
                item = _ui_queue.get_nowait()

                if item is None:
                    stop = True
                    break

                action, args = item

                if action == "table":
                    try:
                        _create_table_window(root, *args)
                    except Exception:
                        traceback.print_exc()

        except queue.Empty:
            pass

        if stop:
            root.destroy()
        else:
            root.after(100, poll)

    root.after(100, poll)
    root.mainloop()


def _ensure_ui():
    global _ui_thread

    if _ui_thread is None or not _ui_thread.is_alive():
        _ui_thread = threading.Thread(target=_ui_worker, name="ReportUI", daemon=True)
        _ui_thread.start()


def show_table(title, headers, rows, row_colors=None):
    """
    Показать таблицу в отдельном окне, не блокируя основной поток.

    row_colors может быть списком:
      - '#RRGGBB'
      - ('#RRGGBB', '#RRGGBB')  # фон, текст
    """
    _ensure_ui()
    _ui_queue.put(("table", (title, headers, rows, row_colors)))


def stop_ui(timeout=2.0):
    global _ui_thread

    if _ui_thread is not None and _ui_thread.is_alive():
        _ui_queue.put(None)
        _ui_thread.join(timeout)