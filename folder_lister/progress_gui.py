import queue
import threading
import tkinter as tk
from tkinter import ttk, messagebox


class ProgressGUI:
    """A small window showing an indeterminate bar + live item count.

    `update(count)` is thread-safe (called from the scan worker).
    `finish(message)` ends the run and shows a final dialog.
    `run(worker)` starts the worker thread and enters the tk mainloop.
    """

    def __init__(self):
        self.root = tk.Tk()
        self.root.title("Folder Lister")
        self.root.geometry("380x130")
        self._q = queue.Queue()
        self.label = tk.Label(self.root, text="Starting…")
        self.label.pack(pady=12)
        self.bar = ttk.Progressbar(self.root, mode="indeterminate", length=320)
        self.bar.pack(pady=6)
        self.bar.start(12)

    def update(self, count):
        self._q.put(("count", count))

    def finish(self, message):
        self._q.put(("done", message))

    def _poll(self):
        try:
            while True:
                kind, val = self._q.get_nowait()
                if kind == "count":
                    self.label.config(text=f"Scanning… {val:,} items")
                elif kind == "done":
                    self.bar.stop()
                    self.label.config(text="Done.")
                    messagebox.showinfo("Folder Lister", val)
                    self.root.destroy()
                    return
        except queue.Empty:
            pass
        self.root.after(100, self._poll)

    def run(self, worker):
        self.root.after(100, self._poll)
        threading.Thread(target=worker, daemon=True).start()
        self.root.mainloop()
