import tkinter as tk
from tkinter import filedialog


def pick_folder():
    """Show a folder-selection dialog. Return the chosen path, or None if cancelled."""
    root = tk.Tk()
    root.withdraw()
    path = filedialog.askdirectory(title="Select folder to list")
    root.destroy()
    return path or None
