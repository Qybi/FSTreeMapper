import os
import sys


def app_dir():
    """Directory the app lives in: the exe's folder when frozen (PyInstaller),
    else the launching script's folder when run from source."""
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(sys.argv[0]))


def output_path(target, today, base_dir):
    """Path for the .xlsx, written into `base_dir`, named after the scanned folder."""
    name = os.path.basename(os.path.normpath(target)) or "listing"
    return os.path.join(base_dir, f"{name}_listing_{today}.xlsx")


def desktop_path(name, today):
    """Fallback path on the user's Desktop."""
    desktop = os.path.join(os.path.expanduser("~"), "Desktop")
    return os.path.join(desktop, f"{name}_listing_{today}.xlsx")
