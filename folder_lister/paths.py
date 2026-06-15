import os


def output_path(target, today):
    """Path for the .xlsx written beside the scanned folder."""
    norm = os.path.normpath(target)
    name = os.path.basename(norm) or "listing"
    parent = os.path.dirname(norm)
    return os.path.join(parent, f"{name}_listing_{today}.xlsx")


def desktop_path(name, today):
    """Fallback path on the user's Desktop."""
    desktop = os.path.join(os.path.expanduser("~"), "Desktop")
    return os.path.join(desktop, f"{name}_listing_{today}.xlsx")
