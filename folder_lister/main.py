import os
from datetime import date

from .picker import pick_folder
from .progress_gui import ProgressGUI
from .scanner import scan
from .writer import write_workbook
from .paths import output_path, desktop_path, app_dir


def run():
    target = pick_folder()
    if not target:
        return

    today = date.today().isoformat()
    name = os.path.basename(os.path.normpath(target)) or "listing"
    gui = ProgressGUI()

    def worker():
        records, skipped = scan(target, on_progress=gui.update)
        out = output_path(target, today, app_dir())
        try:
            write_workbook(records, out, skipped)
        except OSError:
            out = desktop_path(name, today)
            write_workbook(records, out, skipped)
        msg = f"Done. Saved to:\n{out}\n\nScanned {len(records):,} items"
        if skipped:
            msg += f", skipped {skipped}"
        gui.finish(msg + ".")

    gui.run(worker)
