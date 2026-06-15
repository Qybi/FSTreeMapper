import os
import sys
from datetime import datetime

from .models import Record, is_hidden_or_system


def _long(path):
    r"""On Windows, prefix with \\?\ so paths > 260 chars work."""
    if sys.platform == "win32":
        abspath = os.path.abspath(path)
        if not abspath.startswith("\\\\?\\"):
            return "\\\\?\\" + abspath
        return abspath
    return path


def scan(root, on_progress=None):
    """Walk `root` depth-first (folder row before its contents).

    Returns (records, skipped_count). `skipped_count` counts items that
    could not be accessed (permission / OS errors), not filtered hidden files.
    """
    records = []
    skipped = [0]
    counter = [0]

    def bump():
        counter[0] += 1
        if on_progress is not None:
            on_progress(counter[0])

    def walk(disp_path, depth):
        # Returns total bytes under disp_path (recursive).
        try:
            st = os.stat(_long(disp_path))
        except OSError:
            skipped[0] += 1
            return 0

        folder_rec = Record(
            name=os.path.basename(os.path.normpath(disp_path)) or disp_path,
            full_path=disp_path,
            type="Folder",
            size=0,
            modified=datetime.fromtimestamp(st.st_mtime),
            depth=depth,
            file_count=0,
            is_dir=True,
        )
        records.append(folder_rec)
        bump()

        try:
            entries = list(os.scandir(_long(disp_path)))
        except OSError:
            skipped[0] += 1
            return 0

        dirs, files = [], []
        for e in entries:
            try:
                if is_hidden_or_system(e):
                    continue
                if e.is_dir(follow_symlinks=False):
                    dirs.append(e)
                else:
                    files.append(e)
            except OSError:
                skipped[0] += 1

        folder_rec.file_count = len(dirs) + len(files)
        total = 0

        for f in sorted(files, key=lambda x: x.name.lower()):
            try:
                fst = f.stat(follow_symlinks=False)
            except OSError:
                skipped[0] += 1
                continue
            total += fst.st_size
            ext = os.path.splitext(f.name)[1].lower() or "(none)"
            records.append(Record(
                name=f.name,
                full_path=os.path.join(disp_path, f.name),
                type=ext,
                size=fst.st_size,
                modified=datetime.fromtimestamp(fst.st_mtime),
                depth=depth + 1,
                file_count=None,
                is_dir=False,
            ))
            bump()

        for d in sorted(dirs, key=lambda x: x.name.lower()):
            total += walk(os.path.join(disp_path, d.name), depth + 1)

        folder_rec.size = total
        return total

    walk(root, 0)
    return records, skipped[0]
