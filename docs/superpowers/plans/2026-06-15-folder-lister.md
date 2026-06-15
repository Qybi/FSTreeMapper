# Folder Lister Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** A double-click Windows `.exe` that scans a chosen folder tree and writes an Excel listing of every subfolder and file, for non-technical office staff to document and search folder contents.

**Architecture:** Pure-logic core (`sizefmt`, `models`, `scanner`, `writer`, `paths`) is fully unit-tested. A thin tkinter shell (`picker`, `progress_gui`, `main`) wires it to a GUI and is manually tested. Scan runs in a worker thread; the GUI polls a queue for live progress. Output is an `.xlsx` with Excel outline grouping by depth, autofilter, and a frozen header.

**Tech Stack:** Python 3, `openpyxl` (Excel), `tkinter` (stdlib GUI), `pytest` (tests), `PyInstaller` (single-file exe).

**Prerequisites for the executor:** Python 3.9+ on PATH, `pip`. Run all commands from the repo root `C:\Users\raffaele.trivillin\DEV\Pers-projects\folder-lister`. On Windows use the Bash tool for `pytest`/`git` or PowerShell equivalents.

---

## Task 1: Project scaffold

**Files:**
- Create: `folder_lister/__init__.py` (empty)
- Create: `requirements.txt`
- Create: `pytest.ini`
- Create: `.gitignore`

- [ ] **Step 1: Create package marker**

Create empty file `folder_lister/__init__.py` (no content).

- [ ] **Step 2: Create `requirements.txt`**

```
openpyxl>=3.1
```

- [ ] **Step 3: Create `pytest.ini`**

```ini
[pytest]
testpaths = tests
```

- [ ] **Step 4: Create `.gitignore`**

```
__pycache__/
*.pyc
build/
dist/
*.spec
.pytest_cache/
*_listing_*.xlsx
```

- [ ] **Step 5: Install deps**

Run: `pip install -r requirements.txt pytest`
Expected: openpyxl + pytest installed (or "already satisfied").

- [ ] **Step 6: Init git and commit**

```bash
git init
git add .
git commit -m "chore: project scaffold"
```

---

## Task 2: Human-readable size formatter

**Files:**
- Create: `folder_lister/sizefmt.py`
- Test: `tests/test_sizefmt.py`

- [ ] **Step 1: Write the failing test**

`tests/test_sizefmt.py`:

```python
from folder_lister.sizefmt import human_size


def test_bytes():
    assert human_size(0) == "0 B"
    assert human_size(500) == "500 B"


def test_kb():
    assert human_size(1024) == "1.0 KB"
    assert human_size(1536) == "1.5 KB"


def test_mb_gb():
    assert human_size(1048576) == "1.0 MB"
    assert human_size(5 * 1024 ** 3) == "5.0 GB"
```

- [ ] **Step 2: Run test to verify it fails**

Run: `python -m pytest tests/test_sizefmt.py -v`
Expected: FAIL — `ModuleNotFoundError: No module named 'folder_lister.sizefmt'`

- [ ] **Step 3: Write minimal implementation**

`folder_lister/sizefmt.py`:

```python
def human_size(n):
    """Format a byte count as a short human-readable string."""
    n = float(n)
    for unit in ("B", "KB", "MB", "GB", "TB"):
        if n < 1024 or unit == "TB":
            if unit == "B":
                return f"{int(n)} {unit}"
            return f"{n:.1f} {unit}"
        n /= 1024
```

- [ ] **Step 4: Run test to verify it passes**

Run: `python -m pytest tests/test_sizefmt.py -v`
Expected: PASS (3 passed)

- [ ] **Step 5: Commit**

```bash
git add folder_lister/sizefmt.py tests/test_sizefmt.py
git commit -m "feat: human-readable size formatter"
```

---

## Task 3: Record model + system/hidden file detection

**Files:**
- Create: `folder_lister/models.py`
- Test: `tests/test_models.py`

- [ ] **Step 1: Write the failing test**

`tests/test_models.py`:

```python
import os
from folder_lister.models import Record, is_hidden_or_system


def test_record_fields():
    from datetime import datetime
    r = Record(
        name="a.txt", full_path="/x/a.txt", type=".txt", size=3,
        modified=datetime(2026, 1, 1), depth=1, file_count=None, is_dir=False,
    )
    assert r.name == "a.txt"
    assert r.file_count is None
    assert r.is_dir is False


def test_skip_dotfiles_and_temp(tmp_path):
    (tmp_path / ".hidden").write_text("x")
    (tmp_path / "~$doc.docx").write_text("x")
    (tmp_path / "Thumbs.db").write_text("x")
    (tmp_path / "keep.txt").write_text("x")
    skipped = set()
    kept = set()
    with os.scandir(tmp_path) as it:
        for e in it:
            (skipped if is_hidden_or_system(e) else kept).add(e.name)
    assert kept == {"keep.txt"}
    assert {".hidden", "~$doc.docx", "Thumbs.db"} <= skipped
```

- [ ] **Step 2: Run test to verify it fails**

Run: `python -m pytest tests/test_models.py -v`
Expected: FAIL — `ModuleNotFoundError: No module named 'folder_lister.models'`

- [ ] **Step 3: Write minimal implementation**

`folder_lister/models.py`:

```python
from dataclasses import dataclass
from datetime import datetime
from typing import Optional


@dataclass
class Record:
    name: str
    full_path: str
    type: str            # "Folder" or extension like ".pdf" / "(none)"
    size: int            # bytes; folders carry recursive total
    modified: datetime
    depth: int           # root = 0
    file_count: Optional[int]  # folders: direct child count; files: None
    is_dir: bool


_SKIP_NAMES = {"Thumbs.db", "desktop.ini"}
_FILE_ATTRIBUTE_HIDDEN = 0x2
_FILE_ATTRIBUTE_SYSTEM = 0x4


def is_hidden_or_system(entry) -> bool:
    """True if a DirEntry is a hidden/system/temp item that should be skipped."""
    name = entry.name
    if name.startswith(".") or name.startswith("~$"):
        return True
    if name in _SKIP_NAMES:
        return True
    try:
        attrs = entry.stat(follow_symlinks=False).st_file_attributes
        if attrs & (_FILE_ATTRIBUTE_HIDDEN | _FILE_ATTRIBUTE_SYSTEM):
            return True
    except (AttributeError, OSError):
        pass  # st_file_attributes only exists on Windows
    return False
```

- [ ] **Step 4: Run test to verify it passes**

Run: `python -m pytest tests/test_models.py -v`
Expected: PASS (2 passed)

- [ ] **Step 5: Commit**

```bash
git add folder_lister/models.py tests/test_models.py
git commit -m "feat: Record model and hidden/system file detection"
```

---

## Task 4: Tree scanner

**Files:**
- Create: `folder_lister/scanner.py`
- Test: `tests/test_scanner.py`

- [ ] **Step 1: Write the failing test**

`tests/test_scanner.py`:

```python
from folder_lister.scanner import scan


def build_tree(tmp_path):
    # root/a.txt ("abc"=3B), root/sub/b.txt ("bb"=2B), plus skipped items
    (tmp_path / "a.txt").write_text("abc")
    sub = tmp_path / "sub"
    sub.mkdir()
    (sub / "b.txt").write_text("bb")
    (tmp_path / ".hidden").write_text("zzz")
    (tmp_path / "~$tmp.docx").write_text("zzz")
    return tmp_path


def test_scan_structure_and_order(tmp_path):
    build_tree(tmp_path)
    records, skipped = scan(str(tmp_path))
    assert skipped == 0
    # Order: root, a.txt (file before dir, alpha), sub, b.txt
    names = [r.name for r in records]
    assert names == [tmp_path.name, "a.txt", "sub", "b.txt"]


def test_scan_fields(tmp_path):
    build_tree(tmp_path)
    records, _ = scan(str(tmp_path))
    by_name = {r.name: r for r in records}

    root = by_name[tmp_path.name]
    assert root.is_dir and root.depth == 0
    assert root.file_count == 2      # a.txt + sub
    assert root.size == 5            # 3 + 2 recursive

    a = by_name["a.txt"]
    assert not a.is_dir and a.depth == 1 and a.size == 3 and a.type == ".txt"
    assert a.file_count is None

    sub = by_name["sub"]
    assert sub.is_dir and sub.depth == 1 and sub.file_count == 1 and sub.size == 2

    b = by_name["b.txt"]
    assert b.depth == 2 and b.size == 2


def test_progress_callback(tmp_path):
    build_tree(tmp_path)
    seen = []
    scan(str(tmp_path), on_progress=lambda c: seen.append(c))
    assert seen == [1, 2, 3, 4]  # one bump per emitted record
```

- [ ] **Step 2: Run test to verify it fails**

Run: `python -m pytest tests/test_scanner.py -v`
Expected: FAIL — `ModuleNotFoundError: No module named 'folder_lister.scanner'`

- [ ] **Step 3: Write minimal implementation**

`folder_lister/scanner.py`:

```python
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
```

- [ ] **Step 4: Run test to verify it passes**

Run: `python -m pytest tests/test_scanner.py -v`
Expected: PASS (3 passed)

- [ ] **Step 5: Commit**

```bash
git add folder_lister/scanner.py tests/test_scanner.py
git commit -m "feat: depth-first tree scanner with recursive sizes"
```

---

## Task 5: Excel writer

**Files:**
- Create: `folder_lister/writer.py`
- Test: `tests/test_writer.py`

- [ ] **Step 1: Write the failing test**

`tests/test_writer.py`:

```python
from datetime import datetime
from openpyxl import load_workbook

from folder_lister.models import Record
from folder_lister.writer import write_workbook, HEADERS


def sample_records():
    return [
        Record("root", "/root", "Folder", 5, datetime(2026, 1, 1), 0, 2, True),
        Record("a.txt", "/root/a.txt", ".txt", 3, datetime(2026, 1, 2), 1, None, False),
        Record("sub", "/root/sub", "Folder", 2, datetime(2026, 1, 3), 1, 1, True),
    ]


def test_headers_and_freeze(tmp_path):
    out = tmp_path / "out.xlsx"
    write_workbook(sample_records(), str(out))
    ws = load_workbook(out).active
    assert [ws.cell(row=1, column=c + 1).value for c in range(len(HEADERS))] == HEADERS
    assert ws.freeze_panes == "A2"
    assert ws.auto_filter.ref is not None


def test_rows_and_outline(tmp_path):
    out = tmp_path / "out.xlsx"
    write_workbook(sample_records(), str(out))
    ws = load_workbook(out).active
    # Row 2 = root folder, depth 0 -> outline 0; row 4 = sub, depth 1 -> outline 1
    assert ws.cell(row=2, column=1).value == "root"
    assert ws.cell(row=2, column=3).value == "Folder"
    assert ws.cell(row=4, column=1).value == "sub"
    assert ws.row_dimensions[4].outline_level == 1
    assert ws.sheet_properties.outlinePr.summaryBelow is False


def test_skipped_footer(tmp_path):
    out = tmp_path / "out.xlsx"
    write_workbook(sample_records(), str(out), skipped=3)
    ws = load_workbook(out).active
    text = " ".join(str(c.value) for row in ws.iter_rows() for c in row if c.value)
    assert "3 item(s) skipped" in text
```

- [ ] **Step 2: Run test to verify it fails**

Run: `python -m pytest tests/test_writer.py -v`
Expected: FAIL — `ModuleNotFoundError: No module named 'folder_lister.writer'`

- [ ] **Step 3: Write minimal implementation**

`folder_lister/writer.py`:

```python
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

from .sizefmt import human_size

HEADERS = ["Name", "Full path", "Type", "Size", "Modified", "Depth", "File count"]
_MAX_OUTLINE = 7  # Excel's hard limit on outline levels
_WIDTHS = [30, 60, 10, 12, 18, 7, 11]


def write_workbook(records, out_path, skipped=0):
    """Write `records` to an .xlsx with outline grouping, autofilter, frozen header."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Listing"

    bold = Font(bold=True)
    for col, title in enumerate(HEADERS, start=1):
        ws.cell(row=1, column=col, value=title).font = bold

    folder_fill = PatternFill(start_color="FFF2F2F2",
                              end_color="FFF2F2F2", fill_type="solid")

    r = 2
    for rec in records:
        ws.cell(row=r, column=1, value=rec.name)
        ws.cell(row=r, column=2, value=rec.full_path)
        ws.cell(row=r, column=3, value="Folder" if rec.is_dir else rec.type)
        ws.cell(row=r, column=4, value=human_size(rec.size))
        mcell = ws.cell(row=r, column=5, value=rec.modified)
        mcell.number_format = "yyyy-mm-dd hh:mm"
        ws.cell(row=r, column=6, value=rec.depth)
        ws.cell(row=r, column=7, value=rec.file_count)

        ws.row_dimensions[r].outline_level = min(rec.depth, _MAX_OUTLINE)

        if rec.is_dir:
            for col in range(1, len(HEADERS) + 1):
                ws.cell(row=r, column=col).fill = folder_fill
        r += 1

    last = max(r - 1, 1)
    ws.sheet_properties.outlinePr.summaryBelow = False  # folder row sits above children
    ws.auto_filter.ref = f"A1:{get_column_letter(len(HEADERS))}{last}"
    ws.freeze_panes = "A2"

    for i, w in enumerate(_WIDTHS, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    if skipped:
        ws.cell(row=last + 2, column=1,
                value=f"Note: {skipped} item(s) skipped (no access / error).").font = Font(italic=True)

    wb.save(out_path)
```

- [ ] **Step 4: Run test to verify it passes**

Run: `python -m pytest tests/test_writer.py -v`
Expected: PASS (3 passed)

- [ ] **Step 5: Commit**

```bash
git add folder_lister/writer.py tests/test_writer.py
git commit -m "feat: Excel writer with outline grouping and autofilter"
```

---

## Task 6: Output path helpers

**Files:**
- Create: `folder_lister/paths.py`
- Test: `tests/test_paths.py`

- [ ] **Step 1: Write the failing test**

`tests/test_paths.py`:

```python
import os
from folder_lister.paths import output_path, desktop_path


def test_output_path_beside_target():
    target = os.path.join("base", "MyFolder")
    expected = os.path.join("base", "MyFolder_listing_2026-06-15.xlsx")
    assert output_path(target, "2026-06-15") == expected


def test_output_path_trailing_sep():
    target = os.path.join("base", "MyFolder") + os.sep
    expected = os.path.join("base", "MyFolder_listing_2026-06-15.xlsx")
    assert output_path(target, "2026-06-15") == expected


def test_desktop_path():
    p = desktop_path("MyFolder", "2026-06-15")
    assert p.endswith(os.path.join("Desktop", "MyFolder_listing_2026-06-15.xlsx"))
```

- [ ] **Step 2: Run test to verify it fails**

Run: `python -m pytest tests/test_paths.py -v`
Expected: FAIL — `ModuleNotFoundError: No module named 'folder_lister.paths'`

- [ ] **Step 3: Write minimal implementation**

`folder_lister/paths.py`:

```python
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
```

- [ ] **Step 4: Run test to verify it passes**

Run: `python -m pytest tests/test_paths.py -v`
Expected: PASS (3 passed)

- [ ] **Step 5: Commit**

```bash
git add folder_lister/paths.py tests/test_paths.py
git commit -m "feat: output path helpers with desktop fallback"
```

---

## Task 7: Folder picker (manual test)

**Files:**
- Create: `folder_lister/picker.py`

- [ ] **Step 1: Write implementation**

`folder_lister/picker.py`:

```python
import tkinter as tk
from tkinter import filedialog


def pick_folder():
    """Show a folder-selection dialog. Return the chosen path, or None if cancelled."""
    root = tk.Tk()
    root.withdraw()
    path = filedialog.askdirectory(title="Select folder to list")
    root.destroy()
    return path or None
```

- [ ] **Step 2: Manual smoke test**

Run: `python -c "from folder_lister.picker import pick_folder; print(pick_folder())"`
Expected: a folder dialog opens; selecting a folder prints its path, Cancel prints `None`.

- [ ] **Step 3: Commit**

```bash
git add folder_lister/picker.py
git commit -m "feat: tkinter folder picker"
```

---

## Task 8: Progress GUI (manual test)

**Files:**
- Create: `folder_lister/progress_gui.py`

- [ ] **Step 1: Write implementation**

`folder_lister/progress_gui.py`:

```python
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
```

- [ ] **Step 2: Manual smoke test**

Run:

```bash
python -c "import time; from folder_lister.progress_gui import ProgressGUI; g=ProgressGUI(); g.run(lambda: (time.sleep(0.5), [g.update(i) for i in range(0,300,50)], g.finish('Done. 300 items.')))"
```

Expected: window shows a moving bar and rising count, then a "Done. 300 items." dialog; closing it exits.

- [ ] **Step 3: Commit**

```bash
git add folder_lister/progress_gui.py
git commit -m "feat: threaded progress GUI"
```

---

## Task 9: Orchestration + entry point

**Files:**
- Create: `folder_lister/main.py`
- Create: `folder_lister/__main__.py`
- Create: `run_app.py`

- [ ] **Step 1: Write `main.py`**

`folder_lister/main.py`:

```python
import os
from datetime import date

from .picker import pick_folder
from .progress_gui import ProgressGUI
from .scanner import scan
from .writer import write_workbook
from .paths import output_path, desktop_path


def run():
    target = pick_folder()
    if not target:
        return

    today = date.today().isoformat()
    name = os.path.basename(os.path.normpath(target)) or "listing"
    gui = ProgressGUI()

    def worker():
        records, skipped = scan(target, on_progress=gui.update)
        out = output_path(target, today)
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
```

- [ ] **Step 2: Write `folder_lister/__main__.py`**

```python
from .main import run

if __name__ == "__main__":
    run()
```

- [ ] **Step 3: Write `run_app.py` (PyInstaller entry)**

`run_app.py`:

```python
from folder_lister.main import run

if __name__ == "__main__":
    run()
```

- [ ] **Step 4: Manual end-to-end test**

Run: `python run_app.py`
Expected: folder dialog → progress window → an `.xlsx` named `<folder>_listing_<today>.xlsx` appears beside the chosen folder → "Done" dialog states the saved path and counts. Open the file: header frozen, autofilter present, `+`/`−` outline controls collapse folders, folder rows shaded.

- [ ] **Step 5: Commit**

```bash
git add folder_lister/main.py folder_lister/__main__.py run_app.py
git commit -m "feat: orchestration and entry point"
```

---

## Task 10: Build exe + README

**Files:**
- Create: `README.md`

- [ ] **Step 1: Write `README.md`**

```markdown
# Folder Lister

Scans a folder tree and writes an Excel listing of every subfolder and file.

## For office users
Double-click `FolderLister.exe`, pick a folder. An Excel file named
`<folder>_listing_<date>.xlsx` is saved next to that folder. Use the `+`/`-`
controls to fold/unfold folders, or the column filters to search.

## Run from source
```
pip install -r requirements.txt
python run_app.py
```

## Run tests
```
pip install pytest
python -m pytest -v
```

## Build the exe
```
pip install pyinstaller
pyinstaller --onefile --windowed --name FolderLister run_app.py
```
The exe lands in `dist/FolderLister.exe`.
```

- [ ] **Step 2: Run full test suite**

Run: `python -m pytest -v`
Expected: all tests pass (sizefmt, models, scanner, writer, paths).

- [ ] **Step 3: Build the exe**

Run: `pip install pyinstaller && pyinstaller --onefile --windowed --name FolderLister run_app.py`
Expected: `dist/FolderLister.exe` created, no errors.

- [ ] **Step 4: Manual test the exe**

Double-click `dist/FolderLister.exe`. Pick a small folder. Confirm the dialog flow and the `.xlsx` output as in Task 9 Step 4.

- [ ] **Step 5: Commit**

```bash
git add README.md
git commit -m "docs: README and build instructions"
```

---

## Self-Review Notes

- **Spec coverage:** launch=exe (Task 9/10), folder picker (7), depth-first scan + recursive size + skip hidden (4), columns Name/Path/Type/Size/Modified/Depth/FileCount (4+5), outline grouping + autofilter + freeze + shaded folders (5), save beside target + desktop fallback (6+9), progress GUI (8), error handling permission/long-path/skipped-footer (4+5+9), tests (2–6). All covered.
- **Long paths:** handled in `scanner._long`; display paths stay clean because joins use `disp_path` + `e.name`, never the prefixed path.
- **Size sortable?** Spec chose human-readable text — sorting the Size column is lexical, not numeric. Accepted per spec; revisit only if users complain.
- **Outline depth > 7:** capped at Excel's max of 7 via `min(depth, _MAX_OUTLINE)`.
```
