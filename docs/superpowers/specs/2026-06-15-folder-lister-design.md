# Folder Lister — Design Spec

**Date:** 2026-06-15
**Status:** Approved (brainstorm), pending implementation plan

## Purpose

A small Windows tool that scans a chosen folder tree and produces an Excel
(`.xlsx`) listing of every subfolder and file. Intended for non-technical office
staff to document folder contents and to ease manual search ("which folder
contains what"). Not a bloated app — one focused job.

## Users & Usage

- **User:** non-technical office person.
- **Launch:** double-click `FolderLister.exe`. No Python install required
  (packaged with PyInstaller).
- **Flow:** double-click → folder-picker dialog → progress window during scan →
  Excel file written automatically → "Done" message with saved location.

## Stack

- **Python 3**
- **openpyxl** — Excel output (row grouping/outline, autofilter, cell formats).
- **tkinter** (stdlib) — folder picker dialog + progress window.
- **PyInstaller** — build single-file `FolderLister.exe`.

## Components

Each unit has one clear purpose, communicates through a simple interface, and is
independently testable.

| Unit | Job | Depends on |
|------|-----|-----------|
| `picker` | Show tkinter dialog, return chosen directory path (or None if cancelled). | tkinter |
| `scanner` | Walk the tree depth-first via `os.scandir`, yield record objects, invoke a live-count callback. | os |
| `writer` | Build the `.xlsx` from a list of records: columns, outline grouping, autofilter, formats. | openpyxl |
| `progress_gui` | Window with progress indication + running item count; final "Done" message. | tkinter |
| `main` | Orchestrate flow, compute output path, handle errors. | all of the above |

## Data Flow

1. `picker` returns the target folder (exit if cancelled).
2. `scanner` walks the tree **depth-first** — emit a folder's row, then the rows
   for its contents — so Excel outline grouping nests correctly. Pushes live
   item count to `progress_gui` via callback.
3. Records collected into a list.
4. `writer` builds the workbook from the records.
5. Save **beside the executable** (the exe's folder when frozen, else the
   launching script's folder) as `<foldername>_listing_2026-06-15.xlsx`
   (date = run date). Fallback to Desktop if that location is not writable.
6. `progress_gui` shows "Done. Saved to <path>." plus any skipped-item count.

## Record / Columns

One row per filesystem item. Columns:

| Column | Meaning |
|--------|---------|
| Name | Item name. |
| Full path | Absolute path. |
| Type | `Folder` or file extension (e.g. `.pdf`, `.xlsx`). |
| Size | Files: bytes formatted human-readable (KB/MB/GB). Folders: recursive total size (accumulated during the walk — free since we traverse everything). |
| Modified | Last-modified timestamp, written as a real date value (sortable in Excel). |
| Depth | Nesting level relative to the scanned root (root = 0). |
| File count | Folders: number of items directly inside. Files: blank. |

Ordering: depth-first (folder, then its contents) so outline grouping is
coherent.

## Scope Controls

- **System / hidden files:** skipped (`.git`, `Thumbs.db`, `~$*` temp files,
  hidden/system-attribute entries).
- **Depth:** unlimited.
- **Folder exclusions:** none (no ignore-list).

## Excel Features

- **Row grouping by Depth** via `outline_level` — `+`/`−` controls to
  expand/collapse folders. `summaryBelow = False` so the folder (summary) row
  sits above its children.
- **Autofilter** on the header row.
- **Freeze panes** on the header row; header bold.
- **Folder rows** lightly shaded for visual distinction.
- **Size** human-readable text; **Modified** as a real Excel date.

## Error Handling

- **Permission denied** on a subfolder → skip it, increment skipped count,
  continue (no crash).
- **Path > 260 chars** (Windows limit) → use the `\\?\` long-path prefix; if it
  still fails, skip + count.
- **Output write blocked** (read-only / network-locked target) → fall back to
  saving on the Desktop and report the actual location in the Done message.
- **Skipped items** → footer note in the Excel sheet + count shown in the Done
  dialog (e.g. "scanned 12,340, skipped 7 (no access)").
- **Empty folder** → still produce a file with the header row only.

## Testing

- **Unit — `scanner`:** build a temp fixture tree (known dirs/files); assert
  records, depth values, direct-child counts, recursive folder size, and that
  system/hidden files are skipped.
- **Unit — `writer`:** write to a temp `.xlsx`, reopen with openpyxl, assert cell
  contents, outline levels, autofilter present, header frozen.
- **Edge cases:** simulated permission error, long path, empty directory.
- **Manual:** build the exe and run against a real office share.

## Out of Scope (YAGNI)

- File owner/author lookup, created date, MIME detection.
- Configurable exclude lists / depth caps.
- Scheduling, watching, or incremental re-scan.
- Output formats other than `.xlsx`.
