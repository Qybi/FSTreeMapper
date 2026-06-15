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
