import os
from folder_lister.paths import output_path, desktop_path, app_dir


def test_output_path_in_base_dir():
    target = os.path.join("scanned", "MyFolder")
    expected = os.path.join("outdir", "MyFolder_listing_2026-06-15.xlsx")
    assert output_path(target, "2026-06-15", "outdir") == expected


def test_output_path_trailing_sep():
    target = os.path.join("scanned", "MyFolder") + os.sep
    expected = os.path.join("outdir", "MyFolder_listing_2026-06-15.xlsx")
    assert output_path(target, "2026-06-15", "outdir") == expected


def test_desktop_path():
    p = desktop_path("MyFolder", "2026-06-15")
    assert p.endswith(os.path.join("Desktop", "MyFolder_listing_2026-06-15.xlsx"))


def test_app_dir_frozen(monkeypatch):
    monkeypatch.setattr("sys.frozen", True, raising=False)
    monkeypatch.setattr("sys.executable", os.path.join("X", "tools", "FolderLister.exe"))
    assert app_dir() == os.path.abspath(os.path.join("X", "tools"))


def test_app_dir_source(monkeypatch):
    monkeypatch.delattr("sys.frozen", raising=False)
    monkeypatch.setattr("sys.argv", [os.path.join("Y", "app", "run_app.py")])
    assert app_dir() == os.path.abspath(os.path.join("Y", "app"))
