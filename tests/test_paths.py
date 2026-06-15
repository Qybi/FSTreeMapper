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
