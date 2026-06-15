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
