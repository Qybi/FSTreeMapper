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
