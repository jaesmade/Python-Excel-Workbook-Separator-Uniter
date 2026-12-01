"""Write the worksheet index and row totals for a completed export."""

from struct import pack
from uuid import UUID

import xlwt
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import quote_sheetname
from openpyxl.worksheet.hyperlink import Hyperlink

from .formatting import NAVY
from .utils import sanitize_sheet_name


EXPORT_SUMMARY_MARKER = "_ExcelArranger_ExportSummary_v1"
_MAX_LINKS_PER_SHEET = 65_530
_MAX_CELL_LENGTH = 32_767
_COLUMN_WIDTHS = (48, 16, 34)
_HLINK_CLSID = UUID("79eac9d0-baf9-11ce-8c82-00aa004ba90b").bytes_le


def append_export_summary(workbook, groups, exported_rows, left_out_rows, *, legacy=False):
    """Append the summary after the group worksheets and return its first tab name."""
    used_names = {title for title, _, _ in groups}
    headings = (
        ("Rows exported", exported_rows, None, EXPORT_SUMMARY_MARKER),
        ("Rows left out", left_out_rows),
        (),
        ("Group", "Rows", "Worksheet"),
    )
    write_summary = _write_legacy_summary if legacy else _write_xlsx_summary
    first_title = None
    for start in range(0, len(groups), _MAX_LINKS_PER_SHEET):
        title = sanitize_sheet_name("Export Summary", used_names)
        if first_title is None:
            first_title = title
        page = groups[start:start + _MAX_LINKS_PER_SHEET]
        write_summary(workbook, title, headings, page)
    return first_title


def _summary_rows(groups):
    for title, group_key, rows in groups:
        label = " - ".join(group_key)
        if len(label) > _MAX_CELL_LENGTH:
            label = label[:_MAX_CELL_LENGTH - 3] + "..."
        yield label, len(rows), title, f"{quote_sheetname(title)}!A1"


def _write_xlsx_summary(workbook, title, headings, groups):
    sheet = workbook.create_sheet(title)
    sheet.calculate_dimension = lambda: f"A1:D{len(headings) + len(groups)}"
    sheet.sheet_view.showGridLines = False
    sheet.freeze_panes = "A5"
    for column, width in zip("ABC", _COLUMN_WIDTHS):
        sheet.column_dimensions[column].width = width
    sheet.column_dimensions["D"].hidden = True

    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor=NAVY)
    for row in headings[:-1]:
        sheet.append(row)
    header_cells = []
    for heading in headings[-1]:
        cell = WriteOnlyCell(sheet, value=heading)
        cell.font = header_font
        cell.fill = header_fill
        header_cells.append(cell)
    sheet.append(header_cells)

    for label, count, target, location in _summary_rows(groups):
        group = WriteOnlyCell(sheet, value=label.replace("\r\n", "\n").replace("\r", "\n"))
        group.data_type = "s"
        link = WriteOnlyCell(sheet, value=target)
        link.data_type = "s"
        link.hyperlink = Hyperlink(ref="", location=location)
        link.style = "Hyperlink"
        sheet.append((group, count, link))
    sheet.close()


def _write_legacy_summary(workbook, title, headings, groups):
    sheet = workbook.add_sheet(title)
    sheet.show_grid = False
    sheet.panes_frozen = True
    sheet.horz_split_pos = len(headings)
    for column, width in enumerate(_COLUMN_WIDTHS):
        sheet.col(column).width = width * 256
    sheet.col(3).hidden = True
    header_style = xlwt.easyxf("font: bold on, colour white; pattern: pattern solid, fore_colour 33;")
    link_style = xlwt.easyxf("font: colour blue, underline single;")

    for row_index, row in enumerate(headings):
        for column, value in enumerate(row):
            if row_index == len(headings) - 1:
                sheet.write(row_index, column, value, header_style)
            else:
                sheet.write(row_index, column, value)

    links = []
    for row, (label, count, target, location) in enumerate(_summary_rows(groups), start=len(headings)):
        sheet.write(row, 0, label)
        sheet.write(row, 1, count)
        sheet.write(row, 2, target, link_style)

        # BIFF8 HLink uses a zero-based cell range and a UTF-16 location.
        # Stream version 2 and flag 0x08 specify an internal worksheet link.
        destination = (location + "\0").encode("utf-16-le")
        data = pack("<4H16s3I", row, row, 2, 2, _HLINK_CLSID, 2, 0x08, len(destination) // 2) + destination
        links.append(pack("<HH", 0x01B8, len(data)) + data)

    # xlwt has no hyperlink API. Add the records before the worksheet EOF.
    get_biff_data = sheet.get_biff_data

    def get_biff_data_with_links():
        data = get_biff_data()
        return b"".join((data[:-4], *links, data[-4:]))

    sheet.get_biff_data = get_biff_data_with_links
