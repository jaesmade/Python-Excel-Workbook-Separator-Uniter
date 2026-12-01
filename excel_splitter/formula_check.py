"""Detect formulas before Excel readers discard their expressions."""

import os
import struct

import xlrd
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from xlrd.biffh import XL_EOF, XL_FORMULA_OPCODES
from xlrd.book import Book, bofcodes


def formula_cell(file_path, sheet_name):
    """Return the first formula's coordinate in a worksheet, or None.

    xlrd exposes only cached values, so legacy files need a BIFF record scan.
    Fail closed if the workbook stream cannot be inspected reliably.
    """
    if os.path.splitext(file_path)[1].lower() != ".xls":
        workbook = load_workbook(file_path, read_only=True, data_only=False)
        try:
            sheet = workbook[sheet_name]
            # Worksheet dimensions can be stale; pandas also ignores them.
            sheet.reset_dimensions()
            for row in sheet.iter_rows():
                for cell in row:
                    if cell.data_type == "f":
                        return cell.coordinate
        finally:
            workbook.close()
        return None

    with xlrd.open_workbook(file_path, on_demand=True) as workbook:
        sheet_index = workbook.sheet_names().index(sheet_name)
        if workbook.biff_version <= 40:
            # These files hold a single worksheet that starts at the beginning
            # of the BIFF stream. xlrd releases that stream after eager loading.
            with Book() as stream:
                stream.biff2_8_load(filename=file_path)
                return _biff_formula_cell(stream.mem, stream.base, stream.base + stream.stream_len)
        if workbook.biff_version >= 50 and workbook.mem is not None:
            return _biff_formula_cell(
                workbook.mem, workbook._sh_abs_posn[sheet_index], workbook.base + workbook.stream_len
            )
        raise ValueError("This older .xls format cannot be checked for formulas. Save it as .xlsx first.")


def _biff_formula_cell(stream, position, end):
    depth = 0
    while position + 4 <= end:
        opcode, length = struct.unpack_from("<HH", stream, position)
        position += 4
        if position + length > end:
            break
        if opcode in bofcodes:
            depth += 1
        elif opcode == XL_EOF:
            depth -= 1
            if depth == 0:
                return None
        elif depth == 1 and opcode in XL_FORMULA_OPCODES:
            if length < 4:
                break
            row, column = struct.unpack_from("<HH", stream, position)
            return f"{get_column_letter(column + 1)}{row + 1}"
        position += length
    raise ValueError("This .xls worksheet could not be checked for formulas. Save it as .xlsx first.")
