"""Workbook summaries reconcile exported rows and link to their actual tabs."""

import pandas as pd
import pytest
import xlrd
from openpyxl import load_workbook

from excel_splitter.core import ALL_SHEETS, SORT_COUNT_DESCENDING, split_input_tables, split_workbooks


@pytest.mark.parametrize("extension", ["xlsx", "xls"])
def test_summary_links_each_exported_group_and_counts_rows(tmp_path, extension):
    source = pd.DataFrame({
        "Department": ["A/B", "A:B", "A:B", "O'Neil", "export summary", "=1+1", "Excluded", "Excluded", None],
    })
    selected = {("A/B",), ("A:B",), ("O'Neil",), ("export summary",), ("=1+1",)}
    output = tmp_path / f"out.{extension}"

    result = split_input_tables(
        [("Staff", source)], "Department", None, str(output), selected,
        sort_mode=SORT_COUNT_DESCENDING,
    )

    expected_rows = [
        ("Rows exported", 6),
        ("Rows left out", 2),
        (),
        ("Group", "Rows", "Worksheet"),
        ("A:B", 2, "A-B"),
        ("A/B", 1, "A-B - 2"),
        ("O'Neil", 1, "O'Neil"),
        ("export summary", 1, "export summary"),
        ("=1+1", 1, "=1+1"),
    ]
    expected_locations = ["'A-B'!A1", "'A-B - 2'!A1", "'O''Neil'!A1", "'export summary'!A1", "'=1+1'!A1"]
    expected_tabs = ["A-B", "A-B - 2", "O'Neil", "export summary", "=1+1", "Export Summary - 2"]

    if extension == "xls":
        with xlrd.open_workbook(output, formatting_info=True) as workbook:
            assert workbook.sheet_names() == expected_tabs
            summary = workbook.sheet_by_name("Export Summary - 2")
            assert summary.colinfo_map[3].hidden
            actual_rows = [summary.row_values(i, end_colx=3) for i in range(summary.nrows)]
            links = [summary.hyperlink_map[(i, 2)] for i in range(4, 9)]
            assert all(link.type == "workbook" for link in links)
            assert [link.textmark for link in links] == expected_locations
    else:
        workbook = load_workbook(output)
        try:
            assert workbook.sheetnames == expected_tabs
            summary = workbook["Export Summary - 2"]
            assert summary.column_dimensions["D"].hidden
            actual_rows = list(summary.iter_rows(max_col=3, values_only=True))
            links = [summary[f"C{row}"].hyperlink for row in range(5, 10)]
            assert all(link.target is None for link in links)
            assert [link.location for link in links] == expected_locations
            assert summary["A9"].data_type == "s"
        finally:
            workbook.close()

    assert [tuple(value for value in row if value not in (None, "")) for row in actual_rows] == expected_rows
    assert result["created_sheets"] == 5
    assert result["processed_rows"] == 6
    assert result["rows_left_out"] == 2
    assert result["summary_sheet"] == "Export Summary - 2"


def test_summary_counts_merged_rows_once_when_all_groups_are_exported(tmp_path):
    source = pd.DataFrame({"Department": ["Ops", "Oprs", "Sales"]})
    output = tmp_path / "out.xlsx"

    split_input_tables(
        [("Staff", source)], "Department", None, str(output),
        value_mappings={("Department", "Oprs"): "Ops"},
    )

    workbook = load_workbook(output, read_only=True)
    try:
        summary = workbook["Export Summary"]
        assert summary["B1"].value == 3
        assert summary["B2"].value == 0
        assert list(summary.iter_rows(min_row=5, max_col=3, values_only=True)) == [("Ops", 2, "Ops"), ("Sales", 1, "Sales")]
    finally:
        workbook.close()


@pytest.mark.parametrize("extension", ["xlsx", "xls"])
def test_reimport_with_all_sheets_skips_generated_summary_but_keeps_same_named_group(tmp_path, extension):
    source = pd.DataFrame({"Department": ["Export Summary", "Sales", "Sales"]})
    first_export = tmp_path / f"first.{extension}"
    split_input_tables([("Staff", source)], "Department", None, str(first_export))

    output = tmp_path / "regrouped.xlsx"
    result = split_workbooks([str(first_export)], ALL_SHEETS, "Department", None, str(output))

    assert result["processed_rows"] == 3
    workbook = load_workbook(output, read_only=True)
    try:
        assert workbook.sheetnames == ["Export Summary", "Sales", "Export Summary - 2"]
        assert list(workbook["Export Summary"].values) == [("Department",), ("Export Summary",)]
    finally:
        workbook.close()
