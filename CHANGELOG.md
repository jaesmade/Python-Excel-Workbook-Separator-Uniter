# Changelog

## v1.12 · 2026-12-01

### Export summary

- Each `.xlsx` and `.xls` export now ends with an **Export Summary** tab. It lists each exported group, its row count, and a link to its worksheet.
- The summary and the save confirmation show how many rows were exported and how many were left out because their groups were unchecked. Reopening an export with **All sheets** skips the generated summary so its rows do not enter the next export.

### Workbook handling

- Excel imports preserve the distinction between `TRUE` and `1`, and between `FALSE` and `0`, when both appear in the same column.
- Early single-worksheet `.xls` files can now be imported when they contain only values. If a formula is found, the app identifies its cell.
- Before writing an `.xlsx` file, the app flags conflicting table headers such as `Name` and `name`, including conflicts across input files. The error names both headers so you can rename one and retry.

### Help

- **Help → Submit an issue** opens the project's GitHub issue tracker.

Download **Excel.Arranger.exe** from the [v1.12 release](https://github.com/jaesmade/Python-Excel-Workbook-Separator-Uniter/releases/tag/v1.12). See the [full comparison with v1.11](https://github.com/jaesmade/Python-Excel-Workbook-Separator-Uniter/compare/v1.11...v1.12).

## v1.11 · 2026-11-23

### Workspace

- Use the **Settings** menu to manage saved spellings and set a persistent appearance (Light, Dark, or System) and group page size (25, 50, or 100 groups). The **Help** menu includes a quick-start guide, the GitHub repository, and version history.
- The workspace removes the large banner, keeps the grouping column list in place as you select columns, and makes **All sheets** distinct from worksheets with similar names.

### Workbook handling

- Excel imports skip blank rows before the column headers. CSV imports give clearer errors for unsupported encodings and embedded null characters. Excel exports preserve a single in-cell line break for each CSV line ending.
- Correcting merged numeric grouping values preserves their numeric cell types and number formats when the chosen value already exists as a number.
- Worksheet previews and exports handle Excel's reserved `History` name and leading or trailing apostrophes. `.xlsx` exports validate table limits and keep error-like column headers as text.
- Large `.xlsx` exports stream rows with less memory while preserving styled, filterable tables, column widths, and frozen panes. Header discovery, input workbook scans, and spelling suggestions also do less repeated work.

Download **Excel.Arranger.exe** from the [v1.11 release](https://github.com/jaesmade/Python-Excel-Workbook-Separator-Uniter/releases/tag/v1.11). See the [full comparison with v1.10](https://github.com/jaesmade/Python-Excel-Workbook-Separator-Uniter/compare/v1.10...v1.11).
