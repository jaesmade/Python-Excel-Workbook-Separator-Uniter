# Changelog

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
