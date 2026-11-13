# Changelog

## 0.1.0 (2026-11-13)

First version, built after studying haris-musa/excel-mcp-server, kousunh/Excel-mcp-server and ruriazz/xlsx-tools-mcp.

- 35 tools across workbooks, sheets, cells, formatting, objects (tables, charts, conditional formats, validation, names, notes) and data (profile, query, CSV), plus 3 recipes: `analyse_workbook`, `clean_data`, `build_report`.
- Inserting and deleting rows or columns, and renaming or deleting sheets, update formulas, names, chart series, tables (including column lists), merges, validation, conditional formats, filters, sizes, links and picture anchors the way Excel does.
- Refuses to save workbooks containing parts openpyxl would drop (slicers, timelines, shapes, sparklines, threaded comments, form controls, Excel 2016 charts, data model, connections) unless forced.
- A backup is taken before every change, with `list_backups` and `restore_backup`. Saves are atomic, and each file has a lock.
- Formula results missing from the file are calculated through LibreOffice (including the snap package) without touching the file. `recalculate` stores them in the file.
- `_xlfn.` prefixes are added to newer functions, both those written here and bare ones already in a file.
- Files only inside allowed folders. Network and DDE formulas are blocked unless allowed.
- Tested against 9 real template workbooks: describe, read, profile, calculate, column insert and row delete. Every chart was kept, and every edited file opened in LibreOffice.
