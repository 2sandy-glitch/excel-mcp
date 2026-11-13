---
name: clean_data
description: Tidy a sheet of records (headers, blanks, duplicates, number/date types) and report every change
arguments: path, sheet, notes
---
Using the excel MCP tools, clean the sheet "{sheet}" (empty means the active sheet) in {path}.

Extra instructions from me: {notes}

1. `describe_workbook`, then `profile_sheet` to find problems: blank or repeated headers, empty rows, text that should be numbers or dates, duplicates, stray spaces, inconsistent spellings (use the top values).
2. Tell me what you found and what you plan to change before changing anything large.
3. Fix with `write_range`, `replace_text`, `delete_rows_or_columns`, `sort_range`. Prefer adding a cleaned copy (`copy_sheet`) when the change is big.
4. Finish with `create_table`, header formatting (`format_range` bold + fill), `set_sheet_layout` freeze B2 / autofit all.
5. Report each change with the backup id so I can undo it with `restore_backup`.
