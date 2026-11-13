# excel-mcp v0.1.0

An MCP server that lets Claude Code read, edit and analyse Excel workbooks on this computer, with no Microsoft Excel needed. You ask in plain language ("add a South-region total", "clean up this sheet", "chart sales by month") and Claude uses the tools to make the change in the file.

It works on `.xlsx`, `.xlsm` (macros are kept), `.xltx` and `.xltm`. New workbooks are `.xlsx`.

## What makes it different

We studied three open-source Excel MCP servers ([haris-musa/excel-mcp-server](https://github.com/haris-musa/excel-mcp-server), [kousunh/Excel-mcp-server](https://github.com/kousunh/Excel-mcp-server), [ruriazz/xlsx-tools-mcp](https://github.com/ruriazz/xlsx-tools-mcp)) and built our own, keeping the strongest idea from each:

- **References move like they do in Excel.** Inserting or deleting rows/columns and renaming or deleting sheets updates formulas on every sheet, defined names, chart series, tables (including their column lists), merged cells, validation, conditional formats, filters, row heights, column widths, links and picture positions. A reference to a deleted cell becomes `#REF!`, as in Excel.
- **It never silently damages a file.** openpyxl (the library underneath) cannot keep slicers, timelines, shapes and text boxes, sparklines, threaded comments, form controls, newer chart types or the data model. When a workbook has any of these, edits are refused and the reason is given. `force=true` saves anyway, with a backup kept. Charts, pictures, tables, PivotTables, notes, validation and conditional formats are kept.
- **Every change can be undone.** A backup is taken before every save. `list_backups` lists them and `restore_backup` puts one back (and backs up what it replaces).
- **Formula results are real.** openpyxl writes formulas but cannot calculate them. When a read finds formulas with no stored result, it has LibreOffice calculate a copy, so the file itself is not touched. `recalculate` stores the results in the file when other programs need them.
- **Fixes formulas Excel would show as #NAME?.** Newer functions (XLOOKUP, IFS, MINIFS, FILTER, UNIQUE, ISOWEEKNUM...) need an `_xlfn.` prefix in the file. It is added to formulas you write, and on save to formulas other tools left without it.
- **Safe by default.** The server only reaches files inside allowed folders (your home folder unless you set `EXCEL_MCP_ALLOWED_DIRS`). It refuses formulas that reach the network or other programs (WEBSERVICE, RTD, CALL, DDE) unless you allow them. One writer per file at a time, and saves are atomic (temporary file, then swap), so a crash never leaves half a workbook.
- **Data analysis without code.** `profile_sheet` summarises every column. `query_sheet` filters, groups, aggregates and sorts by header name using structured arguments, never evaluated code, and can write the result to a new sheet.

## Setup

```bash
cd ~/excel-MCP
./entry.sh setup      # installs dependencies, checks for LibreOffice
./entry.sh register   # adds the server to Claude Code as "excel" (user scope)
```

Restart Claude Code and check `/mcp`; `excel` should be listed. `./entry.sh status` shows the version, LibreOffice, the allowed folders and the registration.

LibreOffice is optional. Without it everything works except calculating formula results the file has not stored (`sudo apt install libreoffice-calc`). The snap version works; it is given its own folder under `~/snap/libreoffice/common/excel-mcp` because snaps cannot see `/tmp` or hidden folders.

To limit the server to certain folders, register with them set:

```bash
EXCEL_MCP_ALLOWED_DIRS="$HOME/Documents:$HOME/Downloads" ./entry.sh register
```

## Using it

Plain language works best:

> Open ~/Documents/sales.xlsx, tell me total quantity per region, then add a Summary sheet with SUMIFS formulas, format it, and chart it.

Built-in recipes appear as slash commands:

| Command | What it does |
| --- | --- |
| `/mcp__excel__analyse_workbook` | Answers a question from the data, quoting sheet and range for every figure. Read-only. |
| `/mcp__excel__clean_data` | Finds and fixes header, blank, duplicate and type problems, reporting each change. |
| `/mcp__excel__build_report` | Builds a summary sheet with live formulas, formatting and a chart. |

Add your own recipe by putting `<name>.md` in `~/.config/excel-mcp/recipes/`. Copy one from `prompts/` as a template.

## Tools (35)

| Area | Tools |
| --- | --- |
| Workbook | `list_workbooks`, `describe_workbook` (start here), `create_workbook`, `recalculate`, `list_backups`, `restore_backup` |
| Sheets | `create_sheet`, `rename_sheet`, `copy_sheet`, `delete_sheet`, `insert_rows_or_columns`, `delete_rows_or_columns` |
| Cells | `read_range` (paged), `find_cells`, `write_range`, `append_rows`, `clear_range`, `copy_range`, `sort_range`, `replace_text` |
| Formatting | `format_range` (font, fill, borders, alignment, number formats incl. `inr`/`usd`), `merge_cells`, `set_sheet_layout` (widths, autofit, freeze, filter, tab colour, hide, zoom) |
| Objects | `create_table`, `delete_table`, `create_chart` (column, bar, line, area, pie, doughnut, scatter), `delete_chart`, `add_conditional_format`, `add_data_validation`, `set_defined_name`, `set_note` |
| Data | `profile_sheet`, `query_sheet`, `import_csv`, `export_csv` |

Every tool that changes a file returns a `backup` id, plus `warnings` when something deserves attention. Read tools are marked read-only and destructive ones destructive, so Claude Code can ask before running them.

Value rules for `write_range` and `append_rows`: text starting with `=` is a formula, `YYYY-MM-DD` becomes a real date, a leading `'` keeps text as typed, and `null` clears a value but keeps its format.

## Limits (by design, for now)

- The live Excel app is not controlled (kousunh's xlwings mode needs Windows or macOS and Excel). This server edits files. If a file is open in Excel or LibreOffice, results include a warning, because saving there would overwrite the changes.
- No VBA editing. Macros in `.xlsm` files are kept as they are.
- PivotTables already in a file are kept, but new ones cannot be created. Use `query_sheet` with `group_by` and `output_sheet` instead.
- Dynamic-array formulas (FILTER, UNIQUE, SORT...) are stored correctly, but they show their first value instead of spilling until Excel re-enters them.
- `.xls`, `.xlsb` and password-protected files are not supported.

## Code layout

The folders follow the same layout as overleaf-mcp: `app.py`, `entry.sh`, `config.json`, `agent/`, `src/`, `excel/`, `tools/`, `prompts/`, `scripts/`. [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md) has the full map and explains how to extend each part. Changes per version are in [CHANGELOG.md](CHANGELOG.md).

## Development

```bash
./entry.sh testsuite   # 17 tests, including an MCP stdio round trip and LibreOffice checks
./entry.sh checks      # syntax, imports-at-top
```
