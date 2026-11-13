# Architecture

```
Claude Code ──stdio──▶ app.py ─▶ agent/system.py (MCPServer, instructions)
                                   ├─ tools/registry.py ─▶ tools/*_tools.py  (thin MCP wrappers)
                                   └─ prompts/loader.py ─▶ prompts/*.md + ~/.config/excel-mcp/recipes/*.md

tools/*_tools.py ─▶ src/paths.py   (absolute path, allowed folders, suffix)
                 ─▶ src/store.py   (lock → loss check → backup → load → change → fix prefixes → atomic save)
                 ─▶ excel/*.py     (the work, on an openpyxl workbook)
```

| Folder / file | Job |
| --- | --- |
| `app.py` | Entry point: serves MCP over stdio, `--version`. |
| `entry.sh` | setup, start, register, status, checks, testsuite. |
| `config.json` | Non-secret settings: suffixes, page sizes, backup count, LibreOffice timeout, blocked and `_xlfn.` function lists, autofit limits. |
| `agent/errors.py` | Every intended error class; each becomes a plain tool error. |
| `agent/registry.py` | `run()`: maps our errors to `ToolError`. |
| `agent/system.py` | Builds the server and its instructions. |
| `src/__init__.py` | Version, config, data/config folders, allowed folders. |
| `src/paths.py` | Path checks for workbooks, CSVs and folders. |
| `src/store.py` | Locks, check for features openpyxl drops, backups/restore, atomic save, `apply()` used by every write tool. |
| `excel/common.py` | Sheet lookup, A1 parsing, value ↔ JSON, active sheet. |
| `excel/formulas.py` | Tokenizer-based reference rewriting, unsafe-function check, `_xlfn.` prefixes. |
| `excel/structure.py` | Insert/delete rows/columns and sheet add/rename/copy/delete, with everything that refers to them. |
| `excel/reader.py` | `describe_workbook`, paged `read_range`, `find_cells` (python-calamine for values). |
| `excel/calc.py` | LibreOffice: cached calculated copy, in-place recalculation. |
| `excel/writer.py` | write, append, clear, copy, sort, replace. |
| `excel/style.py` | Formats, merges, sheet layout, autofit. |
| `excel/objects.py` | Tables, charts, conditional formats, validation, defined names, notes. |
| `excel/analysis.py` | pandas profile/query, CSV import/export. |
| `scripts/checks/` | Syntax and imports-at-top rule checks. |
| `scripts/testsuite/` | pytest suite (`s_*.py`): direct tool calls plus an MCP stdio round trip. |

## Where data lives

- Backups: `~/.local/share/excel-mcp/backups/<hash of path>/<timestamp>.<ext>` (20 per file, `source.txt` names the original). Override with `EXCEL_MCP_HOME`.
- Locks: `~/.local/share/excel-mcp/locks/`.
- Calculated copies: `~/snap/libreoffice/common/excel-mcp/cache/` for snap LibreOffice, otherwise `~/.local/share/excel-mcp/calc/`. Override with `EXCEL_MCP_CALC_DIR`.

## Environment

| Variable | Meaning |
| --- | --- |
| `EXCEL_MCP_ALLOWED_DIRS` | Folders the server may touch, separated by `:` or `,`. Default: home. |
| `EXCEL_MCP_HOME` | Backups and locks folder. |
| `EXCEL_MCP_CONFIG_DIR` | Recipes folder parent (default `~/.config/excel-mcp`). |
| `EXCEL_MCP_SOFFICE` | Path to LibreOffice if it is not on PATH. |
| `EXCEL_MCP_CALC_DIR` | Working folder for LibreOffice. |

## Extending

- **New tool:** put the logic in the right `excel/` module as a function of `(wb, ...)` that returns a dict (with an optional `warnings` list). Add a wrapper to a `tools/*_tools.py` that calls `store.apply(...)` for changes or reads directly, and add it to that module's `TOOLS` with its effect (`read`, `write` or `destructive`). The docstring is what Claude sees, so write it for that reader.
- **New tool area:** create `tools/<area>_tools.py` with `TOOLS` and list it in `tools/registry.py`.
- **New recipe:** add `prompts/<name>.md` with `name`, `description` and `arguments` frontmatter.
- **New feature openpyxl drops:** add its zip part or sheet XML marker to `LOSSY_PARTS` / `LOSSY_SHEET_TEXT` in `src/store.py`.

Rule: every import sits at the top of its file (`./entry.sh checks`).
