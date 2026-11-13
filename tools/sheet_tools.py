"""Sheet tools: add, rename, copy, delete sheets; insert and delete rows/columns."""

from agent.registry import run
from excel import structure
from src import paths, store


def create_sheet(path: str, name: str, position: int | None = None, force: bool = False) -> dict:
    """Add an empty worksheet. position is 1-based (default: last)."""
    return run(lambda: store.apply(paths.workbook_path(path), lambda wb: structure.create_sheet(wb, name, position), force))


def rename_sheet(path: str, sheet: str, new_name: str, force: bool = False) -> dict:
    """Rename a worksheet. Formulas, defined names, charts and validation that point at it
    are updated, as in Excel."""
    return run(lambda: store.apply(paths.workbook_path(path), lambda wb: structure.rename_sheet(wb, sheet, new_name), force))


def copy_sheet(path: str, sheet: str, new_name: str, force: bool = False) -> dict:
    """Duplicate a worksheet next to the original: cells, formulas, styles, merges, sizes,
    freeze panes, validation and conditional formats. Tables, charts and pictures are not copied."""
    return run(lambda: store.apply(paths.workbook_path(path), lambda wb: structure.copy_sheet(wb, sheet, new_name), force))


def delete_sheet(path: str, sheet: str, force: bool = False) -> dict:
    """Delete a worksheet and everything on it. Formulas elsewhere that used it become #REF!."""
    return run(lambda: store.apply(paths.workbook_path(path), lambda wb: structure.delete_sheet(wb, sheet), force))


def insert_rows_or_columns(path: str, kind: str, start: str, count: int = 1, sheet: str | None = None, force: bool = False) -> dict:
    """Insert `count` empty rows or columns before `start` (kind 'rows' with start '5', or
    'columns' with start 'C'). Formulas on every sheet, defined names, charts, tables, merges,
    validation, conditional formats, filters, sizes and picture positions move as in Excel."""
    return run(lambda: store.apply(paths.workbook_path(path), lambda wb: structure.insert_or_delete(wb, sheet, kind, start, count, delete=False), force))


def delete_rows_or_columns(path: str, kind: str, start: str, count: int = 1, sheet: str | None = None, force: bool = False) -> dict:
    """Delete `count` rows or columns starting at `start` (kind 'rows'/'columns'). References
    move as in insert_rows_or_columns; a reference to a deleted cell becomes #REF!, and ranges shrink."""
    return run(lambda: store.apply(paths.workbook_path(path), lambda wb: structure.insert_or_delete(wb, sheet, kind, start, count, delete=True), force))


TOOLS = [
    (create_sheet, "write"),
    (rename_sheet, "write"),
    (copy_sheet, "write"),
    (delete_sheet, "destructive"),
    (insert_rows_or_columns, "write"),
    (delete_rows_or_columns, "destructive"),
]
