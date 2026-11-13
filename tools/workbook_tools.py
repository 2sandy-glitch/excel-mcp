"""Workbook tools: find, create and describe workbooks; calculate formulas;
list and restore backups."""

from datetime import datetime

from openpyxl import Workbook

from agent.errors import InputError
from agent.registry import run
from excel import calc, reader
from excel.common import check_sheet_name
from src import get_config, paths, store


def list_workbooks(directory: str, recursive: bool = False) -> dict:
    """List the Excel files in a folder (absolute path): name, size, last modified."""
    def go():
        root = paths.directory(directory)
        suffixes = set(get_config("files")["workbook_suffixes"])
        pattern = "**/*" if recursive else "*"
        files = []
        for p in sorted(root.glob(pattern)):
            if p.is_file() and p.suffix.lower() in suffixes and not p.name.startswith(("~$", ".~lock", ".excel-mcp-")):
                st = p.stat()
                files.append({"path": str(p), "size_bytes": st.st_size, "modified": datetime.fromtimestamp(st.st_mtime).isoformat(timespec="seconds")})
        cap = get_config("files")["max_listed"]
        out = {"folder": str(root), "workbooks": files[:cap]}
        if len(files) > cap:
            out["more"] = len(files) - cap
        return out
    return run(go)


def create_workbook(path: str, sheets: list[str] | None = None, overwrite: bool = False) -> dict:
    """Create a new, empty .xlsx workbook with the given sheet names (default one sheet 'Sheet1').
    Refuses to replace an existing file unless overwrite=true (the old file is backed up)."""
    def go():
        target = paths.workbook_path(path, must_exist=False, suffixes=get_config("files")["create_suffixes"])
        names = sheets or ["Sheet1"]
        wb = Workbook()
        wb.active.title = check_sheet_name(wb, names[0], ignore=wb.active.title)
        for name in names[1:]:
            wb.create_sheet(check_sheet_name(wb, name))
        return store.create(target, wb, overwrite) | {"sheets": wb.sheetnames}
    return run(go)


def describe_workbook(path: str) -> dict:
    """Start here. Sheets with their used range, size, tables, charts, pictures, merges,
    conditional formats, validation, freeze panes and filters; defined names; properties.
    `edit_would_drop` lists parts a save would lose (edits then need force=true)."""
    return run(lambda: reader.describe_workbook(paths.workbook_path(path)))


def recalculate(path: str) -> dict:
    """Calculate every formula with LibreOffice and store the results in the file (.xlsx only),
    so other programs see current values. LibreOffice re-saves the whole workbook, which can
    change some formatting; a backup is made first. Not needed for reading: read_range
    already calculates missing results without touching the file."""
    return run(lambda: calc.recalculate_in_place(paths.workbook_path(path)))


def list_backups(path: str) -> dict:
    """List the backups taken before each change to this workbook, newest first."""
    def go():
        target = paths.workbook_path(path, must_exist=False)
        return {"path": str(target), "backups": store.list_backups(target)}
    return run(go)


def restore_backup(path: str, backup_id: str) -> dict:
    """Put a backup back in place of the workbook (undo). The current version is backed up
    first, so a restore can itself be undone."""
    def go():
        target = paths.workbook_path(path, must_exist=False)
        if not backup_id:
            raise InputError("give backup_id from list_backups")
        return store.restore_backup(target, backup_id)
    return run(go)


TOOLS = [
    (list_workbooks, "read"),
    (create_workbook, "write"),
    (describe_workbook, "read"),
    (recalculate, "write"),
    (list_backups, "read"),
    (restore_backup, "destructive"),
]
