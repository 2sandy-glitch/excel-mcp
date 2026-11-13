"""Turns a path argument into a checked absolute Path: inside the allowed
folders, with a supported suffix, existing when it must."""

from pathlib import Path

from agent.errors import AccessError, InputError, NotFoundError
from src import allowed_dirs, get_config


def _absolute(path: str) -> Path:
    if not path or not path.strip():
        raise InputError("path is empty")
    p = Path(path.strip()).expanduser()
    if not p.is_absolute():
        raise InputError(f"'{path}' is relative; give an absolute path (or one starting with ~)")
    p = p.resolve()
    roots = allowed_dirs()
    if not any(p.is_relative_to(root) for root in roots):
        allowed = ", ".join(str(r) for r in roots)
        raise AccessError(f"{p} is outside the allowed folders ({allowed}); set EXCEL_MCP_ALLOWED_DIRS to change them")
    return p


def workbook_path(path: str, must_exist: bool = True, suffixes: list[str] | None = None) -> Path:
    """An Excel workbook path (.xlsx/.xlsm/.xltx/.xltm by default)."""
    p = _absolute(path)
    allowed = suffixes or get_config("files")["workbook_suffixes"]
    if p.suffix.lower() not in allowed:
        raise InputError(f"{p.name}: unsupported file type; use {', '.join(allowed)}")
    if must_exist and not p.is_file():
        raise NotFoundError(f"{p} does not exist")
    return p


def other_file(path: str, suffixes: list[str], must_exist: bool) -> Path:
    """A non-workbook file such as a CSV, inside the allowed folders."""
    p = _absolute(path)
    if p.suffix.lower() not in suffixes:
        raise InputError(f"{p.name}: expected a {' or '.join(suffixes)} file")
    if must_exist and not p.is_file():
        raise NotFoundError(f"{p} does not exist")
    return p


def directory(path: str) -> Path:
    p = _absolute(path)
    if not p.is_dir():
        raise NotFoundError(f"{p} is not a folder")
    return p
