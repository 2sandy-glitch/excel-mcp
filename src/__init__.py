"""Shared helpers: app settings (config.json), where things live on disk, and
which folders the server may touch."""

import json
import os
import re
from functools import lru_cache
from pathlib import Path

VERSION = "0.1.0"
ROOT = Path(__file__).resolve().parent.parent


@lru_cache(maxsize=1)
def _settings() -> dict:
    return json.loads((ROOT / "config.json").read_text())


def get_config(section: str) -> dict:
    """One section of config.json (non-secret app settings)."""
    return _settings()[section]


def _xdg(var: str, fallback: str) -> Path:
    return Path(os.environ.get(var) or Path.home() / fallback)


def config_dir() -> Path:
    """User recipes: EXCEL_MCP_CONFIG_DIR or ~/.config/excel-mcp."""
    explicit = os.environ.get("EXCEL_MCP_CONFIG_DIR")
    if explicit:
        return Path(explicit).expanduser()
    return _xdg("XDG_CONFIG_HOME", ".config") / "excel-mcp"


def data_dir() -> Path:
    """Backups, locks and calculation copies: EXCEL_MCP_HOME or ~/.local/share/excel-mcp."""
    explicit = os.environ.get("EXCEL_MCP_HOME")
    if explicit:
        return Path(explicit).expanduser()
    return _xdg("XDG_DATA_HOME", ".local/share") / "excel-mcp"


def allowed_dirs() -> list[Path]:
    """Folders the server may read and write: EXCEL_MCP_ALLOWED_DIRS (separated by
    ',' or the OS path separator), else the home folder."""
    raw = os.environ.get("EXCEL_MCP_ALLOWED_DIRS", "")
    parts = [p.strip() for p in re.split("[," + re.escape(os.pathsep) + "]", raw)]
    dirs = [Path(p).expanduser().resolve() for p in parts if p]
    return dirs or [Path.home().resolve()]


def prompt_dirs() -> list[Path]:
    """Built-in prompts first, then the user's own (user ones win on a name clash)."""
    return [ROOT / "prompts", config_dir() / "recipes"]
