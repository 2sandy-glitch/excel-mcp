"""Formula results through headless LibreOffice.

openpyxl writes formulas but never calculates them, so a cell written here
has no stored result until Excel or LibreOffice opens the file. `calculated_copy`
makes a calculated copy of the workbook (the user's file is not touched) and
caches it until the file changes; `recalculate_in_place` stores the results in
the file itself."""

import hashlib
import os
import shutil
import subprocess
import tempfile
from pathlib import Path

from filelock import FileLock

from agent.errors import CalcError
from src import data_dir, get_config
from src.store import locked, make_backup


def find_soffice() -> str | None:
    explicit = os.environ.get("EXCEL_MCP_SOFFICE")
    if explicit:
        return explicit if Path(explicit).exists() else None
    for name in get_config("calc")["binaries"]:
        found = shutil.which(name)
        if found:
            return found
    return None


def work_dir(binary: str) -> Path:
    """Snap-packaged LibreOffice cannot see /tmp or hidden folders in home, so
    it gets its own snap folder; any other install uses the data folder."""
    explicit = os.environ.get("EXCEL_MCP_CALC_DIR")
    if explicit:
        return Path(explicit).expanduser()
    if binary.startswith("/snap/") or os.path.realpath(binary).startswith("/snap/"):
        return Path.home() / get_config("calc")["snap_dir"]
    return data_dir() / "calc"


def _convert(binary: str, work: Path, source: Path, out_dir: Path) -> Path:
    out_dir.mkdir(parents=True, exist_ok=True)
    cmd = [
        binary, "--headless", "--norestore", "--nolockcheck",
        f"-env:UserInstallation=file://{work / 'profile'}",
        "--calc", "--convert-to", "xlsx", "--outdir", str(out_dir), str(source),
    ]
    try:
        proc = subprocess.run(cmd, capture_output=True, text=True, timeout=get_config("calc")["timeout_seconds"])
    except subprocess.TimeoutExpired as exc:
        raise CalcError("LibreOffice took too long to calculate the workbook") from exc
    result = out_dir / f"{source.stem}.xlsx"
    if proc.returncode != 0 or not result.is_file():
        detail = (proc.stderr or proc.stdout or "").strip().splitlines()[-1:] or ["no output"]
        raise CalcError(f"LibreOffice could not calculate the workbook: {detail[0]}")
    return result


def calculated_copy(path: Path) -> Path:
    """A calculated copy of the workbook, cached until the file changes."""
    binary = find_soffice()
    if not binary:
        raise CalcError("LibreOffice is not installed, so formulas cannot be calculated here (sudo apt install libreoffice-calc)")
    work = work_dir(binary)
    st = path.stat()
    owner = hashlib.sha1(str(path).encode()).hexdigest()[:16]
    key = f"{owner}-{st.st_mtime_ns}-{st.st_size}"
    cache = work / "cache"
    cached = cache / f"{key}.xlsx"
    if cached.is_file():
        return cached
    work.mkdir(parents=True, exist_ok=True)
    with FileLock(str(work / "soffice.lock"), timeout=get_config("calc")["timeout_seconds"] * 2):
        if cached.is_file():
            return cached
        inbox = work / "in"
        inbox.mkdir(parents=True, exist_ok=True)
        source = inbox / f"{key}{path.suffix}"
        shutil.copy2(path, source)
        try:
            result = _convert(binary, work, source, work / "out")
        finally:
            source.unlink(missing_ok=True)
        cache.mkdir(parents=True, exist_ok=True)
        for old in cache.glob(f"{owner}-*.xlsx"):
            old.unlink()
        os.replace(result, cached)
    return cached


def recalculate_in_place(path: Path) -> dict:
    """Replaces the workbook with LibreOffice's calculated copy (backup first)."""
    if path.suffix.lower() != ".xlsx":
        raise CalcError("recalculate stores results only in .xlsx files (LibreOffice would drop macros or template settings); read_range calculates without changing the file")
    with locked(path):
        copy = calculated_copy(path)
        backup_id = make_backup(path)
        fd, tmp = tempfile.mkstemp(prefix=".excel-mcp-", suffix=path.suffix, dir=path.parent)
        os.close(fd)
        shutil.copy2(copy, tmp)
        os.replace(tmp, path)
    return {"path": str(path), "recalculated": True, "backup": backup_id}
