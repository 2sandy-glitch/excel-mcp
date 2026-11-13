"""Opening and saving workbooks safely: one writer per file (lock), a backup
before every change, an atomic replace, and a check for parts of the file
that openpyxl cannot keep (so we refuse instead of silently dropping them)."""

import hashlib
import os
import re
import shutil
import tempfile
import zipfile
from datetime import datetime
from functools import lru_cache
from pathlib import Path

from filelock import FileLock, Timeout
from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException

from agent.errors import BusyError, InputError, NotFoundError, PreservationError
from excel.formulas import prefix_workbook
from src import data_dir, get_config

MACRO_SUFFIXES = {".xlsm", ".xltm"}
TEMPLATE_SUFFIXES = {".xltx", ".xltm"}

# zip part name -> feature openpyxl drops when it saves the workbook
LOSSY_PARTS = [
    (re.compile(r"^xl/slicers/|^xl/slicerCaches/"), "slicers"),
    (re.compile(r"^xl/timelines/|^xl/timelineCaches/"), "timelines"),
    (re.compile(r"^xl/threadedComments/"), "threaded comments (replies)"),
    (re.compile(r"^xl/ctrlProps/"), "form controls (buttons, check boxes)"),
    (re.compile(r"^xl/activeX/"), "ActiveX controls"),
    (re.compile(r"^xl/model/"), "Power Pivot data model"),
    (re.compile(r"^xl/charts/chartEx"), "Excel 2016 charts (waterfall, histogram, treemap, funnel...)"),
    (re.compile(r"^xl/connections\.xml$|^xl/queryTables/"), "external data connections / queries"),
]
# text inside a sheet's XML -> feature openpyxl drops
LOSSY_SHEET_TEXT = [
    (b"<x14:sparklineGroup", "sparklines"),
    (b"<x14:conditionalFormatting", "Excel 2010+ conditional formats (icon sets, extended data bars)"),
    (b"<x14:dataValidation", "Excel 2010+ data validation"),
]
# shapes, text boxes, groups and connectors in a drawing (charts and pictures are kept)
LOSSY_DRAWING = re.compile(rb"<xdr:(sp|grpSp|cxnSp)[\s>]")
# kept, but worth knowing
NOTE_PARTS = [
    (re.compile(r"^xl/charts/(style|colors)\d*\.xml$"), "chart colour/style presets may be simplified"),
    (re.compile(r"^customXml/"), "custom XML parts (e.g. SharePoint metadata) are not kept"),
]


def _key(path: Path) -> str:
    return hashlib.sha1(str(path).encode()).hexdigest()[:16]


def file_lock(path: Path) -> FileLock:
    """Serialises writers of one workbook across tool calls and processes."""
    locks = data_dir() / "locks"
    locks.mkdir(parents=True, exist_ok=True)
    return FileLock(str(locks / f"{_key(path)}.lock"), timeout=get_config("files")["lock_timeout_seconds"])


def _scan_member(zf: zipfile.ZipFile, name: str, needles: list[tuple[bytes, str]]) -> set[str]:
    """Streams one zip member and returns the labels whose needle occurs in it."""
    found: set[str] = set()
    tail = b""
    with zf.open(name) as fh:
        while len(found) < len(needles):
            chunk = fh.read(1 << 20)
            if not chunk:
                break
            window = tail + chunk
            for needle, label in needles:
                if needle in window:
                    found.add(label)
            tail = chunk[-64:]
    return found


@lru_cache(maxsize=32)
def _inspect(path_str: str, mtime_ns: int, size: int) -> tuple[tuple[str, ...], tuple[str, ...]]:
    blocking: set[str] = set()
    notes: set[str] = set()
    try:
        with zipfile.ZipFile(path_str) as zf:
            for name in zf.namelist():
                for pattern, label in LOSSY_PARTS:
                    if pattern.search(name):
                        blocking.add(label)
                for pattern, label in NOTE_PARTS:
                    if pattern.search(name):
                        notes.add(label)
                if name.startswith("xl/worksheets/sheet") and name.endswith(".xml"):
                    blocking |= _scan_member(zf, name, LOSSY_SHEET_TEXT)
                elif name.startswith("xl/drawings/drawing") and name.endswith(".xml"):
                    if LOSSY_DRAWING.search(zf.read(name)):
                        blocking.add("shapes / text boxes")
    except zipfile.BadZipFile as exc:
        raise InputError(f"{Path(path_str).name} is not a valid Excel file (password-protected and .xls/.xlsb files are not supported)") from exc
    return tuple(sorted(blocking)), tuple(sorted(notes))


def inspect(path: Path) -> tuple[list[str], list[str]]:
    """(features a save would drop, things worth knowing) for an existing workbook."""
    st = path.stat()
    blocking, notes = _inspect(str(path), st.st_mtime_ns, st.st_size)
    return list(blocking), list(notes)


def open_elsewhere(path: Path) -> bool:
    """True when Excel or LibreOffice has the file open (their lock file is next to it)."""
    return any((path.parent / n).exists() for n in (f"~${path.name}", f".~lock.{path.name}#"))


def load(path: Path, data_only: bool = False, read_only: bool = False):
    try:
        return load_workbook(
            path,
            data_only=data_only,
            read_only=read_only,
            keep_vba=path.suffix.lower() in MACRO_SUFFIXES,
            keep_links=True,
            rich_text=not read_only,
        )
    except (InvalidFileException, zipfile.BadZipFile, KeyError, OSError) as exc:
        raise InputError(f"cannot open {path.name}: {exc}") from exc


def save(wb, path: Path) -> None:
    """Writes to a temporary file in the same folder, then swaps it in."""
    wb.template = path.suffix.lower() in TEMPLATE_SUFFIXES
    if wb.calculation is not None:
        wb.calculation.fullCalcOnLoad = True
    fd, tmp = tempfile.mkstemp(prefix=".excel-mcp-", suffix=path.suffix, dir=path.parent)
    os.close(fd)
    try:
        wb.save(tmp)
        if path.exists():
            shutil.copymode(path, tmp)
        os.replace(tmp, path)
    except BaseException:
        Path(tmp).unlink(missing_ok=True)
        raise


# ---------------------------------------------------------------- backups

def _backup_dir(path: Path) -> Path:
    return data_dir() / "backups" / _key(path)


def make_backup(path: Path) -> str:
    folder = _backup_dir(path)
    folder.mkdir(parents=True, exist_ok=True)
    (folder / "source.txt").write_text(str(path))
    backup_id = datetime.now().strftime("%Y%m%d-%H%M%S-%f")
    shutil.copy2(path, folder / f"{backup_id}{path.suffix}")
    keep = get_config("backups")["keep_per_file"]
    old = sorted(p for p in folder.iterdir() if p.name != "source.txt")
    for extra in old[:-keep] if len(old) > keep else []:
        extra.unlink()
    return backup_id


def list_backups(path: Path) -> list[dict]:
    folder = _backup_dir(path)
    if not folder.is_dir():
        return []
    out = []
    for p in sorted(folder.iterdir(), reverse=True):
        if p.name == "source.txt":
            continue
        out.append({
            "backup_id": p.stem,
            "created": datetime.fromtimestamp(p.stat().st_mtime).isoformat(timespec="seconds"),
            "size_bytes": p.stat().st_size,
        })
    return out


def restore_backup(path: Path, backup_id: str) -> dict:
    if not re.fullmatch(r"\d{8}-\d{6}-\d{6}", backup_id or ""):
        raise InputError("backup_id looks wrong; take one from list_backups")
    source = _backup_dir(path) / f"{backup_id}{path.suffix}"
    if not source.is_file():
        raise NotFoundError(f"no backup {backup_id} for {path.name}; see list_backups")
    with locked(path):
        current = make_backup(path) if path.exists() else None
        fd, tmp = tempfile.mkstemp(prefix=".excel-mcp-", suffix=path.suffix, dir=path.parent)
        os.close(fd)
        shutil.copy2(source, tmp)
        os.replace(tmp, path)
    return {"path": str(path), "restored": backup_id, "backup_of_replaced_version": current}


class locked:
    """`with locked(path):` - the file lock, with a plain error when busy."""

    def __init__(self, path: Path):
        self.lock = file_lock(path)
        self.path = path

    def __enter__(self):
        try:
            self.lock.acquire()
        except Timeout as exc:
            raise BusyError(f"{self.path.name} is being changed by another call; try again") from exc
        return self

    def __exit__(self, *exc):
        self.lock.release()
        return False


def apply(path: Path, change, force: bool = False) -> dict:
    """Runs change(wb) -> dict on a fresh copy of the workbook and saves it.

    Takes the file lock, refuses when the save would drop features (unless
    force), backs up the current file, then saves atomically. The result gets
    `backup` (id for restore_backup) and any `warnings`."""
    with locked(path):
        blocking, notes = inspect(path)
        if blocking and not force:
            raise PreservationError(
                f"{path.name} contains {', '.join(blocking)}, which this server cannot keep when it saves. "
                "Nothing was changed. Retry with force=true to save anyway (those parts are dropped; a backup is kept), "
                "or make this change in Excel."
            )
        warnings = list(notes)
        if blocking:
            warnings.append(f"forced save dropped: {', '.join(blocking)}")
        if open_elsewhere(path):
            warnings.append("the file is open in Excel/LibreOffice; saving there will overwrite these changes, so close it without saving and reopen")
        backup_id = make_backup(path)
        wb = load(path)
        result = change(wb) or {}
        fixed = prefix_workbook(wb)
        save(wb, path)
    warnings += result.pop("warnings", [])
    if fixed:
        warnings.append(f"{fixed} formula(s) used newer Excel functions without the _xlfn. prefix Excel needs; fixed so they don't show #NAME?")
    out = {"path": str(path), **result, "backup": backup_id}
    if warnings:
        out["warnings"] = warnings
    return out


def create(path: Path, wb, overwrite: bool) -> dict:
    """Saves a new workbook; an existing file is backed up first when overwrite is set."""
    with locked(path):
        backup_id = None
        if path.exists():
            if not overwrite:
                raise InputError(f"{path} already exists; pass overwrite=true to replace it")
            backup_id = make_backup(path)
        path.parent.mkdir(parents=True, exist_ok=True)
        save(wb, path)
    out = {"path": str(path), "created": True}
    if backup_id:
        out["backup"] = backup_id
    return out
