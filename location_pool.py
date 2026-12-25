"""Persistent usage limits for the Repair-Rev location workbook."""
from contextlib import closing, contextmanager
from pathlib import Path
import random
import os
import sys

from tempfile import NamedTemporaryFile
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font

BASE = Path(sys.executable if getattr(sys, "frozen", False) else __file__).resolve().parent
WORKBOOK = BASE / "Location code.xlsx"



def read_codes(path=WORKBOOK):
    with closing(load_workbook(path, read_only=True, data_only=True)) as book:
        rows = book["SUM"].iter_rows(min_col=2, max_col=2, values_only=True)
        if next(rows, (None,))[0] != "Location code":
            raise ValueError("Expected Location code in SUM!B1")
        codes = {}
        for (value,) in rows:
            if value is not None and (code := str(value).strip()):
                codes.setdefault(code.casefold(), code)
        if not codes:
            raise ValueError("No locations in SUM column B")
        return list(codes.values())


def _counts(sheet):
    if sheet["B1"].value != "Location code":
        raise ValueError("Expected Location code in SUM!B1")
    for col, label in (("C", "Uses"), ("D", "Highlight")):
        if sheet[col+"1"].value != label and any(c.value is not None for c in sheet[col]):
            raise ValueError(f"SUM column {col} must be free for {label}")
    counts = {}
    for code, uses in sheet.iter_rows(min_row=2, min_col=2, max_col=3):
        key = str(code.value if code.value is not None else "").strip().casefold()
        if not key:
            continue
        value = 0 if uses.value is None else uses.value
        if isinstance(value, bool) or value not in (0, 1, 2):
            raise ValueError(f"Expected 0, 1 or 2 in SUM!{uses.coordinate}")
        counts[key] = max(counts.get(key, 0), int(value))
    return counts


def _available(counts, codes):
    for used in (0, 1):
        available = [c for c in codes if counts.get(c.casefold()) == used]
        if available:
            return available
    raise RuntimeError("Locations exhausted. Click RESET LOCATIONS to reuse them.")


def check_availability(codes, workbook=WORKBOOK):
    with closing(load_workbook(workbook)) as book:
        _available(_counts(book["SUM"]), codes)


@contextmanager
def _edit(path):
    # Windows removes this exclusive lock on close, including process exit.
    lock = path.with_suffix(".xlsx.lock")
    try:
        fd = os.open(lock, os.O_CREAT | os.O_EXCL | os.O_RDWR | os.O_TEMPORARY)
    except FileExistsError as exc:
        raise RuntimeError("Location workbook busy. Retry the scan.") from exc
    try:
        original = path.stat()
        with closing(load_workbook(path)) as book:
            counts = _counts(book["SUM"])
            yield counts
            _write_usage(book, path, counts, original)
    except PermissionError as exc:
        raise RuntimeError(f"Close {path.name} in Excel and retry. Usage unchanged.") from exc
    finally:
        os.close(fd)


@contextmanager
def choose_location(codes, workbook=WORKBOOK, *, preview=False):
    if preview:
        with closing(load_workbook(workbook)) as book:
            counts = _counts(book["SUM"])
            code = random.choice(_available(counts, codes))
            yield code, counts[code.casefold()] + 1
        return
    with _edit(Path(workbook)) as counts:
        code = random.choice(_available(counts, codes))
        key = code.casefold()
        counts[key] += 1
        yield code, counts[key]


def reset_locations(workbook=WORKBOOK):
    with _edit(Path(workbook)) as counts:
        counts.clear()


def _write_usage(book, path, counts, original):
    sheet = book["SUM"]
    for col, label in (("C", "Uses"), ("D", "Highlight")):
        header = sheet[col+"1"]
        header.value = label
        header.font = Font(bold=True, color="FFFFFF")
        header.fill = PatternFill("solid", fgColor="175668")
    sheet.column_dimensions["C"].width = 12
    sheet.column_dimensions["D"].width = 20
    fills = [PatternFill(), PatternFill("solid", fgColor="FFDF80"),
             PatternFill("solid", fgColor="FF9999")]
    labels = ("Unused", "Used once", "Used twice")
    for cell, count, status in sheet.iter_rows(min_row=2, min_col=2, max_col=4):
        key = str(cell.value if cell.value is not None else "").strip().casefold()
        uses = counts.get(key, 0)
        count.value = uses if key else None
        status.value = labels[uses] if key else None
        cell.fill = count.fill = status.fill = fills[uses]
    with NamedTemporaryFile(dir=path.parent, suffix=".xlsx", delete=False) as f:
        temp = Path(f.name)
    try:
        book.save(temp)
        if path.stat().st_mtime_ns != original.st_mtime_ns:
            raise RuntimeError("Workbook changed during scan. Retry.")
        temp.replace(path)
    finally:
        temp.unlink(missing_ok=True)


def read_config(path=WORKBOOK):
    required = ("PHENOMENON_VALUE", "FAILURE_CODE", "DUTY_CODE",
                "REASON_CODE", "HANDLING", "DUTY_DEPARTMENT")
    settings = {}
    with closing(load_workbook(path, read_only=True)) as book:
        if "CONFIG" not in book:
            raise ValueError(f"Missing CONFIG sheet in {path}")
        for key, value in book["CONFIG"].iter_rows(min_row=2, max_col=2):
            name = str(key.value or "").strip().upper()
            if not name and value.value is None:
                continue
            if name not in required or name in settings:
                raise ValueError(f"Unknown or duplicate CONFIG setting: {name}")
            if value.data_type in ("e", "f") or value.value is None or not str(value.value).strip():
                raise ValueError(f"Enter a plain value for CONFIG setting {name}")
            settings[name] = str(value.value).strip()
    missing = [key for key in required if key not in settings]
    if missing:
        raise ValueError("Missing CONFIG settings: " + ", ".join(missing))
    return settings
