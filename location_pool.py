"""Persistent usage limits for the Repair-Rev location workbook."""
from contextlib import closing, contextmanager
from pathlib import Path
import random
import sqlite3
import sys

from openpyxl import load_workbook

BASE = Path(sys.executable if getattr(sys, "frozen", False) else __file__).resolve().parent
WORKBOOK = BASE / "Location code.xlsx"
DATABASE = BASE / "location_usage.sqlite3"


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


@contextmanager
def transaction(path):
    with closing(sqlite3.connect(path)) as db, db:
        db.execute("BEGIN IMMEDIATE")
        db.execute("""CREATE TABLE IF NOT EXISTS usage (
            code TEXT PRIMARY KEY, uses INTEGER NOT NULL CHECK (uses BETWEEN 1 AND 2)
        )""")
        yield db


def _available(db, codes):
    counts = dict(db.execute("SELECT code, uses FROM usage"))
    # Finish the first random round before allowing any second use.
    available = [c for c in codes if c.casefold() not in counts]
    if not available:
        available = [c for c in codes if counts.get(c.casefold()) == 1]
    if not available:
        raise RuntimeError("Locations exhausted. Click RESET LOCATIONS to reuse them.")
    return counts, available


def check_availability(codes, path=DATABASE):
    with transaction(path) as db:
        _available(db, codes)


@contextmanager
def choose_location(codes, path=DATABASE, *, preview=False):
    # Serialize selection and field entry across instances. Roll back failed entry.
    with transaction(path) as db:
        counts, available = _available(db, codes)
        code = random.choice(available)
        key = code.casefold()
        uses = counts.get(key, 0) + 1
        if not preview:
            db.execute("INSERT OR REPLACE INTO usage VALUES (?, ?)", (key, uses))
        yield code, uses


def reset_locations(path=DATABASE):
    with transaction(path) as db:
        db.execute("DELETE FROM usage")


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
