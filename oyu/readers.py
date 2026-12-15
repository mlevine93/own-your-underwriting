"""Read Excel and CSV files into a grid where every value remembers the cell it came from.

Nothing here guesses. A cell is either a number, a date, text, or empty.
"""

from __future__ import annotations

from collections.abc import Iterator

import csv
import io
import re
import zipfile
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException
from openpyxl.utils import get_column_letter


@dataclass(frozen=True)
class Cell:
    value: Any  # float | date | str | None
    ref: str  # e.g. "Rent Roll!C14" or "rentroll.csv!C14"

    @property
    def text(self) -> str:
        if self.value is None:
            return ""
        if isinstance(self.value, (date, datetime)):
            return self.value.isoformat()[:10]
        if isinstance(self.value, float) and self.value.is_integer():
            return str(int(self.value))
        return str(self.value).strip()

    @property
    def number(self) -> float | None:
        return self.value if isinstance(self.value, float) else None

    @property
    def is_empty(self) -> bool:
        return self.value is None or (isinstance(self.value, str) and not self.value.strip())


Grid = list[list[Cell]]

_NUM_RE = re.compile(r"^\(?-?[\d,]*\.?\d+\)?-?%?$")
# Spaces some exports use as thousands separators (no-break, narrow no-break, thin).
_SPACES = str.maketrans("", "", " \u00a0\u202f\u2009")


def parse_number(raw: Any) -> float | None:
    """Turn '1,234.50', '$(1,200)', '-45', '45-' or 12 into a float. Returns None for anything else.

    'CR' / 'DR' suffixes are left unread on purpose: their sign depends on the account."""
    if isinstance(raw, bool):
        return None
    if isinstance(raw, (int, float)):
        return float(raw)
    if not isinstance(raw, str):
        return None
    t = raw.strip().replace("$", "").replace("\u2212", "-").translate(_SPACES)
    if not t or not _NUM_RE.match(t):
        return None
    negative = (t.startswith("(") and t.endswith(")")) or t.startswith("-") or (t.endswith("-") and len(t) > 1)
    cleaned = re.sub(r"[^\d.]", "", t)
    if not cleaned or cleaned == "." or cleaned.count(".") > 1:
        return None
    value = float(cleaned)
    if t.endswith("%"):
        value /= 100.0
    return -value if negative else value


def parse_date(raw: Any) -> date | None:
    if isinstance(raw, datetime):
        return raw.date()
    if isinstance(raw, date):
        return raw
    if not isinstance(raw, str):
        return None
    s = raw.strip()
    for fmt in (
        "%m/%d/%Y", "%m/%d/%y", "%Y-%m-%d", "%m-%d-%Y", "%d-%b-%Y", "%b %d, %Y",
        # Date-times some exports write as text (the time is dropped)
        "%Y-%m-%d %H:%M:%S", "%Y-%m-%dT%H:%M:%S", "%m/%d/%Y %H:%M:%S", "%m/%d/%Y %H:%M", "%m/%d/%Y %I:%M:%S %p", "%m/%d/%Y %I:%M %p",
    ):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return None


# Excel stores dates as day counts from 1899-12-30. Only 1970-01-01 to 2099-12-31 is accepted.
_EXCEL_EPOCH = date(1899, 12, 30)
EXCEL_SERIAL_RANGE = (25569, 73050)


def excel_serial_date(value: Any) -> date | None:
    """Turn an Excel date number like 46477 into a date. Only use this on a column whose header says it holds dates."""
    if isinstance(value, bool) or not isinstance(value, (int, float)) or not float(value).is_integer():
        return None
    if not EXCEL_SERIAL_RANGE[0] <= value <= EXCEL_SERIAL_RANGE[1]:
        return None
    return date.fromordinal(_EXCEL_EPOCH.toordinal() + int(value))


def _normalize(raw: Any) -> Any:
    if raw is None:
        return None
    if isinstance(raw, datetime):
        return raw.date()
    if isinstance(raw, date):
        return raw
    num = parse_number(raw)
    if num is not None:
        return num
    if isinstance(raw, str):
        d = parse_date(raw)
        if d is not None:
            return d
        return raw.strip() or None
    return str(raw)


def read_sheets(data: bytes, filename: str) -> Iterator[Grid]:
    """Each sheet of an .xlsx in workbook order, or the one table in a .csv or .pdf (all pages as one table). Sheets are read one at a time,
    so a caller that stops early never loads the rest."""
    name = Path(filename).name
    suffix = Path(filename).suffix.lower()
    data = bytes(data)  # the browser page (Pyodide) hands over a memoryview, which has no .decode()
    if suffix in (".xlsx", ".xlsm"):
        wb = _open_xlsx(data, name)
        try:
            for ws in wb.worksheets:
                yield _sheet_grid(ws)
        finally:
            wb.close()
        return
    if suffix == ".csv":
        try:
            text = data.decode("utf-8-sig")
        except UnicodeDecodeError:
            # Saved by Excel on Windows: "Studio – A" would come out "Studio � A" read as UTF-8.
            text = data.decode("cp1252", errors="replace")
        grid: Grid = []
        for r_idx, row in enumerate(csv.reader(io.StringIO(text)), start=1):
            grid.append(
                [
                    Cell(_normalize(v if v != "" else None), f"{name}!{get_column_letter(c_idx)}{r_idx}")
                    for c_idx, v in enumerate(row, start=1)
                ]
            )
        yield grid
        return
    if suffix == ".pdf":
        from .pdf import read_pdf  # here, not at the top: pdf.py imports this module

        yield read_pdf(data, name)
        return
    raise ValueError(f"Unsupported file type: {suffix or name}. Use .xlsx, .csv or a text-based .pdf.")


def _open_xlsx(data: bytes, name: str):
    """Open an .xlsx, or raise a plain ValueError a person can act on (a renamed .xls, a damaged or password-protected file)."""
    try:
        return load_workbook(io.BytesIO(data), data_only=True, read_only=True)
    except (zipfile.BadZipFile, KeyError, OSError, InvalidFileException) as e:
        raise ValueError(f"{name} couldn't be opened as an Excel .xlsx file. It may be damaged, password-protected, "
                         "or an older .xls renamed to .xlsx: open it in Excel and save it as .xlsx, then try again.") from e


def _sheet_grid(ws) -> Grid:
    return [
        [Cell(_normalize(v), f"{ws.title}!{get_column_letter(c_idx)}{r_idx}") for c_idx, v in enumerate(row, start=1)]
        for r_idx, row in enumerate(ws.iter_rows(values_only=True), start=1)
    ]


def read_grid(data: bytes, filename: str, sheet: str | None = None) -> Grid:
    """Read the named sheet of an .xlsx (or the first one that holds a table, skipping a cover page), or a .csv, into a Grid.
    The rent roll reader goes further and picks the sheet where it finds a rent roll header (see rentroll.pick_sheet)."""
    if sheet and Path(filename).suffix.lower() in (".xlsx", ".xlsm"):
        wb = _open_xlsx(bytes(data), Path(filename).name)
        grid = _sheet_grid(wb[sheet])
        wb.close()
        return grid
    first: Grid | None = None
    for grid in read_sheets(data, filename):
        first = grid if first is None else first
        # A cover or notes page has few rows with 3+ filled cells; a table has more.
        if sum(sum(not c.is_empty for c in r) >= 3 for r in grid) >= 3:
            return grid
    return first or []


def read_path(path: str | Path, sheet: str | None = None) -> Grid:
    p = Path(path)
    return read_grid(p.read_bytes(), p.name, sheet)


def read_path_sheets(path: str | Path) -> Iterator[Grid]:
    p = Path(path)
    return read_sheets(p.read_bytes(), p.name)
