"""Read Excel and CSV files into a grid where every value remembers the cell it came from.

Nothing here guesses. A cell is either a number, a date, text, or empty.
"""

from __future__ import annotations

import csv
import io
import re
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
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
    for fmt in ("%m/%d/%Y", "%m/%d/%y", "%Y-%m-%d", "%m-%d-%Y", "%d-%b-%Y", "%b %d, %Y"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return None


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


def read_grid(data: bytes, filename: str, sheet: str | None = None) -> Grid:
    """Read the named sheet of an .xlsx (or the first one that holds a table, skipping a cover page), or a .csv, into a Grid."""
    name = Path(filename).name
    suffix = Path(filename).suffix.lower()
    if suffix in (".xlsx", ".xlsm"):
        wb = load_workbook(io.BytesIO(data), data_only=True, read_only=True)
        sheets = [wb[sheet]] if sheet else wb.worksheets
        first: Grid | None = None
        for ws in sheets:
            grid: Grid = []
            for r_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
                grid.append(
                    [
                        Cell(_normalize(v), f"{ws.title}!{get_column_letter(c_idx)}{r_idx}")
                        for c_idx, v in enumerate(row, start=1)
                    ]
                )
            if first is None:
                first = grid
            # Skip a cover or notes page: use the first sheet with at least 2 table-like rows (3+ filled cells each).
            if sheet or sum(sum(not c.is_empty for c in r) >= 3 for r in grid) >= 2:
                wb.close()
                return grid
        wb.close()
        return first or []
    if suffix == ".csv":
        text = data.decode("utf-8-sig", errors="replace")
        grid = []
        for r_idx, row in enumerate(csv.reader(io.StringIO(text)), start=1):
            grid.append(
                [
                    Cell(_normalize(v if v != "" else None), f"{name}!{get_column_letter(c_idx)}{r_idx}")
                    for c_idx, v in enumerate(row, start=1)
                ]
            )
        return grid
    raise ValueError(f"Unsupported file type: {suffix or name}. Use .xlsx or .csv.")


def read_path(path: str | Path, sheet: str | None = None) -> Grid:
    p = Path(path)
    return read_grid(p.read_bytes(), p.name, sheet)
