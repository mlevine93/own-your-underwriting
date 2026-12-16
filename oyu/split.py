"""Split a file that holds several properties into one grid per property.

Portfolio sellers often send one export for several properties. Three shapes are read, and nothing else is guessed:

1. Property headings: a row that holds only "Property: <name>" (or "Community:", "Site:", "-> <name>") starts each
   property's block. Rows above the first heading (the title and the column header) are shared by every block.
2. A Property column: a column headed "Property", "Property Name", "Community" or "Site" names the property on
   every row. Rows with that cell blank (charge lines under a unit) stay with the property above them.
3. One sheet per property: a workbook whose sheets each hold the same kind of report. A sheet named or titled
   "Consolidated", "Portfolio", "Total" or "Summary" is the seller's own roll-up: it isn't a property, and it's
   kept for the tie-out.

A "Grand Total" (or "Portfolio Total", "Total All Properties", "Report Total") row after the last block is the file's
own roll-up: it's taken out of the last property and kept for the tie-out in oyu/portfolio.py.

Every cell keeps its original reference (sheet and cell), so each number still traces to the file. The only change:
a property's own "Total <code or name>" row has its label read as "Total" (same cell reference), so the rent roll's
total tie-out reads it the way it reads a one-property file.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Callable

from .model import Flag
from .readers import Cell, Grid

# "Property: qlnrdg - Quillon Ridge", "Property Name = Quillon Ridge", "Community: X", "-> Quillon Ridge - 1 Main St"
HEADING = re.compile(r"^\s*(?:(?:property(?:\s+name)?|community|site)\s*[:=]\s*|->\s*)(\S.*?)\s*$", re.I)
PROPERTY_HEADERS = {"property", "property name", "property code", "property id", "prop", "prop code", "community", "community name",
                    "site", "site name"}
GRAND_TOTAL = re.compile(r"^\s*(grand\s+total|portfolio\s+total|total\s+portfolio|total\s+all\s+properties|all\s+properties\s+total|"
                         r"report\s+total|consolidated\s+total)\b", re.I)
ROLL_UP_NAME = re.compile(r"\b(consolidated|consolidation|portfolio|all\s+properties|combined|roll\s*-?\s*up)\b", re.I)
ROLL_UP_SHEET = re.compile(r"^\s*(consolidated|consolidation|portfolio|total|totals|summary|all\s+properties|combined|roll\s*-?\s*up)\b", re.I)


@dataclass
class Part:
    """One property's rows, cut from a file."""

    name: str  # as printed (heading text, Property column value or sheet title); "" when the file doesn't say
    name_ref: str  # the cell it came from
    grid: Grid
    how: str  # plain English: where in the file these rows came from


@dataclass
class Split:
    parts: list[Part]
    grand_rows: list[list[Cell]] = field(default_factory=list)  # the file's own Grand Total row(s)
    roll_up: Grid | None = None  # a Consolidated sheet or block, for the tie-out
    roll_up_name: str = ""
    shape: str = "one property"  # "headings", "column", "sheets" or "one property"
    flags: list[Flag] = field(default_factory=list)


def _filled(row: list[Cell]) -> list[Cell]:
    return [c for c in row if not c.is_empty]


def _norm(t: str) -> str:
    return re.sub(r"\s+", " ", re.sub(r"[^a-z0-9]+", " ", t.lower())).strip()


def _heading(row: list[Cell]) -> tuple[str, str] | None:
    """(name, ref) when the row is a property heading: one or two filled cells, the first reading 'Property: X'."""
    f = _filled(row)
    if not f or len(f) > 2 or not isinstance(f[0].value, str):
        return None
    m = HEADING.match(f[0].value)
    if m:
        return m.group(1), f[0].ref
    if len(f) == 2 and isinstance(f[1].value, str) and _norm(f[0].text) in ("property", "property name", "community", "site"):
        return f[1].text.strip(), f[1].ref  # "Property:" in one cell and the name in the next
    return None


def _is_grand(row: list[Cell]) -> bool:
    f = _filled(row)
    return bool(f) and isinstance(f[0].value, str) and bool(GRAND_TOTAL.match(f[0].value))


def _keys(name: str) -> set[str]:
    """Ways a property's own total row may name it: the whole heading, its code and its name ('qlnrdg - Quillon Ridge')."""
    out = {_norm(name)}
    for piece in re.split(r"\s+-\s+|\s*\(|\)", name):
        if _norm(piece):
            out.add(_norm(piece))
    return out


def _mark_total(rows: list[list[Cell]], name: str) -> list[list[Cell]]:
    """'Total qlnrdg' / 'Total Quillon Ridge' (the property's own total row) is read as 'Total', same cell."""
    keys = _keys(name)
    out = []
    for row in rows:
        f = _filled(row)
        if f and isinstance(f[0].value, str):
            t = _norm(f[0].text)
            if t.startswith("total ") and t[6:] in keys:
                row = [Cell("Total", c.ref) if c is f[0] else c for c in row]
        out.append(row)
    return out


def _span(rows: list[list[Cell]]) -> str:
    refs = [c.ref for r in rows for c in r if not c.is_empty]
    return f"{refs[0]} to {refs[-1]}" if refs else ""


def by_headings(grid: Grid) -> Split | None:
    heads = [(i, h) for i, row in enumerate(grid) if (h := _heading(row))]
    if len(heads) < 2:
        return None
    first = heads[0][0]
    shared = grid[:first]
    # A block that repeats the column header (one per page or property) doesn't need the shared one.
    shared_sigs = {tuple(c.text for c in r) for r in shared if len(_filled(r)) >= 3}
    titles = [r for r in shared if len(_filled(r)) < 3]
    split = Split(parts=[], shape="headings")
    bounds = [i for i, _ in heads] + [len(grid)]
    for k, (i, (name, ref)) in enumerate(heads):
        block = grid[i + 1: bounds[k + 1]]
        if k == len(heads) - 1:
            g = next((j for j, r in enumerate(block) if _is_grand(r)), None)
            if g is not None:
                split.grand_rows = [r for r in block[g:] if _is_grand(r)]
                block = block[:g]
        own_header = any(tuple(c.text for c in r) in shared_sigs for r in block)
        rows = (titles if own_header else shared) + [grid[i]] + _mark_total(block, name)
        if ROLL_UP_NAME.search(name):
            split.roll_up, split.roll_up_name = rows, name
            continue
        split.parts.append(Part(name, ref, rows, f"rows under '{grid[i][0].text if grid[i] and not grid[i][0].is_empty else name}' ({ref}), {_span(block)}"))
    if len(split.parts) < 2:
        return None
    return split


def _property_col(grid: Grid) -> tuple[int, int] | None:
    """(header row index, column index) of a Property column in a table header."""
    for r, row in enumerate(grid[:40]):
        if len(_filled(row)) < 4:
            continue
        for c, cell in enumerate(row):
            if isinstance(cell.value, str) and _norm(cell.text) in PROPERTY_HEADERS:
                return r, c
    return None


def by_column(grid: Grid) -> Split | None:
    found = _property_col(grid)
    if found is None:
        return None
    h, col = found
    shared = grid[: h + 1]
    groups: dict[str, list[list[Cell]]] = {}
    first_ref: dict[str, str] = {}
    order: list[str] = []
    grand: list[list[Cell]] = []
    current: str | None = None
    for row in grid[h + 1:]:
        if _is_grand(row):
            grand.append(row)
            current = None
            continue
        cell = row[col] if col < len(row) else None
        if cell is not None and not cell.is_empty and isinstance(cell.value, str) and not _norm(cell.text).startswith("total"):
            current = cell.text.strip()
            if current not in groups:
                groups[current], first_ref[current] = [], cell.ref
                order.append(current)
        elif cell is not None and not cell.is_empty and _norm(cell.text).startswith("total") and len(order) > 1:
            grand.append(row)  # a file-wide Total row in a multi-property file is the file's own roll-up
            current = None
            continue
        if current is None:
            if _filled(row) and order:
                groups[order[-1]].append(row)  # a trailing row (a total for a one-property file) stays with the last
            continue
        groups[current].append(row)
    if not order:
        return None
    split = Split(parts=[], shape="column" if len(order) > 1 else "one property", grand_rows=grand if len(order) > 1 else [])
    header_name = grid[h][col].text
    for name in order:
        if ROLL_UP_NAME.search(name) and len(order) > 1:
            split.roll_up, split.roll_up_name = shared + groups[name], name
            continue
        rows = groups[name]
        split.parts.append(Part(name, first_ref[name], shared + _mark_total(rows, name),
                                f"rows where '{header_name}' is '{name}', {_span(rows)}"))
    return split


def by_sheets(grids: list[Grid], titles: list[str], is_report: Callable[[Grid], bool],
              name_of: Callable[[Grid], tuple[str, str] | None]) -> Split | None:
    """One property per sheet. is_report says whether a sheet holds the kind of report wanted; name_of reads its title."""
    reports = [(g, t) for g, t in zip(grids, titles) if is_report(g)]
    if len(reports) < 2:
        return None
    split = Split(parts=[], shape="sheets")
    for g, title in reports:
        printed = name_of(g)
        name, ref = printed if printed else (title, f"sheet '{title}'")
        if ROLL_UP_SHEET.match(title) or ROLL_UP_NAME.search(name):
            if split.roll_up is None:
                split.roll_up, split.roll_up_name = g, title
            continue
        split.parts.append(Part(name, ref, g, f"sheet '{title}'"))
    if len(split.parts) < 2:
        return None
    return split


def split_grids(grids: list[Grid], titles: list[str], is_report: Callable[[Grid], bool],
                name_of: Callable[[Grid], tuple[str, str] | None], pick: Callable[[list[Grid]], Grid]) -> Split:
    """The properties in one file. Sheets first (each a report), then headings, then a Property column on the sheet
    `pick` chooses. One property when none of those shapes is there."""
    s = by_sheets(grids, titles, is_report, name_of)
    if s:
        return s
    grid = pick(grids)
    s = by_headings(grid)
    if s:
        return s
    s = by_column(grid)
    if s and s.shape == "column":
        return s
    one = s.parts[0] if s and s.parts else None
    printed = name_of(grid)
    if one is not None:  # a Property column with one value names the property
        return Split(parts=[Part(one.name, one.name_ref, grid, "the whole file")])
    name, ref = printed if printed else ("", "")
    return Split(parts=[Part(name, ref, grid, "the whole file")])
