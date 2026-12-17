"""Read the property name from the title rows above a report's header.

Reports usually print the property on the first line ("Larkspur Flats", "Properties: Birch Hollow").
This only reads what is printed; when nothing looks like a name it returns None and the workbook
leaves the property cell blank for the user to type in. It never guesses a name.
"""

from __future__ import annotations

import re

from .readers import Grid

# "Property: X", "Properties = X", "Property Name: X", "Community: X"
_LABELLED = re.compile(r"^\s*(?:propert(?:y|ies)(?:\s+name)?|community|site)\s*[:=]\s*(.*)$", re.I)
# A title row that names the report, not the property.
_REPORT_WORDS = re.compile(
    r"\b(rent\s*roll|income|statement|trailing|t-?12|t-?3|months?|cash\s*flow|operating|report|as\s+of|period|book|"
    r"accrual|cash|budget|summary|detail|totals?|prepared|page|date|ledger|lease|charges|trend|financials?|"
    r"variance|actual|ytd|units?)\b",
    re.I,
)


def _clean(text: str) -> str:
    return re.sub(r"\s+", " ", text).strip(" -:|")


# A Yardi-style property code printed after the name: "Wrenfield Commons (wrnfld)". One lowercase word of 2-10
# letters/digits in brackets at the very end. "(sample data)", "(Phase II)" or "(2)" are kept: they read as part of the name.
_CODE = re.compile(r"\s*\(([a-z][a-z0-9]{1,9})\)\s*$")


def split_code(name: str | None) -> tuple[str | None, str | None]:
    """(name to show, property code) for a printed name. The code is only taken off when what's left is still a name;
    nothing is added or guessed. split_code("Wrenfield Commons (wrnfld)") == ("Wrenfield Commons", "wrnfld")."""
    if not name:
        return name, None
    m = _CODE.search(name)
    if not m:
        return name, None
    rest = name[: m.start()].strip(" -:|")
    if len(rest) < 3 or not re.search(r"[A-Za-z]{3}", rest):
        return name, None
    return rest, m.group(1)


def display_name(name: str | None) -> str | None:
    """The printed property name without a trailing system code, for titles, file names and saved deals."""
    return split_code(name)[0]


def find_property_name(grid: Grid, h_idx: int) -> tuple[str, str] | None:
    """(name as printed, cell ref) from the rows above the header, or None."""
    rows = grid[: min(h_idx, 8)]
    for row in rows:
        for i, c in enumerate(row):
            if not isinstance(c.value, str):
                continue
            m = _LABELLED.match(c.value)
            if not m:
                continue
            if _clean(m.group(1)):
                return _clean(m.group(1)), c.ref
            # "Property:" in one cell and the name in the next
            for nxt in row[i + 1 : i + 3]:
                if isinstance(nxt.value, str) and _clean(nxt.value):
                    return _clean(nxt.value), nxt.ref
    for row in rows:
        filled = [c for c in row if not c.is_empty]
        if len(filled) != 1 or not isinstance(filled[0].value, str):
            continue  # a title line holds one piece of text
        text = _clean(filled[0].value)
        if len(text) < 3 or len(text) > 80 or not re.search(r"[A-Za-z]{3}", text):
            continue
        if _REPORT_WORDS.search(text) or re.search(r"\d{1,2}/\d{1,2}/\d{2,4}|\d{4}-\d{2}", text):
            continue
        return text, filled[0].ref
    return None
