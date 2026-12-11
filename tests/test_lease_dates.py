"""Lease date checks: dates that can't be right get a warning naming the cell. Nothing is changed or dropped.

Made up in the test, as of Nov 30, 2026:
  1  occupied  move-in 01/01/2026  lease 01/01/2026 - 12/31/2026   fine
  2  occupied                      lease 06/01/2026 - 05/31/2026   end before start            -> issue
  3  occupied                      lease 01/01/2026 - 12/31/2062   typo year (and 36 yrs x 12 + 11 = 443 months)  -> issue (one unit, two warnings)
  4  occupied                      lease 01/01/2025 - 12/31/2028   47 months, over 36          -> issue
  5  occupied  move-in 03/15/2026  lease 01/01/2026 - 12/31/2026   moved in 73 days after start -> issue
  6  occupied                      lease 12/01/2026 - 11/30/2027   starts after as-of: a note only (likely an early renewal)
  7  occupied  move-in 01/01/2024  lease 12/15/2026 - 12/14/2027   starts after as-of, but moved in long ago: nothing
  8  vacant    resident Pat Doe    lease 01/01/2026 - 06/30/2027   vacant with a current resident -> issue
  9  vacant
  Units with a lease date issue: 2, 3, 4, 5, 8 = 5
"""

from __future__ import annotations

import io
from datetime import date

from openpyxl import load_workbook

from oyu.pipeline import process, to_workbook
from oyu.rentroll import DATE_CHECK_METRIC

try:
    from test_workbook import needs_lo, recalculated
except ImportError:  # pragma: no cover
    from tests.test_workbook import needs_lo, recalculated

RR = [
    ["Unit", "Resident", "Lease Rent", "Status", "Move In", "Lease Start", "Lease End"],
    [1, "A One", 1000, "Occupied", "01/01/2026", "01/01/2026", "12/31/2026"],
    [2, "B Two", 1000, "Occupied", "", "06/01/2026", "05/31/2026"],
    [3, "C Three", 1000, "Occupied", "", "01/01/2026", "12/31/2062"],
    [4, "D Four", 1000, "Occupied", "", "01/01/2025", "12/31/2028"],
    [5, "E Five", 1000, "Occupied", "03/15/2026", "01/01/2026", "12/31/2026"],
    [6, "F Six", 1000, "Occupied", "", "12/01/2026", "11/30/2027"],
    [7, "G Seven", 1000, "Occupied", "01/01/2024", "12/15/2026", "12/14/2027"],
    [8, "Pat Doe", "", "Vacant", "", "01/01/2026", "06/30/2027"],
    [9, "", "", "Vacant", "", "", ""],
]


def report():
    return process(rent_roll=("\n".join(",".join(str(c) for c in r) for r in RR).encode(), "rr.csv"), as_of=date(2026, 11, 30))


def warnings_for(rep, unit: str) -> list[str]:
    return [f.message for f in rep.flags if f.severity == "warning" and f.message.startswith(f"Unit {unit}:") and "lease dates" in f.message]


def test_each_bad_date_gets_a_warning_and_good_ones_dont():
    rep = report()
    assert "on or before lease start" in warnings_for(rep, "2")[0]
    assert any("looks like a typo" in w for w in warnings_for(rep, "3"))
    assert any("443 months" in w for w in warnings_for(rep, "3"))
    assert "47 months" in warnings_for(rep, "4")[0]
    assert "after lease start" in warnings_for(rep, "5")[0]
    assert "Pat Doe" in warnings_for(rep, "8")[0]
    for ok in ("1", "6", "7", "9"):
        assert warnings_for(rep, ok) == [], ok


def test_future_start_is_a_note_not_a_problem():
    rep = report()
    note = [f for f in rep.flags if "lease starting after the as-of date" in f.message]
    assert len(note) == 1 and note[0].severity == "info" and ": 6." in note[0].message  # unit 7 moved in long ago


def test_count_and_workbook_column():
    rep = report()
    assert {m.name: m.value for _, m in rep.metrics}[DATE_CHECK_METRIC] == 5
    assert {u.unit for u in rep.rent_roll.units if u.date_issue} == {"2", "3", "4", "5", "8"}
    assert next(u for u in rep.rent_roll.units if u.unit == "3").refs["lease_end"].endswith("G4")  # the cell to fix
    ws = load_workbook(io.BytesIO(to_workbook(rep)))["Rent Roll (clean)"]
    head = [c.value for c in ws[1]]
    col = head.index("Lease date check") + 1
    assert sum(1 for r in range(2, ws.max_row + 1) if ws.cell(row=r, column=col).value) == 5


def test_sample_files_have_no_lease_date_issues():
    from pathlib import Path
    root = Path(__file__).parent.parent
    rep = process(rent_roll=((root / "samples" / "larkspur-flats-rent-roll.xlsx").read_bytes(), "larkspur-flats-rent-roll.xlsx"))
    assert {m.name: m.value for _, m in rep.metrics}[DATE_CHECK_METRIC] == 0


@needs_lo
def test_count_formula_recalculates():
    rep = report()
    wb = recalculated(to_workbook(rep, cached_values=False))
    got = {r[1].value: r[2].value for r in wb["Summary"].iter_rows(min_row=12) if r[1].value}
    assert got[DATE_CHECK_METRIC] == 5
