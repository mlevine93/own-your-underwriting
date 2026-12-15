"""Proven renovation premium: renovated vs classic in-place rent from the rent roll (Unit Mix table), the reference
next to the Pro Forma renovation input, and the Deal Summary "Value-add" lines.

The rent roll is built here with rents chosen by hand, so every expected number below is worked out on paper:
  1 bed: classic 1,000 and 1,100 (avg 1,050); renovated 1,250 -> premium 200 over 1 renovated unit
  2 bed: classic 1,400 and 1,500 (avg 1,450); renovated 1,600 and 1,800 (avg 1,700) -> premium 250 over 2 units
  weighted = (200 x 1 + 250 x 2) / 3 = 233.33
Vacant units never count. "Partial" says neither, so that unit is left unmarked with an info flag.
"""

from __future__ import annotations

import io
import json
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

from oyu.pipeline import process, to_workbook
from oyu.readers import Cell
from oyu.rentroll import Unit, _read_finish
from oyu.workbook import RH

try:
    from test_workbook import needs_lo, recalculated
except ImportError:  # pragma: no cover
    from tests.test_workbook import needs_lo, recalculated

ROOT = Path(__file__).parent.parent
LABEL = "Proven renovation premium (rent roll, $/month)"
ROWS = [  # unit, floorplan, sq ft, status, market, rent, renovated column
    ("101", "1x1", 700, "Occupied", 1300, 1000, "Classic"),
    ("102", "1x1", 700, "Occupied", 1300, 1100, "Classic"),
    ("103", "1x1", 700, "Occupied", 1300, 1250, "Renovated"),
    ("104", "1x1", 700, "Vacant", 1300, None, "Renovated"),
    ("201", "2x2", 1000, "Occupied", 1800, 1400, "Classic"),
    ("202", "2x2", 1000, "Occupied", 1800, 1600, "Renovated"),
    ("203", "2x2", 1000, "Occupied", 1800, 1800, "Yes"),
    ("204", "2x2", 1000, "Occupied", 1800, 1500, "Not Renovated"),
    ("205", "2x2", 1000, "Occupied", 1800, 1550, "Partial"),
]


def rent_roll(rows=ROWS, header="Renovated") -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.append(["Unit", "Floorplan", "Sq Ft", "Status", "Market Rent", "Rent", header])
    for r in rows:
        ws.append(list(r))
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def run(data=None):
    s = ROOT / "samples"
    return process(rent_roll=(data or rent_roll(), "reno-rent-roll.xlsx"),
                   t12=((s / "larkspur-flats-t12.xlsx").read_bytes(), "larkspur-flats-t12.xlsx"))


def table(ws):
    top = next(r for r in range(1, ws.max_row + 1) if ws.cell(row=r, column=1).value == "Renovation premium proven on the rent roll")
    out, r = {}, top + 2
    while ws.cell(row=r, column=1).value:
        out[ws.cell(row=r, column=1).value] = [ws.cell(row=r, column=c).value for c in range(2, 8)]
        if str(ws.cell(row=r, column=1).value).startswith("Weighted"):
            break
        r += 1
    return out


def label_value(ws, label):
    return next(ws.cell(row=r, column=2).value for r in range(1, ws.max_row + 1) if ws.cell(row=r, column=1).value == label)


def test_finish_words():
    def read(value=None, floorplan=""):
        u = Unit("1", floorplan, None, None, None, "occupied", "", "", None, None, "A2")
        cols, row, unknown = ({"finish": 0}, [Cell(value, "G2")], []) if value is not None else ({}, [], [])
        _read_finish(u, row, cols, unknown)
        return u.finish, len(unknown)
    assert read("Renovated") == ("Renovated", 0)
    assert read("Y") == ("Renovated", 0)
    assert read("Classic") == ("Classic", 0)
    assert read("Not Renovated") == ("Classic", 0)
    assert read("Unrenovated") == ("Classic", 0)
    assert read("Partial") == ("", 1)
    assert read(floorplan="A1 Renovated") == ("Renovated", 0)
    assert read(floorplan="B2 - Classic") == ("Classic", 0)
    assert read(floorplan="A1 Unrenovated") == ("Classic", 0)
    assert read(floorplan="A1R") == ("", 0)  # a one-letter code is never guessed
    assert read(floorplan="A1 - 1x1") == ("", 0)


def test_parsed_units_and_flag():
    rep = run()
    fin = {u.unit: u.finish for u in rep.rent_roll.units}
    assert fin == {"101": "Classic", "102": "Classic", "103": "Renovated", "104": "Renovated", "201": "Classic",
                   "202": "Renovated", "203": "Renovated", "204": "Classic", "205": ""}
    assert any("Partial" in f.message and f.severity == "info" for f in rep.flags)


def test_header_must_match_exactly():
    rep = run(rent_roll(header="Renovation Date"))
    assert all(u.finish == "" for u in rep.rent_roll.units)


def test_unit_mix_table_and_links():
    wb = load_workbook(io.BytesIO(to_workbook(run())), data_only=True)
    t = table(wb["Unit Mix"])
    assert t["1 bed"][:5] == pytest.approx([2, 1050, 1, 1250, 200])
    assert t["1 bed"][5] == pytest.approx(200 / 1050)
    assert t["2 bed"][:5] == pytest.approx([2, 1450, 2, 1700, 250])
    w = (200 * 1 + 250 * 2) / 3
    assert t["Weighted premium (by renovated units)"][4] == pytest.approx(w)
    assert wb["Pro Forma"].cell(row=RH + 3, column=3).value == pytest.approx(w)
    assert wb["Pro Forma"].cell(row=RH + 3, column=2).value is None  # reference only, never typed for you
    assert label_value(wb["Deal Summary"], LABEL) == pytest.approx(w)


def test_no_finish_shown_stays_blank():
    s = ROOT / "samples"
    rep = process(rent_roll=((s / "larkspur-flats-rent-roll.xlsx").read_bytes(), "larkspur-flats-rent-roll.xlsx"),
                  t12=((s / "larkspur-flats-t12.xlsx").read_bytes(), "larkspur-flats-t12.xlsx"))
    wb = load_workbook(io.BytesIO(to_workbook(rep)), data_only=True)
    assert label_value(wb["Deal Summary"], LABEL) in ("", None)  # no finish shown, so no premium
    assert wb["Pro Forma"].cell(row=RH + 3, column=3).value in ("", None)


@needs_lo
def test_marking_a_unit_by_hand_recalculates():
    wb = load_workbook(io.BytesIO(to_workbook(run(), cached_values=False)))
    ws = wb["Rent Roll (clean)"]
    hdr = next(r for r in range(1, 15) if ws.cell(row=r, column=1).value == "Unit")
    col = next(c for c in range(1, ws.max_column + 1) if ws.cell(row=hdr, column=c).value == "Finish (Renovated / Classic)")
    row = next(r for r in range(hdr + 1, ws.max_row + 1) if str(ws.cell(row=r, column=1).value) == "205")
    ws.cell(row=row, column=col, value="Renovated")  # 2 bed renovated now 1,600 / 1,800 / 1,550 -> avg 1,650
    buf = io.BytesIO()
    wb.save(buf)
    out = recalculated(buf.getvalue())
    t = table(out["Unit Mix"])
    assert t["2 bed"][:5] == pytest.approx([2, 1450, 3, 1650, 200])
    w = (200 * 1 + 200 * 3) / 4
    assert t["Weighted premium (by renovated units)"][4] == pytest.approx(w)
    assert label_value(out["Deal Summary"], LABEL) == pytest.approx(w)


@needs_lo
def test_every_stored_value_matches_libreoffice():
    from oyu.workbook import build
    book = build(run())
    wb = recalculated(book.save(with_cache=False))
    wrong = []
    for title, cache in book.cache.items():
        for ref, want in cache.items():
            got = wb[title][ref].value
            if want in ("", None) and got in ("", None):
                continue
            if isinstance(want, (int, float)) and isinstance(got, (int, float)) and abs(want - got) <= 1e-6 * max(1.0, abs(want)):
                continue
            if want != got and not hasattr(got, "date"):
                wrong.append((title, ref, want, got))
    assert not wrong, wrong[:10]
