"""Unit mix by bedroom count, read from a beds column or the floorplan names. Never guessed.

Larkspur Flats (scripts/make_samples.py): 16 "A1 - 1x1" at 1,450, 24 "B1 - 2x2" at 1,850, 8 "C1 - 3x2" at 2,250.
  Bedrooms: 16 x 1 + 24 x 2 + 8 x 3 = 88.  Market rent 23,200 + 44,400 + 18,000 = 85,600;  per bedroom 85,600 / 88.

Made-up file with Beds / Baths columns (they win over the floorplan name):
  1  beds 0   baths 1  500 sf  market 1,000  rent 1,000  occupied   -> Studio
  2  beds 1            700 sf  market 1,200  rent 1,150  occupied   -> 1 bed
  3  beds 1            750 sf  market 1,300              vacant     -> 1 bed
  4  beds 4  baths 2 1,500 sf  market 2,500  rent 2,400  occupied   -> 4+ bed
  5  (blank)           600 sf  market 1,100  rent 1,100  occupied   -> Not shown (floorplan "A1" says nothing)
  6  beds "two"        800 sf  market 1,500  rent 1,500  occupied   -> warning, Not shown
  1 bed row: 2 units, 1 occupied, avg sq ft 725, avg market 1,250, avg in-place 1,150.
  Not every unit has a count, so no Total bedrooms metric.
"""

from __future__ import annotations

import io
import json
from pathlib import Path

import pytest
from openpyxl import load_workbook

from oyu.pipeline import process, to_workbook
from oyu.rentroll import bed_bath

try:
    from test_workbook import needs_lo, recalculated
except ImportError:  # pragma: no cover
    from tests.test_workbook import needs_lo, recalculated

ROOT = Path(__file__).parent.parent
FIX = Path(__file__).parent / "fixtures"

COLS = [
    ["Unit", "Floorplan", "Beds", "Baths", "Sq Ft", "Market Rent", "Lease Rent", "Status"],
    [1, "S1", 0, 1, 500, 1000, 1000, "Occupied"],
    [2, "A1", 1, "", 700, 1200, 1150, "Occupied"],
    [3, "A1", 1, "", 750, 1300, "", "Vacant"],
    [4, "D1", 4, 2, 1500, 2500, 2400, "Occupied"],
    [5, "A1", "", "", 600, 1100, 1100, "Occupied"],
    [6, "B1", "two", "", 800, 1500, 1500, "Occupied"],
]


def csv(rows: list[list]) -> bytes:
    return "\n".join(",".join("" if c is None else str(c) for c in r) for r in rows).encode()


def larkspur():
    return process(rent_roll=((ROOT / "samples" / "larkspur-flats-rent-roll.xlsx").read_bytes(), "larkspur-flats-rent-roll.xlsx"))


def columns_file():
    return process(rent_roll=(csv(COLS), "rr.csv"))


@pytest.mark.parametrize("text,want", [
    ("A1 - 1x1", (1, 1)), ("2x2.5", (2, 2.5)), ("2 BR / 2 BA", (2, 2)), ("2 Bed 1 Bath", (2, 1)), ("2-Bed 2-Bath", (2, 2)),
    ("2bd2ba", (2, 2)), ("1 Bedroom 1 Bathroom", (1, 1)), ("1/1", (1, 1)), ("2/1.5", (2, 1.5)), ("Studio", (0, None)),
    ("Studio 1 Bath", (0, 1)), ("Efficiency", (0, None)), ("3BR", (3, None)),
    ("A1", None), ("B2", None), ("12x40", None), ("S1", None), ("A1/2", None), ("Jr 1 Bed", None), ("", None),
])
def test_bed_bath_patterns(text, want):
    assert bed_bath(text) == want


def test_larkspur_bedroom_mix():
    rep = larkspur()
    mix = {r["Bedrooms"]: r for r in rep.rent_roll.bed_mix}
    assert [r["Bedrooms"] for r in rep.rent_roll.bed_mix] == ["1 bed", "2 bed", "3 bed"]
    assert (mix["1 bed"]["Units"], mix["2 bed"]["Units"], mix["3 bed"]["Units"]) == (16, 24, 8)
    assert mix["2 bed"]["Avg market rent"] == pytest.approx(1850) and mix["2 bed"]["% of units"] == pytest.approx(24 / 48)
    m = {x.name: x.value for _, x in rep.metrics}
    assert m["Total bedrooms"] == 88
    assert m["Average market rent per bedroom"] == pytest.approx(85600 / 88)


def test_beds_column_wins_and_unknowns_are_not_shown():
    rep = columns_file()
    mix = {r["Bedrooms"]: r for r in rep.rent_roll.bed_mix}
    assert list(mix) == ["Studio", "1 bed", "4+ bed", "Not shown"]
    assert (mix["Studio"]["Units"], mix["1 bed"]["Units"], mix["4+ bed"]["Units"], mix["Not shown"]["Units"]) == (1, 2, 1, 2)
    one = mix["1 bed"]
    assert (one["Occupied"], one["Avg sq ft"], one["Avg market rent"], one["Avg in-place rent (occupied)"]) == (1, 725, 1250, 1150)
    m = {x.name for _, x in rep.metrics}
    assert "Total bedrooms" not in m  # two units don't say
    assert any(f.severity == "warning" and "Unit 6" in f.message and "two" in f.message for f in rep.flags)
    assert any("'Not shown'" in f.message for f in rep.flags)


def test_plan_codes_alone_give_no_bedroom_mix():
    rep = process(rent_roll=((FIX / "pms" / "yardi-rent-roll.xlsx").read_bytes(), "yardi-rent-roll.xlsx"))
    assert rep.rent_roll.bed_mix == []
    assert any("no bedroom mix" in f.message for f in rep.flags)
    assert "Beds" not in [c.value for c in load_workbook(io.BytesIO(to_workbook(rep)))["Rent Roll (clean)"][1]]


def test_appfolio_bed_bath_column_matches_the_generator():
    exp = json.loads((FIX / "pms" / "expected.json").read_text())["rent_rolls"]["appfolio-rent-roll.xlsx"]
    rep = process(rent_roll=((FIX / "pms" / "appfolio-rent-roll.xlsx").read_bytes(), "appfolio-rent-roll.xlsx"))
    assert {r["Bedrooms"]: r["Units"] for r in rep.rent_roll.bed_mix} == exp["units_by_bedrooms"]
    assert {x.name: x.value for _, x in rep.metrics}["Total bedrooms"] == exp["total_bedrooms"]


def test_model_link_bedroom_keys():
    wb = load_workbook(io.BytesIO(to_workbook(larkspur())), data_only=True)
    link = {r[0].value: r[2].value for r in wb["Model Link"].iter_rows(min_row=2)}
    assert link["units_2bed"] == 24 and link["avg_market_rent_3bed"] == pytest.approx(2250)
    assert link["units_studio"] is None and link["total_bedrooms"] == 88


@needs_lo
@pytest.mark.parametrize("make", [larkspur, columns_file])
def test_bedroom_table_recalculates(make):
    rep = make()
    wb = recalculated(to_workbook(rep, cached_values=False))
    ws = wb["Unit Mix"]
    rows = list(ws.iter_rows(values_only=True))
    start = next(i for i, r in enumerate(rows) if r[0] == "By bedrooms") + 2
    for want in rep.rent_roll.bed_mix:
        got = rows[start]
        assert got[0] == want["Bedrooms"]
        for i, k in enumerate(["Units", "% of units", "Occupied", "Occupancy", "Avg sq ft", "Avg market rent", "Avg in-place rent (occupied)"], start=1):
            assert (got[i] in (None, "") if want[k] is None else got[i] == pytest.approx(want[k])), (want["Bedrooms"], k)
        start += 1
    got = {r[1].value: r[2].value for r in wb["Summary"].iter_rows(min_row=12) if r[1].value}
    for _, mm in rep.metrics:
        if isinstance(mm.value, (int, float)):
            assert got[mm.name] == pytest.approx(mm.value), mm.name
