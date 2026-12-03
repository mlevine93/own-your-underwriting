"""Synthetic property-management export shapes (tests/fixtures/pms, built by scripts/make_pms_samples.py).

Expected values come from expected.json, which the generator computes from its own data.
Files the parser can't handle yet are marked xfail(strict=True): when a fix makes one pass,
the test suite fails until the xfail mark is removed, so progress is never silent.
"""

from __future__ import annotations

import json
from datetime import date
from pathlib import Path

import pytest

from oyu.readers import read_path
from oyu.rentroll import parse_rent_roll
from oyu.t12 import parse_t12

FIX = Path(__file__).resolve().parent / "fixtures" / "pms"
EXPECTED = json.loads((FIX / "expected.json").read_text())
AS_OF = date.fromisoformat(EXPECTED["as_of"])

KNOWN_GAPS = {
    "yardi-rent-roll.xlsx": "two-row header, one row per charge, future-resident section repeats a unit",
    "appfolio-rent-roll.xlsx": "property group row read as a unit; 'Notice-Unrented' counted as vacant",
    "resman-rent-roll.xlsx": "merged 'Rent' header over Market/Lease: market rent read as in-place rent",
    "entrata-t12.csv": "no section headers: 'Utility Reimbursement' and 'Model/Admin Units' are ambiguous",
    "appfolio-t12.xlsx": "24 months with a 24-month Total column: every line flagged",
    "resman-t12.xlsx": "losses printed as positive numbers under a 'Less:' heading",
}


def _mark(name):
    return pytest.param(name, marks=pytest.mark.xfail(reason=KNOWN_GAPS[name], strict=True)) if name in KNOWN_GAPS else name


def _metric(result, name, default=None):
    try:
        return result.metric(name)
    except KeyError:
        return default


@pytest.mark.parametrize("name", [_mark(n) for n in EXPECTED["rent_rolls"]])
def test_pms_rent_roll(name):
    e = EXPECTED["rent_rolls"][name]
    rr = parse_rent_roll(read_path(FIX / name), as_of=AS_OF)
    r = rr.result
    assert r.metric("Total units") == e["total_units"]
    assert r.metric("Occupied units") == e["occupied"]
    assert r.metric("Vacant units") == e["vacant"]
    assert _metric(r, "Non-revenue units (model/down)", 0) == e["non_revenue"]
    assert r.metric("Market rent, all units (monthly)") == pytest.approx(e["market_rent_monthly"], abs=0.01)
    assert r.metric("In-place rent, occupied units (monthly)") == pytest.approx(e["inplace_rent_occupied"], abs=0.01)
    assert r.metric("Total rentable sq ft") == pytest.approx(e["total_sqft"], abs=0.01)
    assert not [f for f in r.flags if f.severity == "error"]


@pytest.mark.parametrize("name", [_mark(n) for n in EXPECTED["t12s"]])
def test_pms_t12(name):
    e = EXPECTED["t12s"][name]
    t = parse_t12(read_path(FIX / name))
    r = t.result
    assert r.metric("Total income (T-12)") == pytest.approx(e["total_income"], abs=0.01)
    assert r.metric("Total operating expenses (T-12)") == pytest.approx(e["total_expenses"], abs=0.01)
    assert r.metric("NOI (T-12)") == pytest.approx(e["noi"], abs=0.01)
    assert r.metric("NOI (T-3 annualized)") == pytest.approx(e["noi_t3"], abs=0.01)
    assert r.metric("Below-NOI items (T-12)") == pytest.approx(e["below_line"], abs=0.01)
    got = {i.label: i.category for i in t.items}
    assert got == e["lines"]
    assert not [f for f in r.flags if f.severity == "error"]
    if e["file_has_noi_row"]:
        assert any("NOI ties" in f.message for f in r.flags)
