"""Concessions and other charges on the rent roll: effective rent, and charges that aren't rent.

The rent rolls below are made up in the test. Every expected number is worked out by hand in the comments,
never by running the parser.

One row per unit, with a "Recurring Concession" column:
  101  market 1,500  rent 1,450  concession (50.00)  occupied
  102  market 1,500  rent 1,500  no concession       occupied
  103  market 1,600  rent 1,550  concession 100      occupied   (printed positive: still a discount, and a mixed-sign warning)
  104  market 1,600  no rent     concession 25       vacant     (left out of the totals, info flag)
  105  market 1,500  rent 1,400  concession 800      occupied   (more than half the rent: warning, may be one-time)
  In-place rent, occupied: 1,450 + 1,500 + 1,550 + 1,400 = 5,900 over 4 units
  Concessions: 50 + 100 + 800 = 950 over 3 units;  effective rent 5,900 - 950 = 4,950;  average 4,950 / 4 = 1,237.50
  Concessions % of in-place rent: 950 / 5,900

One row per lease charge:
  201  occupied  RENT 1,150   CONC -100   PET 25
  202  occupied  RENT 1,200   RUBS 60
  203  vacant
  In-place rent 1,150 + 1,200 = 2,350;  concessions 100 on 1 unit;  effective 2,250;  average 1,125
  Other charges: PET 25 + RUBS 60 = 85 (the concession is not netted into them);  per occupied unit 85 / 2 = 42.50
"""

from __future__ import annotations

import io
import json
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

from oyu.pipeline import process, to_workbook
from oyu.rentroll import CONC, is_concession_code

try:
    from test_workbook import needs_lo, recalculated
except ImportError:  # pragma: no cover
    from tests.test_workbook import needs_lo, recalculated

FIX = Path(__file__).parent / "fixtures"

SINGLE = [
    ["Unit", "Market Rent", "Lease Rent", "Recurring Concession", "Status"],
    [101, 1500, 1450, "(50.00)", "Occupied"],
    [102, 1500, 1500, "", "Occupied"],
    [103, 1600, 1550, 100, "Occupied"],
    [104, 1600, "", 25, "Vacant"],
    [105, 1500, 1400, 800, "Occupied"],
]
MULTI = [
    ["Unit", "Market Rent", "Status", "Charge Code", "Amount"],
    [201, 1200, "Occupied", "RENT", 1150],
    [None, None, None, "CONC", -100],
    [None, None, None, "PET", 25],
    [202, 1200, "Occupied", "RENT", 1200],
    [None, None, None, "RUBS", 60],
    [203, 1200, "Vacant", None, None],
]


def csv(rows: list[list]) -> bytes:
    return "\n".join(",".join("" if c is None else f'"{c}"' for c in r) for r in rows).encode()


def xlsx(rows: list[list]) -> bytes:
    wb = Workbook()
    for r in rows:
        wb.active.append(r)
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def metrics(rep) -> dict:
    return {m.name: m.value for _, m in rep.metrics}


def single():
    return process(rent_roll=(csv(SINGLE), "rr.csv"))


def multi():
    return process(rent_roll=(xlsx(MULTI), "rr.xlsx"))


def test_concession_column_gives_effective_rent():
    m = metrics(single())
    assert m["In-place rent, occupied units (monthly)"] == pytest.approx(5900)
    assert m[CONC["count"]] == 3
    assert m[CONC["total"]] == pytest.approx(950)
    assert m[CONC["effective"]] == pytest.approx(4950)
    assert m[CONC["avg_effective"]] == pytest.approx(1237.50)
    assert m[CONC["pct"]] == pytest.approx(950 / 5900)


def test_concession_flags():
    rep = single()
    msgs = [(f.severity, f.message) for f in rep.flags]
    assert any(s == "info" and "recurring monthly concession" in t for s, t in msgs)
    assert any(s == "warning" and "both positive and negative" in t for s, t in msgs)
    assert any(s == "warning" and "Unit 105" in t and "one-time" in t for s, t in msgs)
    assert any(s == "info" and "Unit 104" in t and "isn't occupied" in t for s, t in msgs)
    assert not any("Unit 101" in t for _, t in msgs)


def test_concession_charge_codes_are_not_other_charges():
    rep = multi()
    m = metrics(rep)
    assert m["In-place rent, occupied units (monthly)"] == pytest.approx(2350)
    assert m[CONC["count"]] == 1
    assert m[CONC["total"]] == pytest.approx(100)
    assert m[CONC["effective"]] == pytest.approx(2250)
    assert m[CONC["avg_effective"]] == pytest.approx(1125)
    assert m[CONC["other"]] == pytest.approx(85)
    assert m[CONC["other_per_unit"]] == pytest.approx(42.50)
    assert any("read as concessions" in f.message and "conc" in f.message for f in rep.flags)


def test_concession_code_words():
    for code in ("CONC", "Concession", "Move-In Special", "Rent Discount", "Free Rent", "PROMO"):
        assert is_concession_code(code), code
    for code in ("RENT", "PET", "RUBS", "Parking", "Concrete Repair Fee"):
        assert not is_concession_code(code), code


def test_concession_words_in_other_headers_are_not_read_as_rent_or_concession():
    rows = [["Unit", "Market Rent", "Rent Concession Type", "Concession End Date", "Rent Amt", "Status"],
            [1, 1000, "Look and lease", "2027-01-31", 950, "Occupied"],
            [2, 1000, "", "", 1000, "Occupied"]]
    rep = process(rent_roll=(csv(rows), "rr.csv"))
    m = metrics(rep)
    assert m["In-place rent, occupied units (monthly)"] == pytest.approx(1950)  # from "Rent Amt", not the concession type
    assert CONC["total"] not in m  # no dollar concession column, so no concession metrics
    assert rep.rent_roll.columns["rent"] == "Rent Amt"


def test_no_concession_column_means_no_concession_metrics():
    m = metrics(process(rent_roll=(csv([[r[0], r[1], r[2], r[4]] for r in SINGLE]), "rr.csv")))
    assert not any(k in m for k in CONC.values())


def test_entrata_shaped_file_matches_the_generator():
    exp = json.loads((FIX / "pms" / "expected.json").read_text())["rent_rolls"]
    m = metrics(process(rent_roll=((FIX / "pms" / "entrata-rent-roll.csv").read_bytes(), "entrata-rent-roll.csv")))
    e = exp["entrata-rent-roll.csv"]
    assert m[CONC["total"]] == pytest.approx(e["concessions_monthly"]) and m[CONC["count"]] == e["concession_units"]
    assert m[CONC["effective"]] == pytest.approx(e["inplace_rent_occupied"] - e["concessions_monthly"])
    y = metrics(process(rent_roll=((FIX / "pms" / "yardi-rent-roll.xlsx").read_bytes(), "yardi-rent-roll.xlsx")))
    assert y[CONC["other"]] == pytest.approx(exp["yardi-rent-roll.xlsx"]["other_charges_occupied"])


def test_workbook_has_effective_rent_column_and_formulas():
    wb = load_workbook(io.BytesIO(to_workbook(single())))
    ws = wb["Rent Roll (clean)"]
    head = [c.value for c in ws[1]]
    assert {"Concession (monthly)", "Effective rent", "Concession cell"} <= set(head)
    eff = head.index("Effective rent")
    assert str(ws.cell(row=2, column=eff + 1).value).startswith("=")
    f = {r[1].value: r[2].value for r in wb["Summary"].iter_rows(min_row=12) if r[1].value}
    for name in CONC.values():
        if name in f:
            assert str(f[name]).startswith("="), name
    link = {r[0].value: r[2].value for r in load_workbook(io.BytesIO(to_workbook(single())), data_only=True)["Model Link"].iter_rows(min_row=2)}
    assert link["concessions_monthly"] == pytest.approx(950) and link["avg_effective_rent"] == pytest.approx(1237.50)


@needs_lo
@pytest.mark.parametrize("make", [single, multi])
def test_formulas_recalculate_to_the_hand_numbers(make):
    rep = make()
    wb = recalculated(to_workbook(rep, cached_values=False))
    got = {r[1].value: r[2].value for r in wb["Summary"].iter_rows(min_row=12) if r[1].value}
    for _, mm in rep.metrics:
        if isinstance(mm.value, (int, float)):
            assert got[mm.name] == pytest.approx(mm.value), mm.name
    assert got[CONC["effective"]] == pytest.approx(4950 if make is single else 2250)
