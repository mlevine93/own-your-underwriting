"""Lease expirations in dollars: how much in-place rent rolls each month, and month-to-month vs holdover.

The rent roll below is made up in the test, as of Nov 30, 2026. Every expected number is worked out by hand.

  1  rent   900  lease end MTM          -> marked month-to-month
  2  rent   950  lease end 2026-10-31   -> past its end date (holdover)
  3  rent 1,000  lease end 2026-12-15   -> Dec 2026
  4  rent 1,100  lease end 2027-11-30   -> 12+ months (the 12-month window ends Oct 31, 2027)
  5  rent 1,050  lease end 2027-10-31   -> Oct 2027
  6  vacant
  7  rent 1,000  lease end 2026-11-30   -> Nov 2026 (ends on the as-of date: not expired)
  In-place rent: 900 + 950 + 1,000 + 1,100 + 1,050 + 1,000 = 6,000
  Next 12 months: units 3, 5, 7 = 3 leases, 3,050 of rent = 3,050 / 6,000
  Month-to-month or past lease end: 900 + 950 = 1,850 = 1,850 / 6,000
"""

from __future__ import annotations

import io
from datetime import date

import pytest
from openpyxl import load_workbook

from oyu.pipeline import process, to_workbook
from oyu.rentroll import EXP

try:
    from test_workbook import needs_lo, recalculated
except ImportError:  # pragma: no cover
    from tests.test_workbook import needs_lo, recalculated

RR = [
    ["Unit", "Market Rent", "Lease Rent", "Status", "Lease End"],
    [1, 1000, 900, "Occupied", "MTM"],
    [2, 1000, 950, "Occupied", "10/31/2026"],
    [3, 1000, 1000, "Occupied", "12/15/2026"],
    [4, 1000, 1100, "Occupied", "11/30/2027"],
    [5, 1000, 1050, "Occupied", "10/31/2027"],
    [6, 1000, "", "Vacant", ""],
    [7, 1000, 1000, "Occupied", "11/30/2026"],
]
AS_OF = date(2026, 11, 30)


def report():
    data = "\n".join(",".join(str(c) for c in r) for r in RR).encode()
    return process(rent_roll=(data, "rr.csv"), as_of=AS_OF)


def test_rent_by_expiration_bucket():
    exp = {e["Period"]: e for e in report().rent_roll.expirations}
    first = exp["Expired / month-to-month"]
    assert (first["Leases"], first["Rent"]) == (2, 1850)
    assert (first["Month-to-month"], first["Holdover"], first["Month-to-month rent"], first["Holdover rent"]) == (1, 1, 900, 950)
    assert (exp["2026-11"]["Leases"], exp["2026-11"]["Rent"]) == (1, 1000)
    assert (exp["2026-12"]["Leases"], exp["2026-12"]["Rent"]) == (1, 1000)
    assert (exp["2027-10"]["Leases"], exp["2027-10"]["Rent"]) == (1, 1050)
    assert (exp["12+ months"]["Leases"], exp["12+ months"]["Rent"]) == (1, 1100)
    assert sum(e["Rent"] for e in exp.values()) == 6000


def test_rollover_metrics():
    m = {x.name: x.value for _, x in report().metrics}
    assert m[EXP["count"]] == 3
    assert m[EXP["rent"]] == pytest.approx(3050)
    assert m[EXP["pct"]] == pytest.approx(3050 / 6000)
    assert m[EXP["mtm_pct"]] == pytest.approx(1850 / 6000)


def test_expirations_tab_has_rent_columns_and_split():
    wb = load_workbook(io.BytesIO(to_workbook(report())), data_only=True)
    ws = wb["Lease Expirations"]
    assert [c.value for c in ws[5]][4:7] == ["In-place rent expiring (monthly)", "% of in-place rent", "Cumulative % of rent"]
    rows = {r[0]: r for r in ws.iter_rows(min_row=6, values_only=True) if isinstance(r[0], str)}
    assert rows["Expired / month-to-month"][4] == pytest.approx(1850) and rows["Expired / month-to-month"][5] == pytest.approx(1850 / 6000)
    assert rows["Total (equals occupied units)"][4] == pytest.approx(6000) and rows["Total (equals occupied units)"][5] == "Ties to in-place rent"
    assert (rows["Marked month-to-month"][1], rows["Marked month-to-month"][4]) == (1, 900)
    assert (rows["Past lease end (holdover)"][1], rows["Past lease end (holdover)"][4]) == (1, 950)
    link = {r[0].value: r[2].value for r in wb["Model Link"].iter_rows(min_row=2)}
    assert link["rent_expiring_12m_pct"] == pytest.approx(3050 / 6000) and link["leases_expiring_12m"] == 3


@needs_lo
def test_formulas_recalculate_to_the_hand_numbers():
    rep = report()
    wb = recalculated(to_workbook(rep, cached_values=False))
    rows = {r[0]: r for r in wb["Lease Expirations"].iter_rows(min_row=6, values_only=True) if isinstance(r[0], str)}
    assert rows["Expired / month-to-month"][4] == pytest.approx(1850)
    assert rows["12+ months"][4] == pytest.approx(1100)
    assert rows["Total (equals occupied units)"][5] == "Ties to in-place rent"
    assert (rows["Marked month-to-month"][4], rows["Past lease end (holdover)"][4]) == (900, 950)
    got = {r[1].value: r[2].value for r in wb["Summary"].iter_rows(min_row=12) if r[1].value}
    for _, mm in rep.metrics:
        if isinstance(mm.value, (int, float)):
            assert got[mm.name] == pytest.approx(mm.value), mm.name
